import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { chromium } from "playwright";

const browser = await chromium.launch({
  channel: "chrome",
  chromiumSandbox: true,
});
try {
  const target = new URL(process.argv[2] ?? "http://localhost:5101");
  const page = await browser.newPage();
  await page.route(
    (url) => url.origin === target.origin,
    (route) =>
      route.continue({
        headers: { ...route.request().headers(), "X-PiStack-Internal": "1" },
      }),
  );
  const errors = [];
  page.on("pageerror", (error) => errors.push(error.message));
  page.on("console", (message) => {
    if (message.type() === "error") errors.push(message.text());
  });
  await page.goto(target.href);
  async function check(input, headers, expected, totals) {
    await page.fill("#paste", input);
    assert.equal(
      await page.textContent("#import-preview"),
      "Will sum " + headers,
    );
    const response = page.waitForResponse((r) =>
      r.url().endsWith("/api/v1/verify"),
    );
    await page.click("#convert");
    const { verification, values } = await (await response).json();
    assert.deepEqual(verification.errors, []);
    assert.equal(verification.formulaCount, totals.length);
    await page
      .locator("#state")
      .filter({ hasText: "✓ Verified" })
      .waitFor({ timeout: 5000 });
    const rows = JSON.parse(await page.inputValue("#spec")).sheets[0].rows;
    for (const [i, row] of expected.entries()) {
      for (const [j, n] of row.entries()) {
        const cell = rows[i + 1][j + 1];
        assert.equal(cell?.value ?? cell, n);
        assert.equal(
          values["Data!" + String.fromCharCode(66 + j) + (i + 2)],
          n,
        );
      }
    }
    const formulas = totals.map((n, j) => {
      const col = String.fromCharCode(66 + j);
      const cell = rows.at(-1)[j + 1];
      const formula = cell?.formula ?? cell;
      assert.equal(formula, `=SUM(${col}2:${col}3)`);
      assert.equal(values["Data!" + col + "4"], n);
      return formula;
    });
    console.log(headers, formulas, totals, "0 blank totals");
    return rows;
  }
  await check(
    await readFile(new URL("./currency.csv", import.meta.url), "utf8"),
    "USD, Comma, EUR, Plain",
    [
      [1250.5, 1250.5, 95, 100],
      [450, 450, 10.5, 50],
    ],
    [1700.5, 1700.5, 105.5, 150],
  );
  const rows = await check(
    "Item\tGBP\tUSD\tDiscount\nA\t£95.00\t($450.00)\t12.5%\nB\t£5.00\t$500\t(4.2%)",
    "GBP, USD",
    [
      [95, -450, 0.125],
      [5, 500, -0.042],
    ],
    [100, 50],
  );
  assert.equal(rows[1][3].format, "percent");
  assert.equal(rows[3][3], null);

  const draft = await page.inputValue("#paste");
  for (const [width, height] of [
    [320, 568],
    [375, 667],
    [390, 844],
    [1440, 900],
  ]) {
    await page.setViewportSize({ width, height });
    const actions = [];
    const track = (req) => {
      const path = new URL(req.url()).pathname;
      if (/^\/(checkout\/|api\/v1\/(verify|compile))/.test(path) ||
          /sample_run|upgrade_click/.test(req.postData() ?? ""))
        actions.push(path);
    };
    page.on("request", track);
    await page.goto(target.href);
    await page.waitForSelector("#sample:enabled");
    assert.deepEqual(actions, []);
    if (width === 390 || width === 1440) {
      const button = await page.locator("#sample").boundingBox();
      assert.ok(button && button.y >= 0 && button.y + button.height <= height);
    }
    await page.fill("#paste", draft);
    await page.click("#sample");
    await page.getByRole("button", { name: /sample .*0 credits/i }).waitFor({
      timeout: 5000,
    });
    page.off("request", track);
    assert.deepEqual(actions, ["/api/v1/verify"]);
    assert.equal(await page.getAttribute("#import", "aria-selected"), "true");
    assert.equal(await page.inputValue("#paste"), draft);
    for (const selector of [
      "#paste",
      "#file",
      "#convert",
      "#status > button",
    ]) {
      const box = await page.locator(selector).boundingBox();
      assert.ok(
        box && box.y >= -1 && box.y + box.height <= height + 1,
        `${selector} out of view after Try sample at ${width}×${height}`,
      );
    }
  }
  const feedback = page.locator(".price-feedback");
  assert.deepEqual(
    await feedback.evaluateAll((items) =>
      items.map((item) => [
        item.open,
        item.querySelector("summary").textContent,
        item.getBoundingClientRect().top -
          item.previousElementSibling.getBoundingClientRect().bottom,
      ]),
    ),
    [[false, "Need a lower price? Tell us what's fair.", 14]],
  );
  let submissions = 0;
  await page.route("**/api/price-feedback", (route) => {
    submissions++;
    return route.fulfill({ status: 202, json: { ok: true } });
  });
  const upgrades = [];
  page.on("request", (req) => {
    if (
      req.url().includes("/checkout/") ||
      req.postData()?.includes("upgrade_click")
    )
      upgrades.push(req.method());
  });
  for (const details of await feedback.all()) {
    await details.locator("summary").click();
    await details.locator("[name=email]").fill("test@example.org");
    await details.locator("[name=targetPrice]").fill("$4");
    await details.locator("button").click();
    await details
      .getByText("Thanks for sharing your feedback.")
      .waitFor({ timeout: 3000 });
  }
  assert.equal(submissions, 1);
  assert.deepEqual(upgrades, []);
  assert.deepEqual(errors, []);
} finally {
  await browser.close();
}
