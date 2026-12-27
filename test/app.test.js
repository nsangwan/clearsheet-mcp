import { afterEach, expect, it, vi } from "vitest";
import { env } from "cloudflare:workers";
import {
  createExecutionContext,
  waitOnExecutionContext,
} from "cloudflare:test";
import { hash } from "../src/engine/xlsxWriter";
import worker from "../src/index";
import closeSpec from "../public/month-end.json";
import broken from "../public/broken-formula.json";
import sample from "../public/sample.json";

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  vi.resetModules();
});

async function openApp(
  load,
  verify = () =>
    Response.json({
      ok: true,
      verification: { formulaCount: 0, errors: [], assertions: [] },
      creditsCharged: 0,
    }),
) {
  const element = () => ({
    value: "",
    hidden: false,
    disabled: false,
    children: [],
    cloneNode: element,
    after: vi.fn(),
    click: vi.fn(),
    focus: vi.fn(),
    querySelector: element,
    reset: vi.fn(),
    setAttribute(name, value) {
      this[name] = value;
    },
    getAttribute(name) {
      return this[name];
    },
    scrollIntoView: vi.fn(),
    set textContent(value) {
      this.children = [];
      this.text = value;
    },
    get textContent() {
      return this.text;
    },
    append(node) {
      this.children.push(node);
    },
    replaceChildren() {
      this.children = [];
    },
  });
  const packs = ["cs5h", "cs2k"].map((pack) => ({
    href: "/checkout/" + pack.toUpperCase(),
    cloneNode() {
      return { href: this.href, prepend: vi.fn() };
    },
  }));
  const nodes = {};
  const $ = (selector) => (nodes[selector] ??= element());
  vi.stubGlobal("document", {
    querySelector: $,
    querySelectorAll: (selector) =>
      selector === "#credits .packs a"
        ? packs
        : selector.startsWith("#editor")
          ? ["#sample", "#spec", "#verify", "#compile"]
              .map($)
              .concat($("#status").children)
          : [],
    createElement: element,
  });
  vi.stubGlobal("localStorage", { getItem() {}, setItem() {} });
  const request = vi.fn(verify);
  vi.stubGlobal("fetch", async (url, options) => {
    if (url === "/sample.json") return load();
    if (url === "/month-end.json") return Response.json(closeSpec);
    if (url === "/broken-formula.json") return Response.json(broken);
    if (url === "/api/v1/credits/balance") return Response.json({});
    return request(options, url);
  });
  await import("../public/app.js");
  await new Promise((resolve) => setTimeout(resolve, 0));
  return { $, request };
}

const offline =
  "Sample unavailable offline — paste your JSON spec or click Sample to retry.";

it.each([
  ["network failure", () => Promise.reject(new TypeError("Failed to fetch"))],
  ["abort", () => Promise.reject(new DOMException("Aborted", "AbortError"))],
  ["HTTP failure", () => Response.json(sample, { status: 503 })],
  ["invalid JSON", () => new Response("<html>")],
  ["empty spec", () => Response.json({})],
])(
  "allows retry after sample %s and verifies only valid samples",
  async (_, fail) => {
    const load = vi.fn(fail);
    const { $, request } = await openApp(load);
    await vi.waitFor(() => expect($("#status").textContent).toBe(offline));
    expect($("#sample").disabled).toBe(false);
    $("#spec").value = "draft";
    await $("#sample").onclick();
    expect($("#spec").value).toBe("draft");
    expect(request).not.toHaveBeenCalled();
    load.mockImplementation(() => Response.json(sample));
    await $("#sample").onclick();
    expect(JSON.parse($("#spec").value)).toEqual(sample);
    expect(request.mock.calls[0][0].headers["X-ClearSheet-Sample"]).toBe("1");
    expect($("#state").textContent).toBe("✓ Verified");
    expect($("#sample").disabled).toBe(false);
  },
);

it.each([
  [502, "<html>", "Request failed (HTTP 502)"],
  [503, "", "Request failed (HTTP 503)"],
  [400, '{"error":"Bad spec"}', "Bad spec"],
  [200, "oops", "Invalid JSON response from server."],
  [200, "", "Invalid JSON response from server."],
])(
  "handles HTTP %i body %j and restores controls",
  async (status, body, message) => {
    const { $, request } = await openApp(
      () => Response.json(sample),
      () => new Response(body, { status }),
    );
    $("#spec").value = "{}";
    await $("#verify").onclick();
    expect(
      request.mock.calls[0][0].headers["X-ClearSheet-Sample"],
    ).toBeUndefined();
    expect($("#output").children[0].textContent).toBe(message);
    expect($("#spec").disabled).toBe(false);
    expect($("#verify").disabled).toBe(false);
  },
);

it.each([true, false])(
  "keeps Sample disabled until both requests finish (sample first %s)",
  async (first) => {
    const load = Promise.withResolvers();
    const verify = Promise.withResolvers();
    const { $, request } = await openApp(
      () => load.promise,
      () => verify.promise,
    );
    $("#spec").value = "{}";
    $("#spec").oninput();
    const running = $("#verify").onclick();
    expect(
      request.mock.calls[0][0].headers["X-ClearSheet-Sample"],
    ).toBeUndefined();
    async function finishSample() {
      load.resolve(Response.json(sample));
      await new Promise((resolve) => setTimeout(resolve, 0));
      await vi.waitFor(() => expect($("#lines").textContent).toBe("1"));
    }
    if (first) await finishSample();
    else {
      verify.resolve(new Response("", { status: 502 }));
      await running;
    }
    expect($("#sample").disabled).toBe(true);
    if (!first) await finishSample();
    else {
      verify.resolve(new Response("", { status: 502 }));
      await running;
    }
    expect($("#sample").disabled).toBe(false);
    expect($("#spec").value).toBe("{}");
  },
);

it("flags the preloaded workbook through formatting but not after editing", async () => {
  const { $, request } = await openApp(() => Response.json(sample));
  $("#format").onclick();
  await $("#compile").onclick();
  expect(request.mock.calls[0][0].headers["X-ClearSheet-Sample"]).toBe("1");
  $("#spec").value = $("#spec").value.replace("42000", "45000");
  await $("#compile").onclick();
  expect(request.mock.calls[1][0].headers).not.toHaveProperty(
    "X-ClearSheet-Sample",
  );
});

it("verifies and compiles imported data without the sample flag even for identical workbooks", async () => {
  const workbook = {
    sheets: [{ name: "Data", header: true, rows: [["Name"], ["Tea"]] }],
  };
  const { $, request } = await openApp(() => Response.json(workbook));
  $("#paste").value = "Name\nTea";
  await $("#import-form").onsubmit({ preventDefault() {} });
  expect($("#state").textContent).toBe("✓ Verified");
  expect(JSON.parse($("#spec").value)).toEqual(workbook);
  await $("#compile").onclick();
  expect(request).toHaveBeenCalledTimes(2);
  for (const [options] of request.mock.calls)
    expect(options.headers).not.toHaveProperty("X-ClearSheet-Sample");
  await $("#sample").onclick();
  expect(request.mock.calls[2][0].headers["X-ClearSheet-Sample"]).toBe("1");
});

it("updates totals for pasted data, checkbox changes and uploaded files", async () => {
  const { $ } = await openApp(() => Response.json(sample));
  $("#totals").checked = true;
  $("#paste").value = "ID,Qty,Amount\n1,2,3";
  $("#paste").oninput();
  expect($("#import-preview").textContent).toBe("Will sum Qty, Amount");
  $("#totals").checked = false;
  $("#totals").onchange();
  expect($("#import-preview").textContent).toBe(
    "No numeric columns will be summed",
  );
  $("#totals").checked = true;
  $("#file").files = [new File(["ZIP\tRevenue\n07030\t8"], "sales.tsv")];
  await $("#file").onchange();
  expect($("#filename").textContent).toBe("sales.tsv");
  expect($("#import-preview").textContent).toBe("Will sum Revenue");
});

it("removes the inline action on edits and failed verification", async () => {
  const { $, request } = await openApp(() => Response.json(sample));
  await $("#verify").onclick();
  expect($("#status").children[0].textContent).toBe(
    "Compile sample .xlsx · 0 credits",
  );
  $("#spec").oninput();
  expect($("#status").children).toHaveLength(0);
  request.mockResolvedValueOnce(
    Response.json({
      ok: false,
      creditsCharged: 0,
      verification: {
        formulaCount: 1,
        errors: [{ cell: "A1", code: "#REF!", formula: "=Missing!A1" }],
        assertions: [],
      },
    }),
  );
  await $("#verify").onclick();
  expect($("#status").children).toHaveLength(0);
  expect($("#status").textContent).toContain("0 credits charged");
  expect($("#output").children[1].textContent).toContain("#REF!");
});

it("restores the action after a compile request fails", async () => {
  const { $, request } = await openApp(() => Response.json(sample));
  await $("#verify").onclick();
  request.mockRejectedValueOnce(new Error("offline"));
  await $("#status").children[0].onclick();
  expect($("#status").children[0].disabled).toBe(false);
  expect($("#compile").disabled).toBe(false);
  expect($("#output").children[0].textContent).toBe("offline");
});

it.each(["month-end", "broken-formula"])(
  "marks %s through verification and compile until edited",
  async (name) => {
    const { $, request } = await openApp(() => Response.json(sample));
    await $("#" + name).onclick();
    $("#format").onclick();
    await $("#compile").onclick();
    expect(request.mock.calls.map(([, url]) => url)).toEqual([
      "/api/v1/verify",
      "/api/v1/compile",
    ]);
    for (const [options] of request.mock.calls)
      expect(options.headers["X-ClearSheet-Sample"]).toBe("1");
    $("#spec").value = $("#spec").value.replace("Departments", "Team");
    await $("#verify").onclick();
    expect(request.mock.calls[2][0].headers).not.toHaveProperty(
      "X-ClearSheet-Sample",
    );
  },
);

it("offers both tracked packs when a verified workbook has no credits left", async () => {
  const { $ } = await openApp(
    () => Response.json(sample),
    () =>
      Response.json(
        {
          ok: false,
          error: "OUT_OF_CREDITS",
          verification: { formulaCount: 7, errors: [], assertions: [] },
          creditsCharged: 0,
          creditsRemaining: 0,
        },
        { status: 402 },
      ),
  );
  await $("#compile").onclick();
  expect($("#output").children[0].role).toBe("alert");
  expect($("#output").children[0].textContent).toContain("Out of credits");
  const [heading, cost, links] = $("#output").children[0].children;
  expect(heading.textContent).toBe("7 formulas · 0 errors");
  expect(cost.textContent).toBe("0 credits charged · 0 remaining");
  expect(links.children.map((link) => link.href)).toEqual([
    "/checkout/CS5H",
    "/checkout/CS2K",
  ]);
});

it("imports, verifies for free and downloads one charged workbook with own-data telemetry", async () => {
  const createURL = vi
    .spyOn(URL, "createObjectURL")
    .mockReturnValue("blob:workbook");
  const stages = [];
  const { $, request } = await openApp(
    () => Response.json(sample),
    async (options, url) => {
      if (url === "https://ops.pistacks.com/v1/ingest") {
        stages.push(JSON.parse(options.body).stage);
        return new Response();
      }
      if (url.endsWith("/verify")) {
        const ledger = env.BILLING_LEDGER.getByName("global-v1");
        const receipt = crypto.randomUUID();
        await ledger.paid(crypto.randomUUID(), "CS5H", receipt);
        await ledger.redeem(await hash("key:" + options.headers.Authorization.slice(7)), { receipt });
      }
      const ctx = createExecutionContext();
      const response = await worker.fetch(
        new Request("https://clearsheet.example" + url, {
          ...options,
          headers: {
            ...options.headers,
            "X-PiStack-Internal": "1",
            "x-ops-telemetry-test": "1",
          },
        }),
        env,
        ctx,
      );
      await waitOnExecutionContext(ctx);
      return response;
    },
  );
  $("#totals").checked = true;
  $("#paste").value = "Invoice ID,Amount\n0012,3";
  await $("#import-form").onsubmit({ preventDefault() {} });
  expect($("#csv-panel").hidden).toBe(false);
  const status = $("#status");
  expect(status.scrollIntoView).toHaveBeenCalled();
  expect(stages).toEqual(["real_run", "own_data_success"]);
  const button = status.children[0];
  expect(button.textContent).toBe(
    "Compile & download .xlsx · 1 credit (500 remaining)",
  );
  const running = button.onclick();
  expect(button.disabled).toBe(true);
  await button.onclick();
  await running;
  expect(
    request.mock.calls.filter(([, url]) => url === "/api/v1/compile"),
  ).toHaveLength(1);
  expect(stages).toEqual([
    "real_run",
    "own_data_success",
    "real_run",
    "own_data_success",
    "own_data_compile_success",
  ]);
  expect($("#balance").textContent).toBe(499);
  expect($("#output").children[0].children[1].textContent).toBe(
    "1 credit used · 499 remaining",
  );
  expect(
    $("#state").textContent,
    $("#output").children.at(-1).textContent,
  ).toBe("✓ Verified");
  const blob = createURL.mock.calls[0][0];
  expect(await blob.slice(0, 2).text()).toBe("PK");
  expect(status.children[0].download).toBe("Workbook.xlsx");
  expect(status.children[0].click).toHaveBeenCalledTimes(1);
});

it("warns about an already charged compile if the browser cannot create a download", async () => {
  vi.spyOn(URL, "createObjectURL").mockImplementation(() => {
    throw new Error("Download unavailable");
  });
  const { $, request } = await openApp(() => Response.json(sample));
  await $("#verify").onclick();
  request.mockResolvedValueOnce(
    Response.json({
      ok: true,
      creditsCharged: 1,
      creditsRemaining: 99,
      xlsxBase64: "UEs=",
      verification: { formulaCount: 0, errors: [], assertions: [] },
    }),
  );
  await $("#status").children[0].onclick();
  expect($("#status").textContent).toContain("1 credit charged");
  expect($("#status").children).toHaveLength(0);
  expect($("#compile").disabled).toBe(false);
});

it("keeps the sample preview and reports a free download", async () => {
  vi.spyOn(URL, "createObjectURL").mockReturnValue("blob:sample");
  vi.spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
  const { $ } = await openApp(
    () => Response.json(sample),
    (_, url) =>
      Response.json({
        ok: true,
        isSample: true,
        creditsCharged: 0,
        creditsRemaining: 100,
        verification: { formulaCount: 7, errors: [], assertions: [] },
        values: { "Revenue!D6": 103000 },
        chartsSvg: ["<svg/>"],
        xlsxBase64: url.endsWith("/compile") ? "UEs=" : undefined,
      }),
  );
  await $("#sample").onclick();
  const button = $("#status").children[0];
  expect(button.textContent).toBe(
    "Compile sample .xlsx · 0 credits (100 remaining)",
  );
  expect($("#preview-tab")["aria-selected"]).toBe("true");
  expect($("#json-panel").textContent).toContain("103000");
  await button.onclick();
  expect($("#output").children[0].children[1].textContent).toBe(
    "Sample compile · 0 credits charged (100 remaining)",
  );
  expect($("#balance").textContent).toBe(100);
});

it("invalidates the verified download when pasted data changes", async () => {
  const { $ } = await openApp(() => Response.json(sample));
  $("#paste").value = "Item,Qty\nTea,1";
  await $("#import-form").onsubmit({ preventDefault() {} });
  expect($("#status").children[0].textContent).toContain("Compile & download");
  $("#paste").value += "\nCoffee,2";
  $("#paste").oninput();
  expect($("#status").children).toHaveLength(0);
});

it("recovers from a CSV compile 402 without retrying a paid action after redemption", async () => {
  const { $, request } = await openApp(() => Response.json(sample));
  $("#paste").value = "Item,Amount\nTea,2";
  await $("#import-form").onsubmit({ preventDefault() {} });
  request.mockResolvedValueOnce(
    Response.json(
      { ok: false, error: "OUT_OF_CREDITS", creditsRemaining: 0 },
      { status: 402 },
    ),
  );
  await $("#status").children[0].onclick();
  const alert = $("#output").children[0];
  expect(alert.role).toBe("alert");
  expect(
    alert.children
      .find((child) => child.className === "run-links")
      .children.slice(0, 2)
      .map((link) => link.href),
  ).toEqual(["/checkout/CS5H", "/checkout/CS2K"]);
  expect($("#status").children[0].href).toBe("#credits");
  request.mockResolvedValueOnce(
    Response.json({ creditsAdded: 500, creditsRemaining: 500 }),
  );
  await $("#redeem").onsubmit({ target: $("#redeem"), preventDefault() {} });
  expect(request.mock.calls.map(([, url]) => url)).toEqual([
    "/api/v1/verify",
    "/api/v1/compile",
    "/api/v1/credits/redeem",
    "/api/v1/verify",
  ]);
  expect($("#status").children[0].textContent).toContain("500 remaining");
});

it("adds a credit pack link next to the workbook download and toggles workspace key in MCP snippets", async () => {
  vi.spyOn(URL, "createObjectURL").mockReturnValue("blob:workbook");
  const { $ } = await openApp(
    () => Response.json(sample),
    () =>
      Response.json({
        ok: true,
        isSample: false,
        creditsCharged: 1,
        creditsRemaining: 99,
        xlsxBase64: "UEs=",
        verification: { formulaCount: 1, errors: [], assertions: [] },
      }),
  );
  await $("#compile").onclick();
  expect($("#status").children[0].download).toBe("Workbook.xlsx");
  expect($("#status").children[1].children.map((link) => link.href)).toEqual([
    "/checkout/CS5H",
    "/checkout/CS2K",
  ]);

  $("#include-key").checked = true;
  $("#include-key").onchange();
  expect($("#cursor-snippet").textContent).toContain("Authorization");
  expect($("#claude-code-snippet").textContent).toContain("--header");
  expect($("#rest-snippet").textContent).toContain("Authorization: Bearer");

  $("#include-key").checked = false;
  $("#include-key").onchange();
  expect($("#cursor-snippet").textContent).not.toContain("Authorization");
  expect($("#claude-code-snippet").textContent).not.toContain("--header");
  expect($("#rest-snippet").textContent).not.toContain("Authorization");
});

it("offers tracked packs after free verification", async () => {
  const { $ } = await openApp(() => Response.json(sample));
  await $("#sample").onclick();
  expect($("#status").children[1].children.map((link) => link.href)).toEqual([
    "/checkout/CS5H",
    "/checkout/CS2K",
  ]);
});

it("guides Polar returns to redemption without granting credits", async () => {
  vi.stubGlobal("location", { search: "?checkout=success&checkout_id=test" });
  const { $, request } = await openApp(() => Response.json(sample));
  expect($("#redeem input").focus).toHaveBeenCalled();
  expect($("#message").textContent).toContain("license key");
  expect(request).not.toHaveBeenCalled();
});

it("keeps the preview and offers credits instead of a doomed compile at zero balance", async () => {
  const { $ } = await openApp(
    () => Response.json(sample),
    () =>
      Response.json({
        ok: true,
        isSample: false,
        creditsRemaining: 0,
        verification: { formulaCount: 0, errors: [], assertions: [] },
      }),
  );
  await $("#verify").onclick();
  expect($("#status").children[0].children[0].href).toBe("#credits");
  expect($("#status").children[1].children[0].href).toBe("/checkout/CS5H");
});

it("restores download after redemption in another tab without charging", async () => {
  let refresh;
  vi.stubGlobal("addEventListener", (type, listener) => {
    if (type === "storage") refresh = listener;
  });
  const { $, request } = await openApp(() => Response.json(sample));
  request.mockResolvedValueOnce(
    Response.json(
      { ok: false, error: "OUT_OF_CREDITS", creditsRemaining: 0 },
      { status: 402 },
    ),
  );
  await $("#compile").onclick();
  const fetch = vi
    .fn()
    .mockResolvedValueOnce(Response.json({ ok: true, creditsRemaining: 500 }))
    .mockResolvedValueOnce(
      Response.json({
        ok: true,
        isSample: false,
        creditsRemaining: 500,
        verification: { errors: [], assertions: [], formulaCount: 1 },
      }),
    );
  vi.stubGlobal("fetch", fetch);
  await refresh({ key: "creditsUpdated" });
  expect(fetch.mock.calls.map(([path]) => path)).toEqual([
    "/api/v1/credits/balance",
    "/api/v1/verify",
  ]);
  expect($("#status").children[0].textContent).toContain("500 remaining");
});

it("recovers a receipt with the current workspace and never auto-compiles", async () => {
  const { $, request } = await openApp(() => Response.json(sample));
  const target = $("#recover");
  const orderId = crypto.randomUUID();
  target.elements = { orderId: { value: orderId }, email: { value: "buyer@example.org" } };
  request.mockResolvedValueOnce(Response.json({ ok: true, creditsAdded: 500, creditsRemaining: 500 }));
  await target.onsubmit({ target, preventDefault() {} });
  expect(request).toHaveBeenCalledTimes(1);
  const [options, path] = request.mock.calls[0];
  expect(path).toBe("/api/v1/credits/recover");
  expect(JSON.parse(options.body)).toEqual({ orderId, email: "buyer@example.org" });
  expect($("#balance").textContent).toBe(500);
});
