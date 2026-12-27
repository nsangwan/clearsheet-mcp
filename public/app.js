import { summarizeImport } from "./import.js";

const $ = (s) => document.querySelector(s),
  editor = $("#spec"),
  output = $("#output"),
  state = $("#state"),
  statusBar = $("#status");
let key = localStorage.getItem("workspace") || crypto.randomUUID(),
  normalizedSample,
  verifiedSample = false,
  preloading = true,
  remaining,
  awaitingCredits = false,
  running = false,
  urls = [];
localStorage.setItem("workspace", key);
const flags = new URLSearchParams(globalThis.location?.search);
export const internal =
  globalThis.navigator?.webdriver === true ||
  localStorage.getItem("pistack_internal") === "1" ||
  ["qa", "internal", "preview", "sample", "replay"].some((k) => flags.has(k));
if (internal) {
  for (const link of document.querySelectorAll("#credits .packs a")) {
    link.referrerPolicy = "no-referrer";
  }
}

export function setBalance(value) {
  remaining = value;
  $("#balance").textContent = remaining;
  updateCompileLabel(verifiedSample);
}

export function unlockDownload() {
  if (!internal) {
    fetch("/api/v1/export-attempt", { method: "POST", keepalive: true }).catch(() => {});
  }
}

async function api(path, data, example = false) {
  const r = await fetch("/api/v1/" + path, {
    method: data === undefined ? "GET" : "POST",
    headers: {
      ...(internal ? { "X-PiStack-Internal": "1" } : {}),
      Authorization: "Bearer " + key,
      "Content-Type": "application/json",
      ...(example ? { "X-ClearSheet-Sample": "1" } : {}),
    },
    body: JSON.stringify(data),
  });
  const raw = await r.text();
  let result = {};
  try {
    result = raw ? JSON.parse(raw) : {};
  } catch {
    if (r.ok) throw new Error("Invalid JSON response from server.");
  }
  if (
    result?.creditsRemaining != null &&
    (path !== "credits/balance" || remaining == null)
  ) {
    setBalance(result.creditsRemaining);
  }
  if (r.status === 402 && result?.error === "OUT_OF_CREDITS") return result;
  if (!r.ok)
    throw new Error(result?.error || "Request failed (HTTP " + r.status + ")");
  if (!raw || !result || typeof result !== "object" || Array.isArray(result))
    throw new Error("Invalid JSON response from server.");
  return result;
}
function lines() {
  $("#lines").textContent = editor.value
    .split("\n")
    .map((_, i) => i + 1)
    .join("\n");
  $("#lines").scrollTop = editor.scrollTop;
}
function clear() {
  urls.forEach((url) => URL.revokeObjectURL(url));
  urls = [];
  verifiedSample = false;
  output.replaceChildren();
  output.scrollTop = 0;
  $("#preview-tab").onclick();
  $("#json-panel").textContent = "Verify a workbook to see its values.";
  $("#compile").hidden = false;
  $("#convert").className = "primary";
  awaitingCredits = false;
  state.className = "";
  state.textContent = "Ready";
  statusBar.textContent = "Check formulas for free before downloading.";
}
function show(tag, text) {
  const node = document.createElement(tag);
  node.textContent = text;
  output.append(node);
  return node;
}
function download(body, type, name) {
  const url = URL.createObjectURL(new Blob([body], { type }));
  urls.push(url);
  const a = document.createElement("a");
  a.href = url;
  a.download = name;
  a.className = "download";
  a.textContent = "↓ " + name;
  statusBar.append(a);
  return a;
}
const compileDownload = document.createElement("button");
compileDownload.onclick = () => run("compile", true);
function updateCompileLabel(sample = false) {
  compileDownload.className = sample ? "primary sample-download" : "primary";
  compileDownload.textContent =
    (sample
      ? "Compile sample .xlsx · 0 credits"
      : "Compile & download .xlsx · 1 credit") +
    (remaining == null ? "" : " (" + remaining + " remaining)");
}
function runSummary(result) {
  const banner = show("div", "");
  banner.className = "run-summary";
  if (result.error === "OUT_OF_CREDITS") {
    banner.setAttribute("role", "alert");
    banner.textContent =
      "Out of credits. Choose a Polar pack, then redeem your license to download this workbook.";
  }
  if (result.verification) {
    const { formulaCount, errors } = result.verification;
    const heading = document.createElement("h2");
    heading.textContent =
      formulaCount +
      (formulaCount === 1 ? " formula" : " formulas") +
      " · " +
      errors.length +
      (errors.length === 1 ? " error" : " errors");
    banner.append(heading);
  }
  const cost = document.createElement("div");
  cost.textContent =
    result.isSample && result.xlsxBase64
      ? "Sample compile · 0 credits charged (" +
        result.creditsRemaining +
        " remaining)"
      : (result.creditsCharged === 1 ? "1 credit used" : "0 credits charged") +
        " · " +
        result.creditsRemaining +
        " remaining";
  if (result.creditsRemaining != null) banner.append(cost);
  if (result.error === "OUT_OF_CREDITS") appendPacks(banner);
}
const packFeedback = $("#credits .price-feedback");
packFeedback.onsubmit = async (event) => {
  event.preventDefault();
  const form = event.target;
  const button = form.querySelector("button");
  const message = form.querySelector("[role=status]");
  if (button.disabled) return;
  button.disabled = true;
  message.textContent = "Sending…";
  try {
    const response = await fetch("/api/price-feedback", {
      method: "POST",
      redirect: "error",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(Object.fromEntries(new FormData(form))),
    });
    if (!response.ok) throw new Error();
    form.reset();
    message.textContent = "Thanks for sharing your feedback.";
  } catch {
    message.textContent =
      "Couldn’t send feedback. Check your email and price, then try again.";
  } finally {
    button.disabled = false;
  }
};

function appendPacks(panel) {
  const links = document.createElement("div");
  links.className = "run-links";
  for (const pack of document.querySelectorAll("#credits .packs a")) {
    const link = pack.cloneNode(true);
    if (!links.children.length) link.prepend("Buy ");
    links.append(link);
  }
  panel.append(links);
}
function previewTable(sheet, values) {
  const rows = sheet.rows ?? sheet.data;
  if (!rows?.length) return;
  const frame = show("div", "");
  frame.className = "table-frame";
  const table = document.createElement("table");
  frame.append(table);
  const caption = document.createElement("caption");
  caption.textContent =
    sheet.name +
    (rows.length > 8 ? " · first 8 rows" : "") +
    (rows.some((row) => row.length > 8) ? " · first 8 columns" : "");
  table.append(caption);
  const number = new Intl.NumberFormat("en-US", { maximumFractionDigits: 6 });
  const percent = new Intl.NumberFormat("en-US", {
    style: "percent",
    maximumFractionDigits: 2,
  });
  const formats = {
    percent,
    number: new Intl.NumberFormat("en-US", {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    }),
  };
  for (const [key, currency] of Object.entries({
    currency: "USD",
    eur: "EUR",
    gbp: "GBP",
    aud: "AUD",
  }))
    formats[key] = new Intl.NumberFormat("en-US", {
      style: "currency",
      currency,
    });
  const body = document.createElement("tbody");
  rows.slice(0, 8).forEach((row, i) => {
    const header = sheet.header && i === 0;
    const tr = document.createElement("tr");
    row.slice(0, 8).forEach((cell, j) => {
      const td = document.createElement(header ? "th" : "td");
      if (header) td.scope = "col";
      const value =
        values[sheet.name + "!" + String.fromCharCode(65 + j) + (i + 1)];
      td.textContent =
        typeof value === "number"
          ? (formats[cell?.format] ?? number).format(value)
          : (value ?? "");
      tr.append(td);
    });
    if (header) {
      const head = document.createElement("thead");
      head.append(tr);
      table.append(head);
    } else body.append(tr);
  });
  table.append(body);
}
function disableControls(disabled) {
  document
    .querySelectorAll(
      "#editor button,#editor input,#paste,#spec,#switch,#workspace-form button",
    )
    .forEach((control) => (control.disabled = disabled));
  $("#sample").disabled = disabled || preloading;
}
async function run(action, autoDownload = false) {
  if (running) return;
  running = true;
  let charged = false;
  const retrySample = verifiedSample;
  disableControls(true);
  clear();
  statusBar.textContent = action === "verify" ? "Verifying…" : "Compiling…";
  try {
    const data = JSON.parse(editor.value);
    state.textContent = "Checking…";
    const isSample = JSON.stringify(data) === normalizedSample;
    const r = await api(action, data, isSample);
    charged = r.creditsCharged === 1;
    const v = r.verification;
    const verified = r.ok && v.errors.length === 0;
    state.textContent = verified ? "✓ Verified" : "Check failed";
    state.className = verified ? "good" : "bad";
    runSummary(r);
    if (r.error === "OUT_OF_CREDITS") {
      state.textContent = "Out of credits";
      const redeem = document.createElement("a");
      redeem.href = "#credits";
      redeem.textContent = "Redeem a Polar license ↓";
      statusBar.textContent = "";
      statusBar.append(redeem);
      $("#compile").hidden = true;
      awaitingCredits = true;
      return;
    }
    for (const err of v.errors)
      show(
        "p",
        err.cell +
          " " +
          err.code +
          " " +
          err.formula +
          " " +
          (err.path || []).join(" → "),
      );
    for (const a of v.assertions)
      show(
        "div",
        (a.passed ? "✓ " : "✗ ") +
          a.label +
          (a.passed ? "" : " · " + (a.error ?? a.actual)),
      );
    statusBar.textContent = verified
      ? ""
      : "Fix the issues above and verify again. 0 credits charged.";
    if (verified && action === "verify") {
      $("#convert").className = "";
      verifiedSample = r.isSample ?? isSample;
      $("#compile").hidden = true;
      if (!verifiedSample && r.creditsRemaining === 0) {
        awaitingCredits = true;
        const redeem = document.createElement("a");
        redeem.href = "#credits";
        redeem.textContent = "Unlock download · 1 credit";
        redeem.onclick = unlockDownload;
        const notice = document.createElement("span");
        notice.setAttribute("role", "alert");
        notice.append(redeem);
        statusBar.append(notice);
      } else {
        updateCompileLabel(verifiedSample);
        statusBar.append(compileDownload);
      }
    }
    if (r.xlsxBase64) {
      $("#compile").hidden = true;
      const link = download(
        Uint8Array.from(atob(r.xlsxBase64), (c) => c.charCodeAt(0)),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "Workbook.xlsx",
      );
      if (autoDownload) link.click();
    }
    if (r.values) {
      $("#json-panel").textContent = JSON.stringify(r.values, null, 2);
      if (verified) {
        const sheet = (data.sheets ??
          data.spec?.sheets ??
          data.workbook?.sheets)[0];
        previewTable(sheet, r.values);
      }
    }
    r.chartsSvg?.forEach((svg, i) => {
      const img = show("img", "");
      if (r.xlsxBase64)
        img.src = download(
          svg,
          "image/svg+xml",
          "Chart" + (i + 1) + ".svg",
        ).href;
      else {
        img.src = URL.createObjectURL(
          new Blob([svg], { type: "image/svg+xml" }),
        );
        urls.push(img.src);
      }
      img.alt = "Rendered chart " + (i + 1);
    });
    if (r.htmlReport) download(r.htmlReport, "text/html", "Report.html");
    if (verified) appendPacks(statusBar);

    if (v.checksumSha256) {
      const d = show("details", "");
      const s = document.createElement("summary");
      s.textContent = "Verification seal";
      const p = document.createElement("pre");
      p.textContent = "SHA-256 " + v.checksumSha256;
      d.append(s, p);
    }
  } catch (e) {
    state.textContent = "Error";
    state.className = "bad";
    show("p", e.message);
    if (charged) {
      statusBar.textContent =
        "Workbook compiled. 1 credit charged. Check your downloads before retrying.";
      return;
    }
    statusBar.textContent =
      action === "verify"
        ? "Review the request and verify again. 0 credits charged."
        : "Review the request before retrying.";
    if (autoDownload) {
      $("#compile").hidden = true;
      verifiedSample = retrySample;
      updateCompileLabel(verifiedSample);
      statusBar.append(compileDownload);
    }
  } finally {
    running = false;
    disableControls(false);
    const csvPanel = $("#csv-panel");
    if (
      verifiedSample &&
      !csvPanel.hidden &&
      globalThis.matchMedia?.("(max-width: 800px)").matches
    )
      $("#paste").scrollIntoView({ block: "start" });
    else statusBar.scrollIntoView({ block: "nearest" });
  }
}
editor.oninput = () => {
  lines();
  clear();
};
editor.onscroll = () => ($("#lines").scrollTop = editor.scrollTop);
$("#format").onclick = () => {
  try {
    editor.value = JSON.stringify(JSON.parse(editor.value), null, 2);
    lines();
  } catch (e) {
    statusBar.textContent = e.message;
  }
};
async function loadSample(name, initial = false) {
  if (initial) $("#sample").disabled = true;
  else disableControls(true);
  try {
    const r = await fetch("/" + name + ".json");
    if (!r.ok) throw new Error("Sample request failed");
    const text = await r.text();
    const spec = JSON.parse(text);
    if (!Array.isArray(spec?.sheets) || !spec.sheets.length)
      throw new Error("Invalid sample spec.");
    if (initial && editor.value) return;
    normalizedSample = JSON.stringify(spec);
    editor.value = text;
    editor.scrollLeft = editor.scrollTop = 0;
    lines();
  } catch {
    if (!initial || !editor.value)
      statusBar.textContent =
        "Sample unavailable offline — paste your JSON spec or click Sample to retry.";
    return;
  } finally {
    if (initial) {
      preloading = false;
      $("#sample").disabled = editor.disabled;
    } else disableControls(false);
  }
  if (!initial) {
    if (name !== "sample") $("#spec-tab").onclick();
    await run("verify");
  }
}
for (const name of ["sample", "month-end", "broken-formula"])
  $("#" + name).onclick = () => loadSample(name);
const paste = $("#paste"),
  file = $("#file"),
  importError = $("#import-error");
function readImport() {
  return summarizeImport(
    paste.value,
    $("#sheet-name").value,
    $("#totals").checked,
  );
}
function previewImport() {
  clear();
  statusBar.textContent =
    "You can review the results before spending a credit.";
  const preview = $("#import-preview");
  importError.textContent = "";
  preview.textContent = "";
  if (!paste.value.trim()) return;
  try {
    const { summedColumns } = readImport();
    preview.textContent = summedColumns.length
      ? "Will sum " + summedColumns.join(", ")
      : "No numeric columns will be summed";
  } catch (error) {
    importError.textContent = error.message;
  }
}
paste.oninput = () => {
  $("#filename").textContent = "";
  previewImport();
};
$("#sheet-name").oninput = $("#totals").onchange = previewImport;
file.onchange = () => readFile(file.files[0]);
paste.ondragover = (event) => event.preventDefault();
paste.ondrop = (event) => {
  if (!event.dataTransfer.files.length) return;
  event.preventDefault();
  readFile(event.dataTransfer.files[0]);
};
async function readFile(selected) {
  if (!selected || running) return;
  clear();
  importError.textContent = "";
  file.disabled = paste.disabled = $("#convert").disabled = true;
  try {
    if (selected.size > 512000) throw new Error("Choose a file under 512 KB.");
    paste.value = await selected.text();
    $("#filename").textContent = selected.name;
    previewImport();
  } catch (error) {
    paste.value = "";
    $("#filename").textContent = "";
    previewImport();
    importError.textContent = error.message;
  } finally {
    file.value = "";
    file.disabled = paste.disabled = $("#convert").disabled = false;
  }
}
$("#import-form").onsubmit = async (event) => {
  event.preventDefault();
  importError.textContent = "";
  try {
    const { spec } = readImport();
    editor.value = JSON.stringify(spec, null, 2);
    normalizedSample = undefined;
    editor.scrollLeft = editor.scrollTop = 0;
    lines();
    await run("verify");
  } catch (error) {
    importError.textContent = error.message;
  }
};
$("#verify").onclick = () => run("verify");
$("#compile").onclick = () => run("compile");
async function copy(value, button) {
  try {
    await navigator.clipboard.writeText(value);
    $("#feedback").textContent = "Copied to clipboard.";
    if (button) {
      const original = button.dataset?.label || button.textContent;
      if (button.dataset) button.dataset.label = original;
      button.textContent = "Copied";
      setTimeout(() => {
        if (button.textContent === "Copied") button.textContent = original;
      }, 1800);
    }
  } catch {
    $("#feedback").textContent = "Clipboard access unavailable.";
  }
}
function updateConnectSnippets() {
  const withKey = Boolean($("#include-key")?.checked);
  const cursorSnippet = $("#cursor-snippet");
  if (cursorSnippet) {
    const server = withKey
      ? {
          url: "https://clearsheet.pistacks.com/mcp",
          headers: { Authorization: "Bearer " + key },
        }
      : { url: "https://clearsheet.pistacks.com/mcp" };
    cursorSnippet.textContent = JSON.stringify(
      { mcpServers: { clearsheet: server } },
      null,
      2,
    );
  }
  const claudeCodeSnippet = $("#claude-code-snippet");
  if (claudeCodeSnippet) {
    claudeCodeSnippet.textContent = withKey
      ? `claude mcp add --transport http clearsheet https://clearsheet.pistacks.com/mcp --header "Authorization: Bearer ${key}"`
      : "claude mcp add --transport http clearsheet https://clearsheet.pistacks.com/mcp";
  }
  const restSnippet = $("#rest-snippet");
  if (restSnippet) {
    restSnippet.textContent = withKey
      ? `curl -fsS https://clearsheet.pistacks.com/sample.json | curl -sS -X POST https://clearsheet.pistacks.com/api/v1/compile \\\n  -H 'Content-Type: application/json' \\\n  -H 'Authorization: Bearer ${key}' \\\n  --data-binary @-`
      : "curl -fsS https://clearsheet.pistacks.com/sample.json | curl -sS -X POST https://clearsheet.pistacks.com/api/v1/compile \\\n  -H 'Content-Type: application/json' \\\n  --data-binary @-";
  }
}
function wireTabs(tabs) {
  tabs.forEach((tab, index) => {
    tab.onclick = () => {
      for (const item of tabs) {
        const selected = item === tab;
        item.setAttribute("aria-selected", String(selected));
        item.tabIndex = selected ? 0 : -1;
        $("#" + item.getAttribute("aria-controls")).hidden = !selected;
      }
      if (tab === $("#import")) {
        clear();
        statusBar.textContent =
          "Import rows to preview your workbook for free.";
      }
      $("#feedback").textContent = "";
    };
    tab.onkeydown = (event) => {
      const next = {
        ArrowRight: (index + 1) % tabs.length,
        ArrowLeft: (index + tabs.length - 1) % tabs.length,
        Home: 0,
        End: tabs.length - 1,
      }[event.key];
      if (next === undefined) return;
      event.preventDefault();
      tabs[next].focus();
      tabs[next].click();
    };
  });
}
wireTabs([$("#import"), $("#spec-tab"), $("#audit-tab")].filter(Boolean));
wireTabs([$("#preview-tab"), $("#json-tab")]);
wireTabs(Array.from(document.querySelectorAll('#connect [role="tab"]')));
document.querySelectorAll("[data-copy]").forEach((button) => {
  button.onclick = () =>
    copy(button.parentElement.querySelector("pre").textContent, button);
});
if ($("#include-key")) {
  $("#include-key").onchange = updateConnectSnippets;
  if ($("#include-key").checked) updateConnectSnippets();
}
$("#key").onclick = () => copy(key, $("#key"));
$("#switch").onclick = () => {
  const form = $("#workspace-form");
  form.hidden = !form.hidden;
  $("#switch").setAttribute("aria-expanded", String(!form.hidden));
  $("#switch").textContent = form.hidden ? "Switch workspace" : "Cancel switch";
  $("#feedback").textContent = "";
  $("#workspace-key").value = "";
  $("#workspace-key").setAttribute("aria-invalid", "false");
  if (!form.hidden) $("#workspace-key").focus();
};
$("#workspace-form").onsubmit = (event) => {
  event.preventDefault();
  const value = $("#workspace-key").value;
  if (value && /^[a-zA-Z0-9_.-]{16,256}$/.test(value)) {
    localStorage.setItem("workspace", value);
    location.reload();
  } else {
    $("#workspace-key").setAttribute("aria-invalid", "true");
    $("#feedback").textContent =
      "Use 16–256 letters, digits, dots, underscores or hyphens.";
  }
};
$("#recover").onsubmit = $("#redeem").onsubmit = async (e) => {
  e.preventDefault();
  const receipt = e.target === $("#recover");
  const button = e.target.querySelector("button");
  button.disabled = true;
  try {
    const r = receipt
      ? await api("credits/recover", {
          orderId: e.target.elements.orderId.value.trim(),
          email: e.target.elements.email.value.trim(),
        })
      : await api("credits/redeem", { licenseKey: $("#redeem input").value });
    e.target.reset();
    $("#message").textContent = r.creditsAdded
      ? "Added " + r.creditsAdded + " credits."
      : "Already redeemed.";
    $("#redeem input").value = "";
    localStorage.setItem("creditsUpdated", crypto.randomUUID());
    if (remaining > 0 && awaitingCredits) {
      await run("verify");
    }
  } catch (e) {
    $("#message").textContent = receipt
      ? "Couldn’t recover credits. Check your order ID, email and original workspace. If you just paid, try again in a minute."
      : "Couldn’t redeem this license. Check your key or recover credits with your Polar receipt.";
  } finally {
    button.disabled = false;
  }
};
// Checkout opens in another tab. Recheck this workspace before restoring download.
globalThis.addEventListener?.("storage", async (event) => {
  if (event.key !== "creditsUpdated" || running) return;
  const balance = await api("credits/balance").catch(() => null);
  if (running || !balance?.ok || balance.creditsRemaining == null) return;
  setBalance(balance.creditsRemaining);
  if (remaining > 0 && awaitingCredits) await run("verify");
});
api("credits/balance").catch(() => {
  if (remaining == null) $("#balance").textContent = "—";
});
loadSample("sample", true);
// Polar's return URL guides redemption. Only the ledger can grant credits.
const returned = new URLSearchParams(globalThis.location?.search);
if (returned.get("checkout") === "cancel") {
  $("#credits").open = true;
  $("#message").textContent = "Checkout canceled. Your preview is still available in the original tab.";
  $("#credits").scrollIntoView();
} else if (returned.get("checkout_id") || returned.get("checkout") === "success") {
  $("#credits").open = true;
  $("#message").textContent =
    "Enter the license key from your Polar email to add credits to this workspace.";
  $("#redeem input").focus();
  // A checkout ID is not a receipt. Only refresh the original workspace balance.
  let retries = 6;
  const poll = async () => {
    if (remaining > 0 || running) return;
    const result = await api("credits/balance").catch(() => null);
    if (result?.creditsRemaining > 0) {
      setBalance(result.creditsRemaining);
      $("#message").textContent = "Credits available. Return to your workbook to download.";
    } else if (--retries) setTimeout(poll, 5000);
  };
  setTimeout(poll, 5000);
}

function openCreditsDrawer() {
  const c = $("#credits");
  if (c) c.open = true;
}
if (globalThis.location?.hash === "#credits") openCreditsDrawer();
globalThis.addEventListener?.("hashchange", () => {
  if (globalThis.location?.hash === "#credits") openCreditsDrawer();
});
globalThis.document?.addEventListener?.("click", (ev) => {
  const a = ev.target?.closest?.('a[href="#credits"]');
  if (a) openCreditsDrawer();
});
