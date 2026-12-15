const $ = (s) => document.querySelector(s),
  editor = $("#spec"),
  output = $("#output"),
  state = $("#state"),
  statusBar = $("#status");
let key = localStorage.getItem("workspace") || crypto.randomUUID(),
  sample = "{}",
  urls = [];
localStorage.setItem("workspace", key);
async function api(path, data, example = false) {
  const r = await fetch("/api/v1/" + path, {
    method: data === undefined ? "GET" : "POST",
    headers: {
      Authorization: "Bearer " + key,
      "Content-Type": "application/json",
      ...(example ? { "X-ClearSheet-Sample": "1" } : {}),
    },
    body: JSON.stringify(data),
  });
  const result = await r.json();
  if (result.creditsRemaining != null)
    $("#balance").textContent = result.creditsRemaining;
  if (!r.ok) throw Error(result.error);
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
  output.replaceChildren();
  state.className = "";
  state.textContent = "Ready";
  statusBar.textContent = "Verify for free or compile for 1 credit.";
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
  return url;
}
async function run(action) {
  clear();
  const controls = document.querySelectorAll("#workbench button,#spec,#switch");
  controls.forEach((c) => (c.disabled = true));
  try {
    const data = JSON.parse(editor.value);
    state.textContent = "Checking…";
    const r = await api(
      action,
      data,
      JSON.stringify(data) === JSON.stringify(JSON.parse(sample)),
    );
    const v = r.verification;
    state.textContent = r.ok ? "✓ Verified" : "Check failed";
    state.className = r.ok ? "good" : "bad";
    show(
      "h3",
      v.formulaCount +
        " formula" +
        (v.formulaCount === 1 ? "" : "s") +
        " · " +
        v.errors.length +
        " error" +
        (v.errors.length === 1 ? "" : "s"),
    );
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
        (a.passed ? "✓ " : "✗ ") + a.label + " · " + (a.error ?? a.actual),
      );
    statusBar.textContent = r.creditsCharged + " charged";
    if (r.xlsxBase64)
      download(
        Uint8Array.from(atob(r.xlsxBase64), (c) => c.charCodeAt(0)),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "Workbook.xlsx",
      );
    r.chartsSvg?.forEach((svg, i) => {
      const img = show("img", "");
      img.src = download(svg, "image/svg+xml", "Chart" + (i + 1) + ".svg");
      img.alt = "Rendered chart " + (i + 1);
    });
    if (r.htmlReport) download(r.htmlReport, "text/html", "Report.html");
    if (r.values && Object.keys(r.values).length)
      show("pre", JSON.stringify(r.values, null, 2));
    if (v.checksumSha256) show("pre", "SHA-256 " + v.checksumSha256);
  } catch (e) {
    state.textContent = "Error";
    state.className = "bad";
    show("p", e.message);
    statusBar.textContent = "Review the request before retrying.";
  } finally {
    controls.forEach((c) => (c.disabled = false));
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
$("#sample").onclick = () => {
  editor.value = sample;
  editor.scrollLeft = editor.scrollTop = 0;
  lines();
  run("verify");
};
$("#verify").onclick = () => run("verify");
$("#compile").onclick = () => run("compile");
async function copy(value) {
  try {
    await navigator.clipboard.writeText(value);
    $("#feedback").textContent = "Copied to clipboard.";
  } catch {
    $("#feedback").textContent = "Clipboard access unavailable.";
  }
}
$("#copy").onclick = () => copy($("#snippet").textContent);
$("#key").onclick = () => copy(key);
$("#switch").onclick = () => {
  const value = prompt(
    "Save your current key first. Enter a private workspace key to switch.",
  );
  if (value && /^[a-zA-Z0-9_.-]{16,256}$/.test(value)) {
    localStorage.setItem("workspace", value);
    location.reload();
  } else if (value)
    $("#feedback").textContent =
      "Use 16–256 letters, digits, dots, underscores or hyphens.";
};
$("form").onsubmit = async (e) => {
  e.preventDefault();
  try {
    const r = await api("credits/redeem", { licenseKey: $("input").value });
    $("#message").textContent = r.creditsAdded
      ? "Added " + r.creditsAdded + " credits."
      : "Already redeemed.";
    $("input").value = "";
  } catch (e) {
    $("#message").textContent = e.message;
  }
};
api("credits/balance").catch(() => ($("#balance").textContent = "—"));
$("#sample").disabled = true;
fetch("/sample.json")
  .then((r) => r.text())
  .then((text) => {
    sample = text;
    if (!editor.value) editor.value = text;
    lines();
    $("#sample").disabled = false;
  });
