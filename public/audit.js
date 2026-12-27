import { internal, setBalance, unlockDownload } from "./app.js";

const STORAGE_KEY = "clearsheet_audit_session";

const $ = (s) => document.querySelector(s);

let activeSession = null;
let activeSnapshot = null;
let chatModulePromise = null;
let chatCssLoaded = false;
let busy = false;

function readStoredSession() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    if (
      parsed &&
      typeof parsed.workspaceId === "string" &&
      typeof parsed.accessToken === "string"
    ) {
      return parsed;
    }
  } catch {
    // ignore storage errors
  }
  return null;
}

function saveStoredSession(session) {
  try {
    if (session) localStorage.setItem(STORAGE_KEY, JSON.stringify(session));
    else localStorage.removeItem(STORAGE_KEY);
  } catch {
    // ignore storage errors
  }
}

function ensureChatStylesheet() {
  if (chatCssLoaded) return;
  chatCssLoaded = true;
  const link = document.createElement("link");
  link.rel = "stylesheet";
  link.href = "/assets/chat-island.css";
  document.head.append(link);
}

async function mountOrUpdateChat(snapshot) {
  const host = $("#audit-chat-host");
  if (!host || !activeSession) return;
  ensureChatStylesheet();
  if (!chatModulePromise) {
    chatModulePromise = import("/assets/chat-island.js");
  }
  try {
    const mod = await chatModulePromise;
    mod.mountAuditChat(host, {
      workspaceId: activeSession.workspaceId,
      accessToken: activeSession.accessToken,
      revision: snapshot.summary.revision,
      readiness: snapshot.summary.technicalReadiness,
      openBlockers: snapshot.summary.counts.openBlockers,
      materialVariances: snapshot.summary.counts.materialVariances,
      onSnapshotUpdated: (nextSnap) => {
        if (nextSnap && nextSnap.summary) {
          activeSnapshot = nextSnap;
          renderWorkspace(nextSnap);
          mountOrUpdateChat(nextSnap);
        }
      },
    });
  } catch {
    host.textContent =
      "Live chat panel could not load. All audit tables and report downloads remain available.";
  }
}

async function unmountChat() {
  if (!chatModulePromise) return;
  try {
    const mod = await chatModulePromise;
    mod.unmountAuditChat();
  } catch {
    // ignore
  }
}

function el(tag, className, text) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = String(text);
  return node;
}

function formatReadiness(status) {
  if (status === "blocked") return "Blocked";
  if (status === "review_needed") return "Review Needed";
  return "Ready";
}

function renderFindingsTable(findings) {
  const wrap = el("div", "audit-table-wrap");
  if (!findings.length) {
    wrap.append(el("p", "audit-empty", "No formula or hardcode issues flagged."));
    return wrap;
  }
  const table = el("table", "audit-table");
  const thead = document.createElement("thead");
  const hr = document.createElement("tr");
  for (const h of ["Severity", "Location", "Finding", "Formula", "Disposition"]) {
    hr.append(el("th", "", h));
  }
  thead.append(hr);
  table.append(thead);

  const tbody = document.createElement("tbody");
  for (const f of findings.slice(0, 120)) {
    const tr = document.createElement("tr");
    const sevTd = document.createElement("td");
    sevTd.append(el("span", `audit-sev audit-sev-${f.severity}`, f.severity.toUpperCase()));
    tr.append(sevTd);
    tr.append(el("td", "audit-mono", f.cell ? `${f.sheet}!${f.cell}` : f.sheet));
    const titleTd = document.createElement("td");
    titleTd.append(el("div", "audit-cell-title", f.title));
    titleTd.append(el("div", "audit-cell-detail", f.rationale || f.detail));
    tr.append(titleTd);
    tr.append(el("td", "audit-mono", f.formula || f.expectedFormula || "—"));
    tr.append(el("td", `audit-disp audit-disp-${f.disposition}`, f.disposition.replaceAll("_", " ")));
    tbody.append(tr);
  }
  table.append(tbody);
  wrap.append(table);
  if (findings.length > 120) {
    wrap.append(
      el(
        "p",
        "audit-empty",
        `Showing first 120 of ${findings.length} findings. Download the Audit Report (.xlsx) or Exceptions (.csv) for the complete list.`,
      ),
    );
  }
  return wrap;
}

function renderVariancesTable(variances) {
  const wrap = el("div", "audit-table-wrap");
  const list = variances.filter((v) => v.isMaterial || v.isFormulaToHardcode);
  if (!list.length) {
    wrap.append(
      el(
        "p",
        "audit-empty",
        "No material variances under the active threshold (or single-workbook audit mode).",
      ),
    );
    return wrap;
  }
  const table = el("table", "audit-table");
  const thead = document.createElement("thead");
  const hr = document.createElement("tr");
  for (const h of [
    "Location",
    "Line Item",
    "Baseline",
    "Revised",
    "Delta",
    "Change %",
    "Alignment",
  ]) {
    hr.append(el("th", "", h));
  }
  thead.append(hr);
  table.append(thead);

  const tbody = document.createElement("tbody");
  const numFmt = new Intl.NumberFormat("en-US", { maximumFractionDigits: 2 });
  for (const v of list.slice(0, 120)) {
    const tr = document.createElement("tr");
    tr.append(el("td", "audit-mono", `${v.v2Sheet}!${v.v2Cell}`));
    const labelTd = document.createElement("td");
    labelTd.append(el("div", "audit-cell-title", `${v.rowLabel} · ${v.colLabel}`));
    if (v.note) labelTd.append(el("div", "audit-cell-detail", v.note));
    tr.append(labelTd);
    tr.append(
      el("td", "audit-num", typeof v.v1Value === "number" ? numFmt.format(v.v1Value) : String(v.v1Value ?? "—")),
    );
    tr.append(
      el("td", "audit-num", typeof v.v2Value === "number" ? numFmt.format(v.v2Value) : String(v.v2Value ?? "—")),
    );
    tr.append(
      el("td", "audit-num", typeof v.signedDelta === "number" ? numFmt.format(v.signedDelta) : "—"),
    );
    tr.append(el("td", "audit-num", v.pctDisplay));
    tr.append(el("td", "audit-mono", v.alignmentConfidence));
    tbody.append(tr);
  }
  table.append(tbody);
  wrap.append(table);
  if (list.length > 120) {
    wrap.append(
      el(
        "p",
        "audit-empty",
        `Showing first 120 of ${list.length} material variances. Download the Audit Report (.xlsx) or Exceptions (.csv) for the complete list.`,
      ),
    );
  }
  return wrap;
}

function renderStructuralList(changes, mode) {
  const wrap = el("div", "audit-table-wrap");
  if (!changes.length) {
    wrap.append(
      el(
        "p",
        "audit-empty",
        mode === "single"
          ? "Single-workbook formula audit only — upload a second workbook to compare structural changes."
          : "No structural workbook changes detected.",
      ),
    );
    return wrap;
  }
  const ul = el("ul", "audit-struct-list");
  for (const sc of changes) {
    const li = document.createElement("li");
    li.append(el("span", `audit-sev audit-sev-${sc.severity}`, sc.severity.toUpperCase()));
    li.append(document.createTextNode(` ${sc.sheet}: ${sc.detail}`));
    ul.append(li);
  }
  wrap.append(ul);
  return wrap;
}

function renderSignOffLog(decisions) {
  const wrap = el("div", "audit-table-wrap");
  if (!decisions.length) {
    wrap.append(
      el(
        "p",
        "audit-empty",
        "No reviewer decisions confirmed yet. Ask the Audit Engineer to propose an override approval, sheet mapping, threshold change, or sign-off note.",
      ),
    );
    return wrap;
  }
  const table = el("table", "audit-table");
  const thead = document.createElement("thead");
  const hr = document.createElement("tr");
  for (const h of ["Revision", "Decision", "Kind", "Summary", "UTC Time"]) {
    hr.append(el("th", "", h));
  }
  thead.append(hr);
  table.append(thead);
  const tbody = document.createElement("tbody");
  for (const d of decisions) {
    const tr = document.createElement("tr");
    tr.append(el("td", "audit-mono", `v${d.revision}`));
    tr.append(el("td", "audit-mono", d.decision.toUpperCase()));
    tr.append(el("td", "", d.kind.replaceAll("_", " ")));
    tr.append(el("td", "", d.summary));
    tr.append(el("td", "audit-mono", d.createdAt));
    tbody.append(tr);
  }
  table.append(tbody);
  wrap.append(table);
  return wrap;
}

function renderWorkspace(snapshot) {
  const section = $("#audit-workspace");
  if (!section) return;
  section.hidden = false;

  const s = snapshot.summary;
  $("#audit-ws-title").textContent =
    s.mode === "diff"
      ? `${s.v1FileName} → ${s.v2FileName}`
      : s.v1FileName;
  $("#audit-ws-meta").textContent =
    `Rev v${s.revision} · ${s.sheetCount} sheets · ${s.formulaCount} formulas (${s.evaluationCoverage.verifiedCount} verified) · Threshold >= ${s.materiality.minAbsDelta} ${s.materiality.mode} >= ${(s.materiality.minPctDelta * 100).toFixed(1)}%`;

  // KPI strip
  const kpis = $("#audit-kpis");
  kpis.replaceChildren();
  const cards = [
    ["Technical Readiness", formatReadiness(s.technicalReadiness), s.technicalReadiness],
    ["Reviewer Sign-Off", s.reviewerSignOff.status.toUpperCase(), s.reviewerSignOff.status],
    ["Open Blockers", String(s.counts.openBlockers), s.counts.openBlockers > 0 ? "blocked" : "ready"],
    ["Material Variances", String(s.counts.materialVariances), "info"],
    ["Approved Overrides", String(s.counts.approvedOverrides), "ready"],
    ["Structural Changes", String(s.counts.structuralChanges), "info"],
  ];
  for (const [label, val, tone] of cards) {
    const card = el("div", `audit-kpi audit-kpi-${tone}`);
    card.append(el("small", "", label));
    card.append(el("strong", "", val));
    kpis.append(card);
  }

  const cost = $("#audit-cost");
  const sample = s.workspaceId.startsWith("ws_demo_");
  const offerCredits = () => {
    const link = el("a", "", "Buy credits or recover a receipt");
    link.href = "#credits";
    cost.replaceChildren("One credit required. ", link);
  };
  cost.textContent = sample
    ? "Sample downloads are free." : "Each report download costs one credit.";
  for (const format of ["xlsx", "md", "csv", "html"]) {
    $("#export-" + format).onclick = async (event) => {
      event.preventDefault();
      if (busy || !activeSession) return;
      if (!sample && $("#balance").textContent === "0") {
        unlockDownload();
        offerCredits();
        return;
      }
      busy = true;
      cost.textContent = "Preparing report…";
      try {
        const response = await fetch(`/api/audit/workspaces/${encodeURIComponent(s.workspaceId)}/export/${format}`, {
          headers: {
            Authorization: "Bearer " + localStorage.getItem("workspace"),
            "X-Audit-Token": activeSession.accessToken,
            ...(internal ? { "X-PiStack-Internal": "1" } : {}),
          },
        });
        if (response.status === 402) {
          setBalance(0);
          offerCredits();
          return;
        }
        if (!response.ok) throw new Error();
        const link = document.createElement("a");
        link.download = response.headers.get("Content-Disposition")?.match(/filename="([^"]+)"/)?.[1] || "Report." + format;
        link.href = URL.createObjectURL(await response.blob());
        link.click();
        setTimeout(() => URL.revokeObjectURL(link.href), 30000);
        const balance = response.headers.get("X-Credits-Remaining");
        if (balance !== null) {
          setBalance(Number(balance));
          localStorage.setItem("creditsUpdated", crypto.randomUUID());
        }
        cost.textContent = balance === null ? "Free sample downloaded." : "1 credit used. Each additional download costs one credit.";
      } catch {
        cost.textContent = "Download interrupted. Check your downloads and balance before retrying.";
      } finally {
        busy = false;
      }
    };
  }

  // Evidence panels
  const findingsHost = $("#audit-tab-findings");
  findingsHost.replaceChildren(renderFindingsTable(snapshot.findings));
  const variancesHost = $("#audit-tab-variances");
  variancesHost.replaceChildren(renderVariancesTable(snapshot.variances));
  const structHost = $("#audit-tab-structural");
  structHost.replaceChildren(renderStructuralList(snapshot.structuralChanges, s.mode));
  const logHost = $("#audit-tab-log");
  logHost.replaceChildren(renderSignOffLog(snapshot.decisions));
}

function setAuditError(msg) {
  const node = $("#audit-error");
  if (node) node.textContent = msg || "";
}

function setAuditBusy(flag, label) {
  busy = flag;
  const runBtn = $("#audit-submit");
  const sampleBtn = $("#audit-sample-btn");
  const exSampleBtn = $("#audit-sample-example");
  if (runBtn) {
    runBtn.disabled = flag;
    runBtn.textContent = flag ? label || "Auditing…" : "Run workbook audit & diff";
  }
  if (sampleBtn) sampleBtn.disabled = flag;
  if (exSampleBtn) exSampleBtn.disabled = flag;
}

async function createSampleWorkspace() {
  if (busy) return;
  setAuditError("");
  setAuditBusy(true, "Auditing 4-tab sample…");
  try {
    const res = await fetch("/api/audit/workspaces", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ sample: true }),
    });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      throw new Error(data.error || "Could not start sample audit.");
    }
    activeSession = {
      workspaceId: data.workspaceId,
      accessToken: data.accessToken,
    };
    activeSnapshot = data;
    saveStoredSession(activeSession);
    renderWorkspace(data);
    await mountOrUpdateChat(data);
    $("#audit-workspace")?.scrollIntoView({ behavior: "smooth", block: "start" });
  } catch (err) {
    setAuditError(err instanceof Error ? err.message : "Sample audit failed.");
  } finally {
    setAuditBusy(false);
  }
}

async function createUploadedWorkspace(files1, files2) {
  if (busy) return;
  if (!files1.length) {
    setAuditError("Choose at least one .xlsx, .csv, or .tsv workbook.");
    return;
  }
  setAuditError("");
  setAuditBusy(true, "Parsing & auditing…");
  try {
    const form = new FormData();
    form.append("file1", files1[0]);
    if (files2.length) form.append("file2", files2[0]);
    const res = await fetch("/api/audit/workspaces", {
      method: "POST",
      body: form,
    });
    const data = await res.json();
    if (!res.ok || !data.ok) {
      throw new Error(data.error || "Upload audit failed.");
    }
    activeSession = {
      workspaceId: data.workspaceId,
      accessToken: data.accessToken,
    };
    activeSnapshot = data;
    saveStoredSession(activeSession);
    renderWorkspace(data);
    await mountOrUpdateChat(data);
    $("#audit-workspace")?.scrollIntoView({ behavior: "smooth", block: "start" });
  } catch (err) {
    setAuditError(err instanceof Error ? err.message : "Upload audit failed.");
  } finally {
    setAuditBusy(false);
  }
}

async function resumeStoredWorkspace() {
  const stored = readStoredSession();
  if (!stored || busy) return;
  setAuditError("");
  setAuditBusy(true, "Restoring session…");
  try {
    const res = await fetch(
      `/api/audit/workspaces/${encodeURIComponent(stored.workspaceId)}`,
      {
        headers: { "X-Audit-Token": stored.accessToken },
      },
    );
    const data = await res.json();
    if (!res.ok || !data.ok) {
      saveStoredSession(null);
      const resumeBar = $("#audit-resume-bar");
      if (resumeBar) resumeBar.hidden = true;
      throw new Error("Previous audit session expired.");
    }
    activeSession = stored;
    activeSnapshot = data;
    renderWorkspace(data);
    await mountOrUpdateChat(data);
  } catch (err) {
    setAuditError(err instanceof Error ? err.message : "Could not restore session.");
  } finally {
    setAuditBusy(false);
  }
}

async function deleteActiveWorkspace() {
  if (!activeSession || busy) return;
  const session = activeSession;
  setAuditError("");
  const delBtn = $("#audit-delete-btn");
  if (delBtn) {
    delBtn.disabled = true;
    delBtn.textContent = "Deleting…";
  }
  try {
    const res = await fetch(
      `/api/audit/workspaces/${encodeURIComponent(session.workspaceId)}`,
      {
        method: "DELETE",
        headers: { "X-Audit-Token": session.accessToken },
      },
    );
    if (res.status !== 200) {
      throw new Error(
        res.status === 401
          ? "Session authorization could not be verified (HTTP 401). Deletion was not confirmed."
          : `Server returned HTTP ${res.status}. Session deletion was not confirmed.`,
      );
    }
    const payload = await res.json().catch(() => null);
    if (!payload || payload.deleted !== true) {
      throw new Error("Server did not confirm workspace deletion.");
    }
    activeSession = null;
    activeSnapshot = null;
    saveStoredSession(null);
    await unmountChat();
    const section = $("#audit-workspace");
    if (section) section.hidden = true;
    const resumeBar = $("#audit-resume-bar");
    if (resumeBar) resumeBar.hidden = true;
  } catch (err) {
    setAuditError(
      err instanceof Error
        ? err.message
        : "Could not confirm workspace deletion. Retry before closing.",
    );
  } finally {
    if (delBtn) {
      delBtn.disabled = false;
      delBtn.textContent = "Delete session";
    }
  }
}

function wireAuditEvidenceTabs() {
  const tabs = Array.from(
    document.querySelectorAll('#audit-evidence-tabs [role="tab"]'),
  );
  tabs.forEach((tab) => {
    tab.onclick = () => {
      for (const t of tabs) {
        const sel = t === tab;
        t.setAttribute("aria-selected", String(sel));
        t.tabIndex = sel ? 0 : -1;
        const panel = $("#" + t.getAttribute("aria-controls"));
        if (panel) panel.hidden = !sel;
      }
    };
  });
}

function initAuditUi() {
  const form = $("#audit-form");
  if (!form) return;

  wireAuditEvidenceTabs();

  const file1Input = $("#audit-file1");
  const file2Input = $("#audit-file2");
  if (file1Input) {
    file1Input.onchange = () => {
      // Snapshot FileList synchronously before any async work
      const snapped = Array.from(file1Input.files ?? []);
      const label = $("#audit-file1-name");
      if (label) label.textContent = snapped[0]?.name ?? "";
    };
  }
  if (file2Input) {
    file2Input.onchange = () => {
      const snapped = Array.from(file2Input.files ?? []);
      const label = $("#audit-file2-name");
      if (label) label.textContent = snapped[0]?.name ?? "";
    };
  }

  form.onsubmit = (e) => {
    e.preventDefault();
    // Snapshot FileList synchronously before async upload
    const f1 = Array.from(file1Input?.files ?? []);
    const f2 = Array.from(file2Input?.files ?? []);
    createUploadedWorkspace(f1, f2);
  };

  const sampleBtn = $("#audit-sample-btn");
  if (sampleBtn) sampleBtn.onclick = () => createSampleWorkspace();

  const exSampleBtn = $("#audit-sample-example");
  if (exSampleBtn) {
    exSampleBtn.onclick = () => {
      $("#audit-tab")?.click();
      createSampleWorkspace();
    };
  }

  const deleteBtn = $("#audit-delete-btn");
  if (deleteBtn) deleteBtn.onclick = () => deleteActiveWorkspace();

  // Returning visit: show non-intrusive resume button inside Audit tab (never displaces cold-load or checkout return)
  const stored = readStoredSession();
  const isCheckoutReturn =
    new URLSearchParams(globalThis.location?.search).get("checkout") ===
    "success";
  if (stored && !isCheckoutReturn) {
    const resumeBar = $("#audit-resume-bar");
    const resumeBtn = $("#audit-resume-btn");
    if (resumeBar && resumeBtn) {
      resumeBar.hidden = false;
      resumeBtn.onclick = () => resumeStoredWorkspace();
    }
  }
}

initAuditUi();
