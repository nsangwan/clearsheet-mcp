import React, { useEffect, useMemo, useRef, useState } from "react";
import { createRoot, type Root } from "react-dom/client";
import { useAgent } from "agents/react";
import { useAgentChat } from "@cloudflare/ai-chat/react";

type ProposalData = {
  id: string;
  workspaceId: string;
  sourceRevision: number;
  kind: string;
  args: Record<string, unknown>;
  summary: string;
  status: string;
};

export type AuditChatMountProps = {
  workspaceId: string;
  accessToken: string;
  revision: number;
  readiness: string;
  openBlockers: number;
  materialVariances: number;
  onSnapshotUpdated: (snapshot: Record<string, unknown>) => void;
};

const STARTER_PROMPTS = [
  "Summarize all blockers and suspected hardcoded overrides with exact cell addresses.",
  "Explain the top material variances between baseline and revised workbooks.",
  "Map Dept_Detail to Departments so we can compare department expenses accurately.",
  "Set materiality to $5,000 and 2% to filter out minor variance noise.",
];

function extractToolParts(parts: unknown[]): Array<{
  id: string;
  toolName: string;
  state: string;
  input: unknown;
  output: unknown;
}> {
  const out: Array<{
    id: string;
    toolName: string;
    state: string;
    input: unknown;
    output: unknown;
  }> = [];
  for (let i = 0; i < parts.length; i++) {
    const p = parts[i] as Record<string, unknown>;
    if (!p || typeof p.type !== "string") continue;
    if (p.type.startsWith("tool-") || p.type === "dynamic-tool") {
      const toolName =
        typeof p.toolName === "string"
          ? p.toolName
          : p.type.replace(/^tool-/, "");
      out.push({
        id: String(p.toolCallId ?? `${toolName}-${i}`),
        toolName,
        state: String(p.state ?? "done"),
        input: p.input ?? p.args,
        output: p.output ?? p.result,
      });
    }
  }
  return out;
}

function extractText(parts: unknown[]): string {
  return parts
    .filter(
      (p): p is { type: "text"; text: string } =>
        Boolean(p) &&
        typeof p === "object" &&
        (p as Record<string, unknown>).type === "text" &&
        typeof (p as Record<string, unknown>).text === "string",
    )
    .map((p) => p.text)
    .join("");
}

function ProposalCard({
  proposal,
  currentRevision,
  workspaceId,
  accessToken,
  onApplied,
}: {
  proposal: ProposalData;
  currentRevision: number;
  workspaceId: string;
  accessToken: string;
  onApplied: (snapshot: Record<string, unknown>) => void;
}) {
  const [busy, setBusy] = useState(false);
  const [resolution, setResolution] = useState<string | null>(
    proposal.status !== "pending" ? proposal.status : null,
  );
  const [err, setErr] = useState<string | null>(null);

  const stale =
    resolution === null && proposal.sourceRevision !== currentRevision;

  async function decide(decision: "apply" | "dismiss") {
    if (busy || resolution) return;
    setBusy(true);
    setErr(null);
    try {
      const res = await fetch(
        `/api/audit/workspaces/${encodeURIComponent(workspaceId)}/actions`,
        {
          method: "POST",
          headers: {
            "Content-Type": "application/json",
            "X-Audit-Token": accessToken,
          },
          body: JSON.stringify({
            proposalId: proposal.id,
            decision,
            expectedRevision: currentRevision,
            idempotencyKey: `${proposal.id}:${decision}:${currentRevision}`,
          }),
        },
      );
      const data = (await res.json()) as Record<string, unknown>;
      if (!res.ok) {
        if (data.summary) onApplied(data);
        setErr(String(data.error ?? "Action could not be applied."));
        return;
      }
      setResolution(decision === "apply" ? "applied" : "dismissed");
      onApplied(data);
    } catch {
      setErr("Network error while confirming action.");
    } finally {
      setBusy(false);
    }
  }

  return (
    <div className={`cs-proposal ${resolution ? `cs-proposal-${resolution}` : ""}`}>
      <div className="cs-proposal-hdr">
        <span className="cs-proposal-badge">
          PROPOSED ACTION · v{proposal.sourceRevision}
        </span>
        <span className="cs-proposal-kind">{proposal.kind.replaceAll("_", " ")}</span>
      </div>
      <p className="cs-proposal-summary">{proposal.summary}</p>
      {stale && (
        <div className="cs-proposal-stale">
          Workspace advanced to v{currentRevision}. Ask the engineer to re-propose if still needed.
        </div>
      )}
      {err && (
        <div className="cs-proposal-err" role="alert">
          {err}
        </div>
      )}
      {resolution ? (
        <div className="cs-proposal-done">
          {resolution === "applied"
            ? "✓ Confirmed & applied to audit state"
            : "Dismissed"}
        </div>
      ) : (
        <div className="cs-proposal-actions">
          <button
            type="button"
            className="cs-btn-apply"
            disabled={busy || stale}
            onClick={() => decide("apply")}
          >
            {busy ? "Applying…" : "Confirm & Apply"}
          </button>
          <button
            type="button"
            className="cs-btn-dismiss"
            disabled={busy || stale}
            onClick={() => decide("dismiss")}
          >
            Dismiss
          </button>
        </div>
      )}
    </div>
  );
}

function AuditChatApp(props: AuditChatMountProps) {
  const { workspaceId, accessToken, onSnapshotUpdated } = props;
  const [liveRevision, setLiveRevision] = useState(props.revision);
  const [input, setInput] = useState("");
  const [localError, setLocalError] = useState<string | null>(null);
  const endRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    setLiveRevision(props.revision);
  }, [props.revision]);

  const agent = useAgent({
    agent: "sheet-advisor",
    name: workspaceId,
  });

  const {
    messages,
    sendMessage,
    clearHistory,
    stop,
    status,
    isServerStreaming,
    error,
  } = useAgentChat({ agent });

  const isBusy =
    status === "submitted" || status === "streaming" || isServerStreaming;

  useEffect(() => {
    endRef.current?.scrollIntoView({ block: "nearest", behavior: "smooth" });
  }, [messages.length, isBusy]);

  const handleSend = async (textOverride?: string) => {
    const trimmed = (textOverride ?? input).trim();
    if (!trimmed || isBusy) return;
    setLocalError(null);
    if (!textOverride) setInput("");
    try {
      await sendMessage({ text: trimmed });
    } catch (e) {
      setLocalError(
        e instanceof Error ? e.message : "Could not send message right now.",
      );
    }
  };

  const handleClear = async () => {
    setLocalError(null);
    try {
      clearHistory();
      await fetch(
        `/api/audit/workspaces/${encodeURIComponent(workspaceId)}/reset-chat`,
        {
          method: "POST",
          headers: { "X-Audit-Token": accessToken },
        },
      );
    } catch {
      setLocalError("Could not clear conversation.");
    }
  };

  const renderedMessages = useMemo(() => {
    return messages.map((m) => {
      const parts = Array.isArray(m.parts) ? m.parts : [];
      const text = extractText(parts);
      const tools = extractToolParts(parts);
      return { id: m.id, role: m.role, text, tools };
    });
  }, [messages]);

  return (
    <div className="cs-chat-shell" data-testid="audit-chat-shell">
      <div className="cs-chat-hdr">
        <div>
          <div className="cs-chat-title">Spreadsheet Audit Engineer</div>
          <div className="cs-chat-sub">
            Live context · Rev v{liveRevision} · {props.openBlockers} blockers ·{" "}
            {props.materialVariances} material variances
          </div>
        </div>
        <button
          type="button"
          className="cs-chat-clear"
          onClick={handleClear}
          disabled={isBusy}
        >
          Clear chat
        </button>
      </div>

      <div className="cs-chat-privacy">
        AI chat inspects relevant cell excerpts from this session. All audit checks and exports also run without AI.
      </div>

      <div className="cs-chat-messages" aria-live="polite">
        {renderedMessages.length === 0 && (
          <div className="cs-chat-empty">
            <p>
              Ask about formula errors, suspected hardcoded overrides, or material variances—or request a threshold/mapping update to confirm live.
            </p>
            <div className="cs-chat-starters">
              {STARTER_PROMPTS.map((prompt) => (
                <button
                  key={prompt}
                  type="button"
                  className="cs-starter-chip"
                  disabled={isBusy}
                  onClick={() => handleSend(prompt)}
                >
                  {prompt}
                </button>
              ))}
            </div>
          </div>
        )}

        {renderedMessages.map((msg) => (
          <div key={msg.id} className={`cs-msg cs-msg-${msg.role}`}>
            <div className="cs-msg-role">
              {msg.role === "user" ? "You" : "Audit Engineer"}
            </div>
            {msg.tools.length > 0 && (
              <div className="cs-tool-list">
                {msg.tools.map((t) => {
                  const outObj =
                    t.output && typeof t.output === "object"
                      ? (t.output as Record<string, unknown>)
                      : null;
                  const proposal =
                    outObj?.proposal && typeof outObj.proposal === "object"
                      ? (outObj.proposal as ProposalData)
                      : null;
                  return (
                    <div key={t.id} className="cs-tool-wrap">
                      <details className="cs-tool-card">
                        <summary>
                          <span className="cs-tool-dot" />
                          <span>{t.toolName.replaceAll("_", " ")}</span>
                          <span className="cs-tool-state">
                            {t.state === "output-available" || t.output
                              ? "done"
                              : "running…"}
                          </span>
                        </summary>
                        <pre className="cs-tool-pre">
                          {JSON.stringify(
                            { input: t.input, output: t.output },
                            null,
                            2,
                          ).slice(0, 1200)}
                        </pre>
                      </details>
                      {proposal && (
                        <ProposalCard
                          proposal={proposal}
                          currentRevision={liveRevision}
                          workspaceId={workspaceId}
                          accessToken={accessToken}
                          onApplied={(snap) => {
                            const nextRev = (
                              snap.summary as { revision?: number } | undefined
                            )?.revision;
                            if (typeof nextRev === "number") {
                              setLiveRevision(nextRev);
                            }
                            onSnapshotUpdated(snap);
                          }}
                        />
                      )}
                    </div>
                  );
                })}
              </div>
            )}
            {msg.text && <div className="cs-msg-text">{msg.text}</div>}
          </div>
        ))}

        {isBusy && (
          <div className="cs-typing" role="status" data-testid="chat-typing">
            <span className="cs-typing-dots">
              <span />
              <span />
              <span />
            </span>
            <span>Analyzing workbook…</span>
          </div>
        )}
        <div ref={endRef} />
      </div>

      {(error || localError) && (
        <div className="cs-chat-err" role="alert">
          {localError ?? error?.message ?? "Chat connection error."}
        </div>
      )}

      <form
        className="cs-chat-form"
        onSubmit={(e) => {
          e.preventDefault();
          handleSend();
        }}
      >
        <input
          type="text"
          className="cs-chat-input"
          value={input}
          onChange={(e) => setInput(e.target.value)}
          placeholder="Ask about a cell, variance, override, or threshold…"
          maxLength={2000}
          aria-label="Message the Spreadsheet Audit Engineer"
        />
        {isBusy ? (
          <button
            type="button"
            className="cs-chat-stop"
            onClick={() => stop()}
          >
            Stop
          </button>
        ) : (
          <button
            type="submit"
            className="cs-chat-send"
            disabled={!input.trim()}
          >
            Send
          </button>
        )}
      </form>
    </div>
  );
}

let activeRoot: Root | null = null;
let activeContainer: HTMLElement | null = null;

export function mountAuditChat(
  container: HTMLElement,
  props: AuditChatMountProps,
): void {
  if (activeRoot && activeContainer !== container) {
    activeRoot.unmount();
    activeRoot = null;
  }
  if (!activeRoot) {
    activeContainer = container;
    activeRoot = createRoot(container);
  }
  activeRoot.render(<AuditChatApp key={props.workspaceId} {...props} />);
}

export function unmountAuditChat(): void {
  if (activeRoot) {
    activeRoot.unmount();
    activeRoot = null;
    activeContainer = null;
  }
}
