import { routeAgentRequest } from "agents";
import { upgradeInfo, upgradeLinks } from "../mcp";
import { z } from "zod";
import { hash } from "../engine/xlsxWriter";
import {
  AUDIT_LIMITS,
  type ParsedWorkbook,
} from "./types";
import { AuditIntakeError, parseWorkbookUpload } from "./xlsxReader";
import { generateSampleAuditWorkbooks } from "./sampleWorkbooks";
import type { SheetAdvisorAgent } from "../agent/sheet-advisor-agent";

const WORKSPACE_ID_RE = /^ws_[a-zA-Z0-9_-]{8,48}$/;
const PROD_COOKIE_NAME = "__Host-clearsheet_audit";
const LOCAL_COOKIE_NAME = "clearsheet_audit";
const WORKSPACE_RATE_WINDOW_MS = 5 * 60 * 1000;
const WORKSPACE_RATE_MAX = 30;
const createRateBucket = new Map<string, { count: number; resetAt: number }>();

function checkCreateRateLimit(request: Request): boolean {
  const ip = request.headers.get("CF-Connecting-IP") ?? "local";
  if (ip === "local") return true;
  const now = Date.now();
  const entry = createRateBucket.get(ip);
  if (!entry || now > entry.resetAt) {
    createRateBucket.set(ip, { count: 1, resetAt: now + WORKSPACE_RATE_WINDOW_MS });
    return true;
  }
  if (entry.count >= WORKSPACE_RATE_MAX) return false;
  entry.count += 1;
  return true;
}

function isLocalHost(hostname: string): boolean {
  return hostname === "localhost" || hostname === "127.0.0.1" || hostname === "[::1]";
}

function noStoreJson(data: unknown, status = 200, extraHeaders?: HeadersInit): Response {
  const headers = new Headers(extraHeaders);
  headers.set("Content-Type", "application/json; charset=utf-8");
  headers.set("Cache-Control", "no-store");
  headers.set("X-Content-Type-Options", "nosniff");
  return new Response(JSON.stringify(data), { status, headers });
}

function buildAuditCookie(
  url: URL,
  workspaceId: string,
  accessToken: string,
  clear = false,
): string {
  const isHttps = url.protocol === "https:" && !isLocalHost(url.hostname);
  const name = isHttps ? PROD_COOKIE_NAME : LOCAL_COOKIE_NAME;
  const securePart = isHttps ? "; Secure" : "";
  if (clear) {
    return `${name}=; Max-Age=0; Path=/; HttpOnly; SameSite=Strict${securePart}`;
  }
  const maxAge = Math.floor(AUDIT_LIMITS.workspaceTtlMs / 1000);
  return `${name}=${workspaceId}.${accessToken}; Max-Age=${maxAge}; Path=/; HttpOnly; SameSite=Strict${securePart}`;
}

function extractPresentedToken(
  request: Request,
  workspaceId: string,
): string | null {
  const headerToken = request.headers.get("X-Audit-Token")?.trim();
  if (headerToken && headerToken.length >= 16 && headerToken.length <= 160) {
    return headerToken;
  }
  const cookieHeader = request.headers.get("Cookie");
  if (!cookieHeader) return null;
  for (const part of cookieHeader.split(";")) {
    const trimmed = part.trim();
    const eq = trimmed.indexOf("=");
    if (eq < 0) continue;
    const name = trimmed.slice(0, eq);
    if (name !== PROD_COOKIE_NAME && name !== LOCAL_COOKIE_NAME) continue;
    const val = trimmed.slice(eq + 1);
    const dot = val.indexOf(".");
    if (dot < 0) continue;
    const cid = val.slice(0, dot);
    const tok = val.slice(dot + 1);
    if (cid === workspaceId && tok.length >= 16) return tok;
  }
  return null;
}

function checkSameOrigin(request: Request, url: URL): boolean {
  const origin = request.headers.get("Origin");
  if (!origin) return true;
  return origin === url.origin;
}

function getAgentStub(
  env: Env,
  workspaceId: string,
): DurableObjectStub<SheetAdvisorAgent> {
  return env.SHEET_ADVISOR.get(env.SHEET_ADVISOR.idFromName(workspaceId));
}

async function authorizeWorkspace(
  request: Request,
  env: Env,
  workspaceId: string,
): Promise<DurableObjectStub<SheetAdvisorAgent> | null> {
  if (!WORKSPACE_ID_RE.test(workspaceId)) return null;
  const token = extractPresentedToken(request, workspaceId);
  if (!token) return null;
  const tokenHash = await hash("audit:" + token);
  const stub = getAgentStub(env, workspaceId);
  const ok = await stub.verifyAccessTokenHash(tokenHash);
  return ok ? stub : null;
}

const actionBodySchema = z.strictObject({
  proposalId: z.string().min(4).max(64),
  decision: z.enum(["apply", "dismiss"]),
  expectedRevision: z.number().int().min(1),
  idempotencyKey: z.string().min(4).max(128),
});

/**
 * Dedicated handler for `/agents/sheet-advisor/*` and `/api/audit/*`.
 * Returns `null` when the request path does not belong to the audit subsystem.
 */
export async function handleAuditRoutes(
  request: Request,
  env: Env,
  track: (stage: "export_attempt" | "export") => void,
): Promise<Response | null> {
  const url = new URL(request.url);
  const path = url.pathname;
  const method = request.method;

  // 1. Agent WebSocket / HTTP endpoint: /agents/sheet-advisor/:workspaceId/...
  if (path.startsWith("/agents/")) {
    const agentMatch = /^\/agents\/sheet-advisor\/([^/]+)(?:\/.*)?$/i.exec(path);
    if (!agentMatch) {
      return noStoreJson({ ok: false, error: "Not found" }, 404);
    }
    if (!checkSameOrigin(request, url)) {
      return noStoreJson({ ok: false, error: "Origin rejected" }, 403);
    }
    const workspaceId = decodeURIComponent(agentMatch[1]);
    const stub = await authorizeWorkspace(request, env, workspaceId);
    if (!stub) {
      return noStoreJson({ ok: false, error: "Unauthorized workspace" }, 401);
    }
    // Route-level namespace isolation: expose ONLY SHEET_ADVISOR & AI to routeAgentRequest
    const scopedEnv = {
      SHEET_ADVISOR: env.SHEET_ADVISOR,
      AI: env.AI,
    } as Pick<Env, "SHEET_ADVISOR" | "AI">;
    const agentResp = await routeAgentRequest(request, scopedEnv as Env);
    return agentResp ?? noStoreJson({ ok: false, error: "Agent route not found" }, 404);
  }

  if (!path.startsWith("/api/audit/")) return null;

  if (!checkSameOrigin(request, url)) {
    return noStoreJson({ ok: false, error: "Origin rejected" }, 403);
  }

  // 2. Create workspace: POST /api/audit/workspaces
  if (path === "/api/audit/workspaces") {
    if (method !== "POST") {
      return new Response(null, { status: 405, headers: { Allow: "POST" } });
    }
    if (!checkCreateRateLimit(request)) {
      return noStoreJson(
        { ok: false, error: "Too many audit workspaces created recently. Please wait a moment and retry." },
        429,
      );
    }
    try {
      const contentType = (request.headers.get("Content-Type") ?? "").toLowerCase();
      let v1: ParsedWorkbook;
      let v2: ParsedWorkbook | undefined;
      let sheetMappings: Record<string, string> | undefined;

      const aggregateBudget = { decompressedBytes: 0 };

      if (contentType.startsWith("multipart/form-data")) {
        const contentLen = Number(request.headers.get("Content-Length") ?? "0");
        if (contentLen > AUDIT_LIMITS.maxAggregateUploadBytes + 65536) {
          throw new AuditIntakeError(
            "Aggregate upload exceeds the 4 MB maximum limit.",
            413,
          );
        }
        const form = await request.formData();
        const f1 = form.get("file1") ?? form.get("baseline") ?? form.get("file");
        const f2 = form.get("file2") ?? form.get("revised");
        if (!(f1 instanceof File)) {
          throw new AuditIntakeError(
            "Upload at least one .xlsx, .csv, or .tsv workbook.",
            400,
          );
        }
        const bytes1 = new Uint8Array(await f1.arrayBuffer());
        let totalUploadBytes = bytes1.byteLength;
        let bytes2: Uint8Array | null = null;
        if (f2 instanceof File && f2.size > 0) {
          bytes2 = new Uint8Array(await f2.arrayBuffer());
          totalUploadBytes += bytes2.byteLength;
        }
        if (totalUploadBytes > AUDIT_LIMITS.maxAggregateUploadBytes) {
          throw new AuditIntakeError(
            "Aggregate upload exceeds the 4 MB maximum limit.",
            413,
          );
        }

        // Parse one workbook at a time so temporary buffers are released promptly
        v1 = await parseWorkbookUpload(bytes1, f1.name || "baseline.xlsx", aggregateBudget);
        if (bytes2 && f2 instanceof File) {
          v2 = await parseWorkbookUpload(bytes2, f2.name || "revised.xlsx", aggregateBudget);
        }
      } else if (contentType.startsWith("application/json")) {
        const body = (await request.json().catch(() => null)) as
          | { sample?: boolean }
          | null;
        if (!body?.sample) {
          throw new AuditIntakeError(
            'Send multipart/form-data with "file1" (and optional "file2"), or {"sample": true}.',
            400,
          );
        }
        const sample = generateSampleAuditWorkbooks();
        v1 = await parseWorkbookUpload(sample.v1Bytes, sample.v1Name, aggregateBudget);
        v2 = await parseWorkbookUpload(sample.v2Bytes, sample.v2Name, aggregateBudget);
        // Leave Dept_Detail -> Departments unmapped initially so user/agent can test structural sheet mapping,
        // OR auto-propose it via agent!
        sheetMappings = {};
      } else {
        throw new AuditIntakeError(
          "Expected multipart/form-data or application/json.",
          415,
        );
      }

      const workspaceId =
        // Only the server-generated fixture can receive this namespace.
        (contentType.startsWith("application/json") ? "ws_demo_" : "ws_") + crypto.randomUUID().replaceAll("-", "").slice(0, 16);
      const tokenBytes = new Uint8Array(32);
      crypto.getRandomValues(tokenBytes);
      const accessToken =
        "wst_" +
        Array.from(tokenBytes, (b) => b.toString(16).padStart(2, "0")).join("");
      const tokenHash = await hash("audit:" + accessToken);

      const stub = getAgentStub(env, workspaceId);
      const snapshot = await stub.initializeWorkspace({
        workspaceId,
        tokenHash,
        v1,
        v2,
        sheetMappings,
      });

      return noStoreJson(
        {
          ok: true,
          workspaceId,
          accessToken,
          ...snapshot,
        },
        201,
        {
          "Set-Cookie": buildAuditCookie(url, workspaceId, accessToken),
        },
      );
    } catch (err) {
      if (err instanceof AuditIntakeError) {
        return noStoreJson({ ok: false, error: err.message }, err.status);
      }
      return noStoreJson(
        { ok: false, error: "Failed to process uploaded workbook." },
        500,
      );
    }
  }

  // 3. Workspace-scoped routes: /api/audit/workspaces/:id[/subpath]
  const wsMatch = /^\/api\/audit\/workspaces\/([^/]+)(?:\/(.*))?$/.exec(path);
  if (!wsMatch) {
    return noStoreJson({ ok: false, error: "Not found" }, 404);
  }
  const workspaceId = decodeURIComponent(wsMatch[1]);
  const subpath = wsMatch[2] ?? "";

  const stub = await authorizeWorkspace(request, env, workspaceId);
  if (!stub) {
    return noStoreJson({ ok: false, error: "Unauthorized or expired workspace" }, 401);
  }

  // GET /api/audit/workspaces/:id
  if (subpath === "" && method === "GET") {
    const snap = await stub.getSnapshot();
    if (!snap) return noStoreJson({ ok: false, error: "Workspace not found" }, 404);
    return noStoreJson({ ok: true, ...snap });
  }

  // DELETE /api/audit/workspaces/:id
  if (subpath === "" && method === "DELETE") {
    await stub.deleteWorkspace();
    return noStoreJson({ ok: true, deleted: true }, 200, {
      "Set-Cookie": buildAuditCookie(url, workspaceId, "", true),
    });
  }

  // POST /api/audit/workspaces/:id/actions (CAS confirm/dismiss)
  if (subpath === "actions" && method === "POST") {
    const raw = await request.json().catch(() => null);
    const parsed = actionBodySchema.safeParse(raw);
    if (!parsed.success) {
      return noStoreJson(
        { ok: false, error: "Invalid action payload." },
        400,
      );
    }
    const result = await stub.applyProposalAction({
      workspaceId,
      ...parsed.data,
    });
    if (!result.ok) {
      return noStoreJson(
        { ok: false, error: result.error, ...(result.snapshot ? result.snapshot : {}) },
        result.status,
      );
    }
    return noStoreJson({
      ok: true,
      replayed: result.replayed ?? false,
      ...result.snapshot,
    });
  }

  // POST /api/audit/workspaces/:id/reset-chat
  if (subpath === "reset-chat" && method === "POST") {
    const res = await stub.resetChatTranscript();
    return noStoreJson(res);
  }

  // GET /api/audit/workspaces/:id/export/:format
  const exportMatch = /^export\/(xlsx|md|csv|html)$/.exec(subpath);
  if (exportMatch && method === "GET") {
    const format = exportMatch[1] as "xlsx" | "md" | "csv" | "html";
    const sample = workspaceId.startsWith("ws_demo_");
    const token = request.headers.get("Authorization")?.match(/^Bearer\s+(\S{1,256})$/i)?.[1]
      ?? request.headers.get("X-Client-Key");
    const ledger = env.BILLING_LEDGER.getByName("global-v1");
    const id = token ? await hash("key:" + token) : null;
    const paymentRequired = () => noStoreJson({
      ok: false, error: "OUT_OF_CREDITS", creditsCharged: 0, creditsRemaining: 0,
      upgrade: upgradeInfo, repairHint: "Redeem a pack or recover your receipt." + upgradeLinks,
    }, 402);
    if (!sample) {
      track("export_attempt");
      if (!id || !(await ledger.balance(id))) return paymentRequired();
    }
    const file = await stub.exportDeliverable(format);
    if (!file) {
      return noStoreJson({ ok: false, error: "Workspace not found" }, 404);
    }
    const headers = new Headers({
      "Content-Type": file.contentType,
      "Content-Disposition": `attachment; filename="${file.fileName}"`,
      "Cache-Control": "no-store",
      "X-Content-Type-Options": "nosniff",
    });
    if (format === "html") {
      headers.set(
        "Content-Security-Policy",
        "default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'",
      );
    }
    if (!sample) {
      const remaining = await ledger.debit(id!);
      if (remaining === null) return paymentRequired();
      headers.set("X-Credits-Remaining", String(remaining));
      track("export");
    }
    return new Response(file.body, { status: 200, headers });
  }

  return noStoreJson({ ok: false, error: "Not found" }, 404);
}
