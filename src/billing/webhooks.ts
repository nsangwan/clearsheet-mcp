import { hash } from "../engine/xlsxWriter";
import { organization_id, packs, receiptProof } from "./polar";
import type { BillingLedgerDO } from "./ledger-do";

function hexToBytes(hex: string): Uint8Array | null {
  const clean = hex.trim().replace(/^sha256=/i, "");
  if (clean.length % 2 !== 0 || !/^[0-9a-fA-F]+$/.test(clean)) return null;
  const out = new Uint8Array(clean.length / 2);
  for (let i = 0; i < out.length; i++) {
    out[i] = parseInt(clean.slice(i * 2, i * 2 + 2), 16);
  }
  return out;
}

function base64ToBytes(b64: string): Uint8Array | null {
  try {
    const bin = atob(b64.trim());
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  } catch {
    return null;
  }
}

function decodeWebhookSecret(secret: string): Uint8Array {
  const trimmed = secret.trim();
  // Standard Webhooks secrets often carry `whsec_<base64>` or `polar_whs_<...>`
  if (trimmed.startsWith("whsec_")) {
    const rawB64 = trimmed.slice(6);
    const decoded = base64ToBytes(rawB64);
    if (decoded && decoded.length > 0) return decoded;
  }
  return new TextEncoder().encode(trimmed);
}

async function timingSafeBytesEqual(
  a: Uint8Array,
  b: Uint8Array,
): Promise<boolean> {
  const [hashA, hashB] = await Promise.all([
    crypto.subtle.digest("SHA-256", a),
    crypto.subtle.digest("SHA-256", b),
  ]);
  return (
    crypto.subtle.timingSafeEqual(hashA, hashB) && a.byteLength === b.byteLength
  );
}

/**
 * Verifies HMAC-SHA256 webhook signatures using Web Crypto (`crypto.subtle.timingSafeEqual`).
 * Supports:
 * 1. Standard Webhooks (`webhook-id`, `webhook-timestamp`, `webhook-signature: v1,<base64>`) used by Polar.sh & Dodo Payments
 * 2. Direct hex/base64 HMAC header (`x-polar-signature` or `x-dodo-signature`) over rawBody
 */
export async function verifyWebhookHmac(params: {
  rawBody: string;
  secret: string;
  headers: Headers;
  directHeaderName: string;
}): Promise<boolean> {
  const { rawBody, secret, headers, directHeaderName } = params;
  if (!secret || !secret.trim()) return false;

  const decoded = decodeWebhookSecret(secret);
  if (await verifyWithKey(decoded, rawBody, headers, directHeaderName))
    return true;
  return (
    secret.trim().startsWith("whsec_") &&
    verifyWithKey(
      new TextEncoder().encode(secret.trim()),
      rawBody,
      headers,
      directHeaderName,
    )
  );
}

async function verifyWithKey(
  keyBytes: Uint8Array,
  rawBody: string,
  headers: Headers,
  directHeaderName: string,
): Promise<boolean> {
  const cryptoKey = await crypto.subtle.importKey(
    "raw",
    keyBytes,
    { name: "HMAC", hash: "SHA-256" },
    false,
    ["sign"],
  );

  // Case 1: Standard Webhooks headers (`webhook-id`, `webhook-timestamp`, `webhook-signature`)
  const whId = headers.get("webhook-id");
  const whTs = headers.get("webhook-timestamp");
  const whSigHeader = headers.get("webhook-signature");

  if (whId && whTs && whSigHeader) {
    // Reject replay attacks older than 5 minutes when timestamp is unix seconds
    const tsNum = Number(whTs);
    if (!Number.isFinite(tsNum)) return false;
    const nowSec = Math.floor(Date.now() / 1000);
    if (Math.abs(nowSec - tsNum) > 300) return false;

    const signedContent = `${whId}.${whTs}.${rawBody}`;
    const expectedMac = new Uint8Array(
      await crypto.subtle.sign(
        "HMAC",
        cryptoKey,
        new TextEncoder().encode(signedContent),
      ),
    );

    const candidates = whSigHeader.split(/\s+/);
    for (const part of candidates) {
      const [version, b64] = part.split(",");
      if (version === "v1" && b64) {
        const provided = base64ToBytes(b64);
        if (provided && (await timingSafeBytesEqual(provided, expectedMac))) {
          return true;
        }
      }
    }
    return false;
  }

  // Case 2: Direct HMAC-SHA256 header (`x-polar-signature` or `x-dodo-signature`)
  const directSig = headers.get(directHeaderName);
  if (!directSig) return false;

  const expectedDirect = new Uint8Array(
    await crypto.subtle.sign(
      "HMAC",
      cryptoKey,
      new TextEncoder().encode(rawBody),
    ),
  );

  const hexCandidate = hexToBytes(directSig);
  if (
    hexCandidate &&
    (await timingSafeBytesEqual(hexCandidate, expectedDirect))
  ) {
    return true;
  }

  const b64Candidate = base64ToBytes(directSig.replace(/^v1,/i, ""));
  if (
    b64Candidate &&
    (await timingSafeBytesEqual(b64Candidate, expectedDirect))
  ) {
    return true;
  }

  return false;
}

export async function fulfill(
  raw: string,
  ledger: DurableObjectStub<BillingLedgerDO>,
) {
  const { type, data } = JSON.parse(raw) ?? {};
  if (
    !data ||
    [
      data.organization_id,
      data.product?.organization_id,
      data.benefit?.organization_id,
      data.customer?.organization_id,
    ].some((org) => org != null && org !== organization_id)
  )
    return false;
  const orderEvent = type === "order.paid" || type === "order.refunded";
  const order = orderEvent ? data.id : data.order_id;
  if (typeof order !== "string" || !order || order.length > 128) return false;
  if (!orderEvent) {
    // Polar validation returns a license ID, not a product or order ID.
    // A mapping alone cannot grant credits. Only scoped paid orders can.
    if (
      (data.product_id != null &&
        !Object.values(packs).some((p) => p.product === data.product_id)) ||
      data.benefit?.type !== "license_keys" ||
      data.benefit.organization_id !== organization_id
    )
      return false;
    const license = data.properties?.license_key_id;
    if (
      type === "benefit_grant.revoked" ||
      (type === "benefit_grant.updated" && data.is_revoked === true)
    )
      await ledger.revoke(order);
    else if (
      (type === "benefit_grant.created" || type === "benefit_grant.updated") &&
      data.is_granted === true &&
      typeof license === "string" &&
      license
    )
      await ledger.link(order, await hash(license));
    return false;
  }
  const product = data.product_id ?? data.product?.id;
  const pack = (Object.keys(packs) as (keyof typeof packs)[]).find(
    (k) => packs[k].product === product,
  );
  if (!pack || (data.product?.id != null && data.product.id !== product))
    return false;
  if (
    type === "order.refunded" ||
    data.refunded_amount > 0 ||
    data.status === "refunded" ||
    data.status === "partially_refunded"
  ) {
    await ledger.revoke(order);
    return false;
  }
  if (data.paid === false || (data.status && data.status !== "paid"))
    return false;
  const email = data.customer?.email;
  return ledger.paid(
    order,
    pack,
    typeof email === "string" && email
      ? await receiptProof(order, email)
      : null,
  );
}
