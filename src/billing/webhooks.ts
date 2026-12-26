import { hash } from "../engine/xlsxWriter";
import { organization_id, packs, receiptProof } from "./polar";
import type { BillingLedgerDO } from "./ledger-do";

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

export async function verifyWebhookHmac(params: {
  rawBody: Uint8Array;
  secret: string;
  headers: Headers;
}): Promise<boolean> {
  const { rawBody, secret, headers } = params;
  const id = headers.get("webhook-id");
  const ts = headers.get("webhook-timestamp");
  const signatures = headers.get("webhook-signature");
  if (
    !id ||
    !ts ||
    !/^[1-9]\d{0,15}$/.test(ts) ||
    !signatures ||
    Math.abs(Math.floor(Date.now() / 1000) - Number(ts)) > 300 ||
    !secret?.trim()
  )
    return false;

  const encoder = new TextEncoder();
  const bytes = secret.startsWith("whsec_")
    ? base64ToBytes(secret.slice(6))
    : encoder.encode(secret);
  if (!bytes?.length) return false;
  const key = await crypto.subtle.importKey(
    "raw",
    bytes,
    { name: "HMAC", hash: "SHA-256" },
    false,
    ["sign"],
  );
  const prefix = encoder.encode(`${id}.${ts}.`);
  const signed = new Uint8Array(prefix.length + rawBody.length);
  signed.set(prefix);
  signed.set(rawBody, prefix.length);
  const expected = await crypto.subtle.sign("HMAC", key, signed);
  for (const candidate of signatures.split(/\s+/)) {
    if (!candidate.startsWith("v1,")) continue;
    const mac = base64ToBytes(candidate.slice(3));
    if (
      mac?.length === expected.byteLength &&
      crypto.subtle.timingSafeEqual(mac, expected)
    )
      return true;
  }
  return false;
}

// Polar can attach environment markers to the envelope, order or metadata.
function nonProduction(fields: Record<string, unknown> | null | undefined) {
  return Object.entries(fields ?? {}).some(([key, value]) => {
    const name = key.replace(/_/g, "").toLowerCase();
    if (/^(is)?(internal|sandbox|test|synthetic|preview)(mode)?$/.test(name))
      return (
        value !== false && value !== 0 && value !== "false" && value !== "0"
      );
    if (/^(is)?(live|livemode|production|paid)$/.test(name))
      return value !== true && value !== 1 && value !== "true" && value !== "1";
    if (/^(environment|env|mode)$/.test(name))
      return (
        typeof value !== "string" || !/^(prod|production|live)$/i.test(value)
      );
    return (
      name === "source" &&
      typeof value === "string" &&
      /(?:^|[^a-z0-9])(sandbox|test|testing|qa|synthetic|internal|preview|smoke|mock|staging|local|dev)(?:$|[^a-z0-9])/i.test(
        value,
      )
    );
  });
}

export async function fulfill(
  raw: string,
  ledger: DurableObjectStub<BillingLedgerDO>,
  production: boolean,
) {
  const event = JSON.parse(raw) ?? {};
  const { type, data } = event;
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
  const product = data.product_id ?? data.product?.id;
  const pack = (Object.keys(packs) as (keyof typeof packs)[]).find(
    (k) => packs[k].product === product,
  );
  if (data.product?.id != null && data.product.id !== product) return false;
  if (!orderEvent) {
    // Polar validation returns a license ID, not a product or order ID.
    // A mapping alone cannot grant credits. Only scoped paid orders can.
    if (
      (product != null && !pack) ||
      data.benefit?.type !== "license_keys" ||
      data.benefit.organization_id !== organization_id
    )
      return false;
    const grant =
      type === "benefit_grant.created" || type === "benefit_grant.updated";
    const license = data.properties?.license_key_id;
    if (type === "benefit_grant.revoked" || (grant && data.is_revoked === true))
      await ledger.revoke(order);
    else if (
      grant &&
      data.is_granted === true &&
      typeof license === "string" &&
      license
    )
      await ledger.link(order, await hash(license));
    return false;
  }
  if (!pack) return false;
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
  // Credit fulfillment is independent of whether the order proves revenue.
  const reportable =
    production &&
    type === "order.paid" &&
    data.paid === true &&
    /^[0-9a-f]{8}-[0-9a-f]{4}-[1-8][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(
      order,
    ) &&
    Number.isSafeInteger(data.total_amount) &&
    data.total_amount > 0 &&
    !(
      data.subtotal_amount > 0 && data.discount_amount >= data.subtotal_amount
    ) &&
    ![event, event.metadata, data, data.metadata, data.customer?.metadata].some(
      nonProduction,
    );
  const email = data.customer?.email;
  return ledger.paid(
    order,
    pack,
    typeof email === "string" && email
      ? await receiptProof(order, email)
      : null,
    reportable ? data.total_amount : null,
  );
}
