import server from "../../server.json";
import { hash } from "../engine/xlsxWriter";
export const organization_id = "2ac2e0b7-0186-4cc8-bf1c-108d1e3171ab";
export const packs = {
  CS5H: {
    checkoutUrl: server.websiteUrl + "/checkout/CS5H",
    product: "9754b421-514b-4df6-994a-d9979dfd6e50",
    credits: 500,
    priceUsd: 10,
    polarUrl:
      "https://buy.polar.sh/polar_cl_nQPtlPd2Yfnh5jXgud3w40IdkbroAqFWbrcL22pDYzD",
  },
  CS2K: {
    checkoutUrl: server.websiteUrl + "/checkout/CS2K",
    product: "b761fa12-2962-41a9-9201-cb07cb979116",
    credits: 2000,
    priceUsd: 29,
    polarUrl:
      "https://buy.polar.sh/polar_cl_ebjKwyJwdeOWCcf34TpxpDx8QL5cjC9p0Hezs2kQp1J",
  },
} as const;

export const publicPacks = (
  Object.entries(packs) as [
    keyof typeof packs,
    (typeof packs)[keyof typeof packs],
  ][]
).map(([id, p]) => ({
  id,
  credits: p.credits,
  priceUsd: p.priceUsd,
  checkoutUrl: p.checkoutUrl,
}));
declare global {
  interface Env {
    POLAR_WEBHOOK_SECRET?: string;
    POLAR_CS5H_BENEFIT_ID?: string;
    POLAR_CS2K_BENEFIT_ID?: string;
  }
}
export async function validate(key: string, env: Env) {
  if (!/^CS(5H|2K)-[a-zA-Z0-9-]{1,200}$/.test(key)) return null;
  const prefix = key.slice(0, 4) as keyof typeof packs,
    pack = packs[prefix];
  const benefit_id = env[`POLAR_${prefix}_BENEFIT_ID`];
  try {
    const response = await fetch(
      "https://api.polar.sh/v1/customer-portal/license-keys/validate",
      {
        method: "POST",
        redirect: "manual",
        headers: {
          "Content-Type": "application/json",
          "Polar-Version": "2026-10",
        },
        body: JSON.stringify({ key, organization_id, benefit_id }),
        signal: AbortSignal.timeout(10000),
      },
    );
    if (
      (response.status >= 300 && response.status < 400) ||
      response.status === 429 ||
      response.status >= 500
    )
      throw Error();
    if (!response.ok) return null;
    const l = await response.json<{
      id?: string;
      status: string;
      organization_id?: string;
      product_id?: string;
      benefit_id?: string;
      expires_at?: string;
    }>();
    if (
      !l.id ||
      l.status !== "granted" ||
      (l.organization_id != null && l.organization_id !== organization_id) ||
      (benefit_id && l.benefit_id !== benefit_id) ||
      (l.product_id != null && l.product_id !== pack.product) ||
      (l.expires_at != null && !(Date.parse(l.expires_at) > Date.now()))
    )
      return null;
    return { id: await hash(l.id), pack: prefix };
  } catch {
    return "unavailable";
  }
}

export function receiptProof(order: string, email: string) {
  return hash(JSON.stringify([order, email.trim().toLowerCase()]));
}
