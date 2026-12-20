import { DurableObject } from "cloudflare:workers";
import { packs } from "./polar";

type Pack = keyof typeof packs;
type Proof = { receipt: string } | { license: string; pack: Pack };

export class BillingLedgerDO extends DurableObject<Env> {
  private sql = this.ctx.storage.sql;
  constructor(ctx: DurableObjectState, env: Env) {
    super(ctx, env);
    // Keep the original free/legacy balance. Each new purchase owns its remainder.
    this.sql.exec(`
      CREATE TABLE IF NOT EXISTS accounts(id TEXT PRIMARY KEY, credits INTEGER NOT NULL CHECK(credits>=0));
      CREATE TABLE IF NOT EXISTS claims(id TEXT PRIMARY KEY, owner TEXT NOT NULL);
      CREATE TABLE IF NOT EXISTS orders(
        id TEXT PRIMARY KEY, pack TEXT, receipt TEXT, owner TEXT,
        remaining INTEGER NOT NULL DEFAULT 0 CHECK(remaining>=0), revoked INTEGER NOT NULL DEFAULT 0
      );
      CREATE INDEX IF NOT EXISTS by_owner ON orders(owner,revoked,remaining);
      CREATE UNIQUE INDEX IF NOT EXISTS by_receipt ON orders(receipt);
      CREATE TABLE IF NOT EXISTS licenses(id TEXT PRIMARY KEY, purchase TEXT NOT NULL);
    `);
  }
  balance(id: string) {
    return this.sql
      .exec<{ credits: number }>(
        `
      SELECT COALESCE((SELECT credits FROM accounts WHERE id=?),100)
        + COALESCE(SUM(remaining),0) AS credits FROM orders WHERE owner=? AND revoked=0`,
        id,
        id,
      )
      .one().credits;
  }
  debit(id: string) {
    return this.ctx.storage.transactionSync(() => {
      this.sql.exec("INSERT OR IGNORE INTO accounts VALUES(?,100)", id);
      const free = this.sql.exec(
        "UPDATE accounts SET credits=credits-1 WHERE id=? AND credits>0",
        id,
      ).rowsWritten;
      if (
        !free &&
        !this.sql.exec(
          `
        UPDATE orders SET remaining=remaining-1 WHERE id=(
          SELECT id FROM orders WHERE owner=? AND revoked=0 AND remaining>0 ORDER BY rowid LIMIT 1
        )`,
          id,
        ).rowsWritten
      )
        return null;
      return this.balance(id);
    });
  }
  paid(order: string, pack: Pack, receipt: string | null) {
    return this.ctx.storage.transactionSync(() => {
      // Historical telemetry-only orders may already have been redeemed into accounts.
      const historical =
        this.sql
          .exec("SELECT 1 FROM claims WHERE id=?", "order:" + order)
          .toArray().length > 0;
      const inserted = this.sql.exec(
        "INSERT OR IGNORE INTO orders(id,pack,receipt,remaining) VALUES(?,?,?,?)",
        order,
        pack,
        historical ? null : receipt,
        packs[pack].credits,
      ).rowsWritten;
      return !!inserted && !historical;
    });
  }
  link(order: string, license: string) {
    this.ctx.storage.transactionSync(() => {
      // A pre-migration key has already funded accounts. Block all proofs for its order.
      if (
        this.sql.exec("SELECT 1 FROM claims WHERE id=?", license).toArray()
          .length
      ) {
        this.revoke(order);
        return;
      }
      this.sql.exec(
        "INSERT OR IGNORE INTO licenses VALUES(?,?)",
        license,
        order,
      );
    });
  }
  revoke(order: string) {
    // A refund can arrive before payment. Never overwrite the tombstone.
    this.sql.exec(
      "INSERT INTO orders(id,revoked) VALUES(?,1) ON CONFLICT(id) DO UPDATE SET revoked=1, remaining=0",
      order,
    );
  }
  redeem(id: string, proof: Proof) {
    return this.ctx.storage.transactionSync(() => {
      const row = (
        "receipt" in proof
          ? this.sql.exec<{ id: string; owner: string | null }>(
              "SELECT id,owner FROM orders WHERE receipt=? AND revoked=0",
              proof.receipt,
            )
          : this.sql.exec<{ id: string; owner: string | null }>(
              `SELECT orders.id,owner FROM orders JOIN licenses ON licenses.purchase=orders.id
          WHERE licenses.id=? AND pack=? AND revoked=0`,
              proof.license,
              proof.pack,
            )
      ).toArray()[0];
      if (!row) return null;
      if (row.owner && row.owner !== id) return { conflict: true } as const;
      const creditsAdded = row.owner
        ? 0
        : this.sql
            .exec<{ remaining: number }>(
              "UPDATE orders SET owner=? WHERE id=? AND owner IS NULL RETURNING remaining",
              id,
              row.id,
            )
            .one().remaining;
      return {
        conflict: false,
        creditsAdded,
        creditsRemaining: this.balance(id),
      } as const;
    });
  }
}
