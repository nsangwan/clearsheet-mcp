import { sendCheckoutPaid } from "../opsTelemetry";
import { DurableObject } from "cloudflare:workers";
import { packs } from "./polar";

type Pack = keyof typeof packs;
type Proof = { receipt: string } | { license: string; pack: Pack };

export class BillingLedgerDO extends DurableObject<Env> {
  private sql = this.ctx.storage.sql;
  constructor(ctx: DurableObjectState, env: Env) {
    super(ctx, env);
    // Only claimed legacy accounts and unrevoked purchases fund downloads.
    this.sql.exec(`
      CREATE TABLE IF NOT EXISTS accounts(id TEXT PRIMARY KEY, credits INTEGER NOT NULL CHECK(credits>=0));
      CREATE TABLE IF NOT EXISTS claims(id TEXT PRIMARY KEY, owner TEXT NOT NULL);
      CREATE INDEX IF NOT EXISTS by_claim_owner ON claims(owner);
      CREATE TABLE IF NOT EXISTS clicks(visitor TEXT PRIMARY KEY, expires INTEGER NOT NULL);
      CREATE TABLE IF NOT EXISTS orders(
        id TEXT PRIMARY KEY, pack TEXT, receipt TEXT, owner TEXT,
        remaining INTEGER NOT NULL DEFAULT 0 CHECK(remaining>=0), revoked INTEGER NOT NULL DEFAULT 0
      );
      CREATE INDEX IF NOT EXISTS by_owner ON orders(owner,revoked,remaining);
      CREATE UNIQUE INDEX IF NOT EXISTS by_receipt ON orders(receipt);
      CREATE TABLE IF NOT EXISTS pending_paid(id TEXT PRIMARY KEY, due INTEGER NOT NULL);
      CREATE INDEX IF NOT EXISTS by_due ON pending_paid(due);
      CREATE TABLE IF NOT EXISTS licenses(id TEXT PRIMARY KEY, purchase TEXT NOT NULL);
    `);
    if (
      !this.sql
        .exec("PRAGMA table_info(pending_paid)")
        .toArray()
        .some((column) => column.name === "total_cents")
    ) {
      this.sql.exec("ALTER TABLE pending_paid ADD COLUMN total_cents INTEGER");
    }
  }
  firstClick(visitor: string) {
    const now = Date.now();
    this.sql.exec("DELETE FROM clicks WHERE expires<=?", now);
    return this.sql.exec("INSERT OR IGNORE INTO clicks VALUES(?,?)", visitor, now + 30000).rowsWritten > 0;
  }
  balance(id: string) {
    return this.sql
      .exec<{ credits: number }>(
        `
      SELECT COALESCE((SELECT credits FROM accounts WHERE id=? AND EXISTS (SELECT 1 FROM claims WHERE owner=accounts.id)),0)
        + COALESCE(SUM(remaining),0) AS credits FROM orders WHERE owner=? AND revoked=0`,
        id,
        id,
      )
      .one().credits;
  }
  debit(id: string) {
    return this.ctx.storage.transactionSync(() => {
      const legacy = this.sql.exec(
        "UPDATE accounts SET credits=credits-1 WHERE id=? AND credits>0 AND EXISTS (SELECT 1 FROM claims WHERE owner=accounts.id)",
        id,
      ).rowsWritten;
      if (
        !legacy &&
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
  paid(
    order: string,
    pack: Pack,
    receipt: string | null,
    totalCents: number | null = null,
  ) {
    return this.ctx.storage.transaction(async (txn) => {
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
      if (historical) return false;
      if (!inserted) {
        // A later signed delivery can supply the missing email, never replace a proof.
        if (receipt)
          this.sql.exec(
            "UPDATE orders SET receipt=? WHERE id=? AND pack=? AND revoked=0 AND receipt IS NULL",
            receipt,
            order,
            pack,
          );
        return false;
      }
      if (totalCents === null) return true;
      this.sql.exec(
        "INSERT INTO pending_paid(id,due,total_cents) VALUES(?,?,?)",
        order,
        Date.now(),
        totalCents,
      );
      const alarm = await txn.getAlarm();
      const soon = Date.now() + 5000;
      if (alarm === null || alarm > soon) await txn.setAlarm(soon);
      return true;
    });
  }
  async alarm() {
    // Only alarms drain the queue. Arm recovery before yielding to the network.
    await this.ctx.storage.setAlarm(Date.now() + 60000);
    const batch = this.sql
      .exec<{ id: string; total_cents: number | null }>(
        "SELECT id,total_cents FROM pending_paid WHERE due<=? ORDER BY due LIMIT 5",
        Date.now(),
      )
      .toArray();
    await Promise.all(
      batch.map(async ({ id, total_cents }) => {
        // Legacy alarms have no signed total. Never infer it from pack prices.
        if (
          total_cents === null ||
          !Number.isSafeInteger(total_cents) ||
          total_cents <= 0 ||
          (await sendCheckoutPaid(id, total_cents))
        )
          this.sql.exec("DELETE FROM pending_paid WHERE id=?", id);
        else
          this.sql.exec(
            "UPDATE pending_paid SET due=? WHERE id=?",
            Date.now() + 60000,
            id,
          );
      }),
    );
    // Include orders received during fetch when replacing the recovery alarm.
    await this.ctx.storage.transaction(async (txn) => {
      const next = this.sql
        .exec<{ due: number }>(
          "SELECT due FROM pending_paid ORDER BY due LIMIT 1",
        )
        .toArray()[0];
      if (next) await txn.setAlarm(Math.max(Date.now() + 1000, next.due));
      else await txn.deleteAlarm();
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
