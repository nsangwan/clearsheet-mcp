import { DurableObject } from "cloudflare:workers";
export class BillingLedgerDO extends DurableObject<Env> {
  private sql = this.ctx.storage.sql;
  constructor(ctx: DurableObjectState, env: Env) {
    super(ctx, env);
    this.sql.exec(
      "CREATE TABLE IF NOT EXISTS accounts(id TEXT PRIMARY KEY, credits INTEGER NOT NULL CHECK(credits>=0)); CREATE TABLE IF NOT EXISTS claims(id TEXT PRIMARY KEY, owner TEXT NOT NULL)",
    );
  }
  balance(id: string) {
    return (
      this.sql
        .exec<{ credits: number }>(
          "SELECT credits FROM accounts WHERE id=?",
          id,
        )
        .toArray()[0]?.credits ?? 100
    );
  }
  debit(id: string) {
    return this.ctx.storage.transactionSync(() => {
      this.sql.exec("INSERT OR IGNORE INTO accounts VALUES(?,100)", id);
      return (
        this.sql
          .exec<{ credits: number }>(
            "UPDATE accounts SET credits=credits-1 WHERE id=? AND credits>0 RETURNING credits",
            id,
          )
          .toArray()[0]?.credits ?? null
      );
    });
  }
  redeem(id: string, key: string, amount: number) {
    return this.ctx.storage.transactionSync(() => {
      const added = this.sql.exec(
        "INSERT OR IGNORE INTO claims VALUES(?,?)",
        key,
        id,
      ).rowsWritten;
      if (added)
        this.sql.exec(
          "INSERT INTO accounts VALUES(?,?) ON CONFLICT(id) DO UPDATE SET credits=credits+?",
          id,
          100 + amount,
          amount,
        );
      return {
        creditsAdded: added ? amount : 0,
        creditsRemaining: this.balance(id),
        conflict:
          !added &&
          this.sql.exec("SELECT owner FROM claims WHERE id=?", key).one()
            .owner !== id,
      };
    });
  }
  recordOrder(id: string) {
    return !!this.sql.exec(
      "INSERT OR IGNORE INTO claims VALUES(?,'order')",
      "order:" + id,
    ).rowsWritten;
  }
}
