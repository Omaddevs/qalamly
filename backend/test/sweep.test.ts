import { describe, expect, it } from "vitest";
import { isoIn, openDb, RECEIPT_KEEP_DAYS, sweep } from "../src/db.js";

const DAY = 24 * 3600_000;

describe("sweep: receipt files", () => {
  it("deletes payment and donation receipt files older than a year, keeps the rows and newer files", () => {
    const db = openDb(":memory:");
    const now = isoIn(0);
    db.prepare("INSERT INTO users (id, email, created_at, updated_at) VALUES ('u1', 'a@b.uz', ?, ?)").run(now, now);
    const pay = db.prepare(`INSERT INTO payments (id, user_id, product, amount, pay_amount, units, days, method, card,
      receipt_mime, receipt_size, receipt_hash, status, created_at) VALUES (?, 'u1', 'word', 49000, 49000, 80, 30, 'humo', '9860', 'image/png', 3, ?, 'approved', ?)`);
    const don = db.prepare(`INSERT INTO donations (id, user_id, amount, method, card, receipt_mime, receipt_size, receipt_hash, created_at)
      VALUES (?, 'u1', 10000, 'humo', '9860', 'image/png', 3, ?, ?)`);
    pay.run("old", "h1", isoIn(-(RECEIPT_KEEP_DAYS + 1) * DAY));
    pay.run("new", "h2", isoIn(-(RECEIPT_KEEP_DAYS - 1) * DAY));
    don.run("dold", "h3", isoIn(-(RECEIPT_KEEP_DAYS + 1) * DAY));
    don.run("dnew", "h4", isoIn(-10 * DAY));
    const file = Buffer.from([1, 2, 3]);
    for (const id of ["old", "new"]) db.prepare("INSERT INTO payment_receipts (payment_id, data) VALUES (?, ?)").run(id, file);
    for (const id of ["dold", "dnew"]) db.prepare("INSERT INTO donation_receipts (donation_id, data) VALUES (?, ?)").run(id, file);

    sweep(db);

    const ids = (sql: string) => (db.prepare(sql).all() as { id: string }[]).map((r) => r.id).sort();
    expect(ids("SELECT payment_id AS id FROM payment_receipts")).toEqual(["new"]);
    expect(ids("SELECT donation_id AS id FROM donation_receipts")).toEqual(["dnew"]);
    expect(ids("SELECT id FROM payments")).toEqual(["new", "old"]);
    expect(ids("SELECT id FROM donations")).toEqual(["dnew", "dold"]);
  });
});
