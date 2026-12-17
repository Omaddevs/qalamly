import { describe, expect, it } from "vitest";
import { pickAnnouncement, type Seen } from "./announce";
import type { InboxState, Note } from "./inboxApi";

const NOW = Date.parse("2026-12-17T10:00:00Z");
const note = (id: string, hoursAgo: number, read = false): Note => ({
  id, kind: "update", title: id, body: "", link: null, read, expiresAt: null,
  createdAt: new Date(NOW - hoursAgo * 3600_000).toISOString(),
});
const state = (notifications: Note[], support: Partial<InboxState["support"]> = {}): InboxState => ({
  notifications,
  unread: notifications.filter((n) => !n.read).length,
  support: { status: "open", unread: 0, teamReadAt: null, updatedAt: null, lastAuthor: null, ...support },
});
const empty: Seen = { notes: [], support: null };

describe("pickAnnouncement", () => {
  it("shows the newest fresh unread notification once", () => {
    const st = state([note("b", 1), note("a", 5), note("old", 24 * 10)]);
    const first = pickAnnouncement(st, empty, NOW);
    expect(first.show).toMatchObject({ kind: "note", note: { id: "b" } });
    expect(first.seen.notes.sort()).toEqual(["a", "b", "old"]);
    expect(pickAnnouncement(st, first.seen, NOW).show).toBeNull();
  });

  it("does not announce read or stale notifications", () => {
    expect(pickAnnouncement(state([note("r", 1, true)]), empty, NOW).show).toBeNull();
    expect(pickAnnouncement(state([note("old", 24 * 4)]), empty, NOW).show).toBeNull();
  });

  it("puts the team's answer first, once per answer", () => {
    const st = state([note("n", 1)], { unread: 1, lastAuthor: "admin", updatedAt: "2026-12-17T09:59:00Z" });
    const first = pickAnnouncement(st, empty, NOW);
    expect(first.show).toEqual({ kind: "support", at: "2026-12-17T09:59:00Z" });
    expect(pickAnnouncement(st, first.seen, NOW).show).toBeNull();
    const again = state([], { unread: 2, lastAuthor: "admin", updatedAt: "2026-12-17T10:05:00Z" });
    expect(pickAnnouncement(again, first.seen, NOW).show?.kind).toBe("support");
  });

  it("marks what the user is already looking at without a card", () => {
    const st = state([note("n", 1)], { unread: 1, lastAuthor: "admin", updatedAt: "2026-12-17T09:59:00Z" });
    const out = pickAnnouncement(st, empty, NOW, { notes: true, support: true });
    expect(out.show).toBeNull();
    expect(out.seen).toEqual({ notes: ["n"], support: "2026-12-17T09:59:00Z" });
  });
});
