import { beforeEach, describe, expect, it } from "vitest";
import {
  chatTitle, currentChatId, dayGroup, deleteChats, getChat, groupByDay, keepLive, listActivity, listChats, liveMessages,
  matchesQuery, MAX_ACTIVITY, MAX_KEPT_FILE_CHARS, recordActivity, resetHistoryForTests, saveChat, setCurrentChat,
  storableMessages, updateChat, remoteChat, applyRemote, onRemoteChats, onLocalChange, allLocal, localItem,
} from "./store";
import type { ChatMessage } from "../../modules/chat/types";
import { relativeTime } from "../../modules/history/time";
import { plainSnippet } from "../../modules/history/HistoryView";

const user = (text: string, extra: Partial<ChatMessage> = {}): ChatMessage => ({ id: `u${text}`, role: "user", text, ...extra });
const bot = (text: string, extra: Partial<ChatMessage> = {}): ChatMessage => ({ id: `a${text}`, role: "assistant", text, ...extra });

beforeEach(() => resetHistoryForTests());

describe("chat history", () => {
  it("titles a chat by its first question, on one line and short", () => {
    expect(chatTitle([user("  Salom\n  dunyo ")], "x")).toBe("Salom dunyo");
    expect(chatTitle([user("a".repeat(200))], "x")).toHaveLength(80);
    expect(chatTitle([user("", { attachments: [{ kind: "text", name: "hisobot.docx", text: "…" }] })], "x")).toBe("hisobot.docx");
    expect(chatTitle([], "Yangi suhbat")).toBe("Yangi suhbat");
  });

  it("keeps no undo steps, no empty answer and no huge files", () => {
    const big = "A".repeat(MAX_KEPT_FILE_CHARS + 1);
    const out = storableMessages([
      user("q", { attachments: [{ kind: "image", name: "big.png", mediaType: "image/png", data: big }, { kind: "image", name: "small.png", mediaType: "image/png", data: "AAAA" }] }),
      bot("done", { undo: [] as never, excelActions: [] }),
      bot(""),
    ]);
    expect(out).toHaveLength(2);
    expect(out[0]?.attachments?.map((a) => a.name)).toEqual(["small.png"]);
    expect(out[0]?.droppedFiles).toEqual(["big.png"]);
    expect("undo" in (out[1] as object)).toBe(false);
  });

  it("saves, lists newest first per account and app, renames, pins and deletes", async () => {
    await saveChat({ id: "c1", owner: "u1", app: "word", messages: [user("birinchi"), bot("javob")], fallbackTitle: "x" });
    await new Promise((r) => setTimeout(r, 2));
    await saveChat({ id: "c2", owner: "u1", app: "word", messages: [user("ikkinchi")], fallbackTitle: "x" });
    await saveChat({ id: "c3", owner: "u2", app: "word", messages: [user("begona")], fallbackTitle: "x" });
    await saveChat({ id: "c4", owner: "u1", app: "excel", messages: [user("excel")], fallbackTitle: "x" });
    expect((await listChats("u1", "word")).map((c) => c.id)).toEqual(["c2", "c1"]);

    await updateChat("c1", { title: "  Mening   hisobotim ", pinned: true });
    await saveChat({ id: "c1", owner: "u1", app: "word", messages: [user("birinchi"), bot("javob"), user("yana")], fallbackTitle: "x" });
    const c1 = await getChat("c1");
    expect(c1?.title).toBe("Mening hisobotim");
    expect(c1?.pinned).toBe(true);
    expect(c1?.messages).toHaveLength(3);

    setCurrentChat("u1", "word", "c1");
    keepLive("c1", [user("x")]);
    await deleteChats(["c1"]);
    expect(await getChat("c1")).toBeNull();
    expect(currentChatId("u1", "word")).toBeNull();
    expect(liveMessages("c1")).toBeNull();
  });

  it("does not save a conversation with nothing in it", async () => {
    expect(await saveChat({ id: "c", owner: "u", app: "word", messages: [bot("")], fallbackTitle: "x" })).toBeNull();
    expect(await listChats("u", "word")).toEqual([]);
  });
});

describe("activity history", () => {
  it("records results, newest first, skips empty ones and keeps at most the limit", async () => {
    await recordActivity({ owner: "u", app: "word", kind: "translate", label: "uz → en", input: "salom", output: "hello" });
    await recordActivity({ owner: "u", app: "word", kind: "writer", label: "x", output: "   " });
    const list = await listActivity("u", "word");
    expect(list).toHaveLength(1);
    expect(list[0]).toMatchObject({ kind: "translate", input: "salom", output: "hello" });

    for (let i = 0; i < MAX_ACTIVITY + 5; i++) await recordActivity({ owner: "u", app: "excel", kind: "formula", label: "A1", output: `=${i}` });
    const excel = await listActivity("u", "excel");
    expect(excel).toHaveLength(MAX_ACTIVITY);
  });
});

describe("grouping and search", () => {
  const now = new Date(2026, 11, 16, 15, 0).getTime();
  it("puts entries under local-day headings", () => {
    expect(dayGroup(new Date(2026, 11, 16, 0, 5).getTime(), now)).toBe("today");
    expect(dayGroup(new Date(2026, 11, 15, 23, 59).getTime(), now)).toBe("yesterday");
    expect(dayGroup(new Date(2026, 11, 11).getTime(), now)).toBe("week");
    expect(dayGroup(new Date(2026, 10, 20).getTime(), now)).toBe("month");
    expect(dayGroup(new Date(2026, 0, 1).getTime(), now)).toBe("older");
    const groups = groupByDay([{ at: now, pin: false }, { at: now - 86_400_000, pin: true }, { at: now - 86_400_000, pin: false }], (x) => x.at, (x) => x.pin, now);
    expect(groups.map((g) => [g.group, g.items.length])).toEqual([["pinned", 1], ["today", 1], ["yesterday", 1]]);
  });

  it("matches every word, case folded", () => {
    expect(matchesQuery("", "x")).toBe(true);
    expect(matchesQuery("HISOBOT yil", "Yillik hisobot")).toBe(true);
    expect(matchesQuery("отчёт", "Годовой ОТЧЁТ")).toBe(true);
    expect(matchesQuery("hisobot reja", "Yillik hisobot")).toBe(false);
  });

  it("shows times briefly", () => {
    expect(relativeTime(new Date(2026, 11, 16, 9, 5).getTime(), "uz", now)).toBe("09:05");
    expect(relativeTime(new Date(2026, 11, 14, 9, 5).getTime(), "uz", now)).toBe("Duş, 09:05");
    expect(relativeTime(new Date(2026, 9, 3).getTime(), "uz", now)).toBe("3-okt");
    expect(relativeTime(new Date(2025, 9, 3).getTime(), "uz", now)).toBe("3-okt 2025");
  });

  it("previews Markdown as plain text", () => {
    expect(plainSnippet("## Sarlavha\n- **qalin** va `kod`\n| a | b |")).toBe("Sarlavha qalin va kod a b");
  });
});

describe("sync with other devices", () => {
  it("sends a chat without its pictures, keeps small text files, and leaves out the owner", async () => {
    const rec = await saveChat({
      id: "c1", owner: "u1", app: "word", fallbackTitle: "x",
      messages: [user("q", { attachments: [{ kind: "image", name: "a.png", mediaType: "image/png", data: "AAAA" }, { kind: "text", name: "t.txt", text: "matn" }] }), bot("javob")],
    });
    const item = remoteChat(rec!);
    expect(item).toMatchObject({ id: "c1", kind: "chat", app: "word", rev: rec!.rev });
    expect("owner" in (item.data as object)).toBe(false);
    const msgs = (item.data as { messages: ChatMessage[] }).messages;
    expect(msgs[0]?.attachments?.map((a) => a.name)).toEqual(["t.txt"]);
    expect(msgs[0]?.droppedFiles).toEqual(["a.png"]);
  });

  it("takes in newer copies only, keeps this device's files, applies deletes and tells the chat", async () => {
    const rec = await saveChat({
      id: "c1", owner: "u1", app: "word", fallbackTitle: "x",
      messages: [user("q", { attachments: [{ kind: "image", name: "a.png", mediaType: "image/png", data: "AAAA" }] }), bot("javob")],
    });
    const seen: string[] = [];
    const off = onRemoteChats((ids) => seen.push(...ids));
    const remote = remoteChat(rec!);
    // The same version (our own, back from the server) changes nothing.
    expect(await applyRemote("u1", [remote])).toBe(0);
    const msgs = (remote.data as { messages: ChatMessage[] }).messages;
    const newer = { ...remote, rev: remote.rev + 10, data: { ...remote.data, title: "Boşqa qurilmadan", messages: [...msgs, user("yana")] } };
    expect(await applyRemote("u1", [newer])).toBe(1);
    const got = await getChat("c1");
    expect(got?.title).toBe("Boşqa qurilmadan");
    expect(got?.owner).toBe("u1");
    expect(got?.messages[0]?.attachments?.[0]?.name).toBe("a.png");
    expect(got?.messages[0]?.droppedFiles).toBeUndefined();
    expect(got?.messages).toHaveLength(3);
    expect(seen).toEqual(["c1"]);

    await recordActivity({ owner: "u1", app: "word", kind: "translate", label: "x", output: "y" });
    const act = (await listActivity("u1", "word"))[0]!;
    expect(await applyRemote("u1", [{ id: "c1", kind: "chat", app: "word", rev: 1, deleted: true }, { id: act.id, kind: "activity", app: "word", rev: 1, deleted: true }])).toBe(2);
    expect(await getChat("c1")).toBeNull();
    expect(await listActivity("u1", "word")).toEqual([]);
    off();
  });

  it("reports local changes for upload, with deletes", async () => {
    const changes: string[] = [];
    const off = onLocalChange((c) => changes.push(`${c.store}:${c.id}:${c.deleted ? "del" : "put"}`));
    await saveChat({ id: "c1", owner: "u1", app: "word", messages: [user("q")], fallbackTitle: "x" });
    await updateChat("c1", { pinned: true });
    await deleteChats(["c1"]);
    expect(changes).toEqual(["chats:c1:put", "chats:c1:put", "chats:c1:del"]);
    expect(await allLocal("u1")).toEqual([]);
    expect(await localItem("chats", "c1")).toBeNull();
    off();
  });
});
