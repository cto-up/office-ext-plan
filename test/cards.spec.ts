import { flushPromises } from "@vue/test-utils";
import type {
  AppBoard,
  AppCard,
  AppCardChange,
  AppCardChanged,
  AppCardGone,
  OfficeApp,
} from "office-app-sdk";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { useCards } from "../page/src/cards";
import { dayOf } from "../page/src/days";
import { wordsFor } from "../page/src/i18n";
import { board, card, task } from "./board";

const w = wordsFor("en");
beforeEach(() => void vi.useFakeTimers());
afterEach(() => void vi.useRealTimers());

function office(cards: AppCard[], over: Partial<AppBoard> = {}) {
  let hear: (news: (AppCard | AppCardGone)[]) => void = () => {};
  const held = new Map(cards.map((c) => [c.id, c]));
  const changes: AppCardChange[][] = [];
  const answer = vi.fn(
    async (sent: AppCardChange[]): Promise<AppCardChanged[]> =>
      sent.map(({ id, set }) => {
        const c = held.get(id)!;
        const now = {
          ...c,
          ...set,
          fields: { ...c.fields, ...set?.fields },
          version: c.version + 1,
        } as AppCard;
        // Office puts it in the column of its status.
        if (set?.status === "DONE") now.columnId = "done";
        held.set(id, now);
        return { id, card: now };
      }),
  );
  const said: { sentence: string; undo?: () => void }[] = [];
  const read = vi.fn(async () => board(cards, over));
  const plan = useCards(
    {
      context: { locale: "en-GB" },
      board: read,
      onCards: (fn: typeof hear) => ((hear = fn), () => {}),
      changeCards: (sent: AppCardChange[]) => (
        changes.push(sent),
        answer(sent)
      ),
    } as unknown as OfficeApp,
    w,
    (sentence, undo) => said.push({ sentence, undo }),
  );
  return {
    plan,
    changes,
    said,
    answer,
    read,
    news: (n: (AppCard | AppCardGone)[]) => hear(n),
  };
}
const at = (start: string | null, due: string) => ({
  start: start ? dayOf(start) : null,
  due: dayOf(due),
});
const pages = () => task("Pages", "2027-01-20", "2027-01-25");

it("saves arrow keys pressed in a row as one change, and gives it back", async () => {
  const c = pages();
  const o = office([c]);
  await o.plan.load();
  o.plan.draftThenSave(c.id, at("2027-01-21", "2027-01-26"));
  o.plan.draftThenSave(c.id, at("2027-01-22", "2027-01-27"));
  expect(o.plan.datesNow(c)).toEqual(at("2027-01-22", "2027-01-27"));
  expect(o.changes).toEqual([]);
  await vi.runAllTimersAsync();
  expect(o.changes).toEqual([
    [
      {
        id: c.id,
        was: {
          dueOn: "2027-01-25",
          fields: { ctoup_plan_start: "2027-01-20" },
        },
        set: {
          dueOn: "2027-01-27",
          fields: { ctoup_plan_start: "2027-01-22" },
        },
      },
    ],
  ]);
  expect(o.said.at(-1)!.sentence).toMatch(
    /^Pages: 22 Jan( 2027)? to 27 Jan( 2027)?$/,
  );

  o.said.at(-1)!.undo!();
  await flushPromises();
  expect(o.changes[1]![0]!.set).toEqual(o.changes[0]![0]!.was);
  expect(o.said.at(-1)).toEqual({
    sentence: "Pages is as it was",
    undo: undefined,
  });
  expect(o.plan.drafts.value.size).toBe(0);
});

it("sends what the person saw, and says who won, when somebody moved the card meanwhile", async () => {
  const c = pages();
  const o = office([c]);
  await o.plan.load();
  o.plan.draft(c.id, at("2027-01-20", "2027-01-30"));
  const theirs = { ...c, dueOn: "2027-02-05", version: 2 };
  o.news([theirs]);
  o.answer.mockResolvedValueOnce([
    { id: c.id, card: theirs, code: "changed_since", message: "x" },
  ]);
  await o.plan.save(c.id);
  expect(o.changes[0]![0]!.was).toEqual({ dueOn: "2027-01-25" });
  expect(o.said.at(-1)!.sentence).toMatch(
    /^Somebody changed “Pages” meanwhile: it is now 20 Jan.* to 5 Feb.* Your change was not saved\.$/,
  );
  expect(o.said.at(-1)!.undo).toBeUndefined();
  expect(o.plan.datesNow(o.plan.cards.value.get(c.id)!)).toEqual(
    at("2027-01-20", "2027-02-05"),
  );
});

it("saves dates given while the last ones are being saved, after them", async () => {
  const c = pages();
  const o = office([c]);
  await o.plan.load();
  o.plan.draft(c.id, at("2027-01-20", "2027-01-26"));
  const first = o.plan.save(c.id);
  await Promise.resolve();
  await Promise.resolve();
  expect(o.changes).toHaveLength(1);
  o.plan.draft(c.id, at("2027-01-20", "2027-01-28"));
  await first;
  expect(o.plan.datesNow(c)).toEqual(at("2027-01-20", "2027-01-28"));
  await o.plan.save(c.id);
  expect(o.changes.map(([x]) => [x!.was?.dueOn, x!.set?.dueOn])).toEqual([
    ["2027-01-25", "2027-01-26"],
    ["2027-01-26", "2027-01-28"],
  ]);
});

it("shows the card where it was when Office does not take the change", async () => {
  const c = pages();
  const o = office([c]);
  await o.plan.load();
  o.answer.mockRejectedValueOnce(new Error("Too many changes this hour."));
  o.plan.draft(c.id, at("2027-01-20", "2027-01-30"));
  await o.plan.save(c.id);
  expect(o.said.at(-1)!.sentence).toBe("Too many changes this hour.");
  expect(o.plan.datesNow(c)).toEqual(at("2027-01-20", "2027-01-25"));
});

it("says that a card without a type is now a Task", async () => {
  const c = card({ title: "Texts", dueOn: "2027-01-25" });
  const o = office([c]);
  await o.plan.load();
  o.plan.draft(c.id, at("2027-01-20", "2027-01-25"));
  await o.plan.save(c.id);
  expect(o.said.at(-1)!.sentence).toMatch(/^Now a Task\. Texts: 20 Jan/);
  o.said.at(-1)!.undo!();
  await flushPromises();
  expect(o.changes[1]).toHaveLength(2);
});

it("changes nothing for whoever only reads", async () => {
  const c = pages();
  const o = office([c], { canChange: false });
  await o.plan.load();
  o.plan.draftThenSave(c.id, at("2027-01-21", "2027-01-26"));
  await vi.runAllTimersAsync();
  expect(o.changes).toEqual([]);
  expect(o.plan.datesNow(c)).toEqual(at("2027-01-20", "2027-01-25"));
});

it("keeps news that come while the board is read, and drops a card that is gone", async () => {
  const c = pages();
  const other = card({ dueOn: "2027-01-25" });
  const o = office([c, other]);
  const reading = o.plan.load();
  o.news([{ ...c, title: "Newer", version: 3 }]);
  await reading;
  expect(o.plan.cards.value.get(c.id)!.title).toBe("Newer");
  o.news([{ ...c, title: "Older", version: 2 }]);
  expect(o.plan.cards.value.get(c.id)!.title).toBe("Newer");
  o.plan.draft(other.id, at(null, "2027-01-26"));
  o.news([{ id: other.id, deleted: true }]);
  expect(o.plan.cards.value.has(other.id)).toBe(false);
  expect(o.said.at(-1)!.sentence).toBe(w.gone);
});

it("says why the cards were not read, and reads them again", async () => {
  const o = office([pages()]);
  o.read.mockRejectedValueOnce(new Error("No network."));
  await o.plan.load();
  expect(o.plan.failed.value).toBe("No network.");
  await o.plan.load();
  expect([o.plan.failed.value, o.plan.cards.value.size]).toEqual(["", 1]);
});

it("has a milestone wait on a card, says it, and gives it back", async () => {
  const stone = card({
    title: "Design approved",
    type: "ctoup_plan_milestone",
  });
  const c = pages();
  const o = office([stone, c]);
  await o.plan.load();
  await o.plan.link(stone, c.id, true);
  expect(o.changes).toEqual([[{ id: stone.id, waitsOn: { add: [c.id] } }]]);
  expect(o.said[0]!.sentence).toBe("Design approved now waits on Pages");
  o.said[0]!.undo!();
  await vi.runAllTimersAsync();
  expect(o.changes[1]).toEqual([{ id: stone.id, waitsOn: { remove: [c.id] } }]);
  expect(o.said[1]).toEqual({
    sentence: "Design approved is as it was",
    undo: undefined,
  });
  await o.plan.link(stone, c.id, true, true);
  expect(o.changes).toHaveLength(2);
  expect(o.said[2]!.sentence).toBe("Design approved already waits on Pages");
});

it("shows Office's own words when a link is refused", async () => {
  const [a, b] = [card(), card()];
  const o = office([a, b]);
  await o.plan.load();
  const message = "a card cannot wait on itself";
  o.answer.mockResolvedValueOnce([
    { id: a.id, code: "waits_on_itself", message },
  ]);
  await o.plan.link(a, b.id, true);
  expect(o.said).toEqual([{ sentence: message, undo: undefined }]);
});

it("ticks a card done, and Undo puts it back in its column", async () => {
  const c = card({ title: "Icons", status: "REVIEW", columnId: "review" });
  const o = office([c]);
  await o.plan.load();
  await o.plan.finish(c, true);
  o.said[0]!.undo!();
  await vi.runAllTimersAsync();
  expect(o.changes.flat()).toEqual([
    { id: c.id, was: { status: "REVIEW" }, set: { status: "DONE" } },
    { id: c.id, was: { columnId: "done" }, set: { columnId: "review" } },
  ]);
});
