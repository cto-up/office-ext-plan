import type { AppCard } from "office-app-sdk";
import { expect, it } from "vitest";
import { dayOf } from "../page/src/days";
import { outside, stonesOf } from "../page/src/milestones";
import { card } from "./board";

const today = dayOf("2027-02-01");
const stone = (title: string, dueOn: string | null, waits: AppCard[] = []) =>
  card({
    title,
    dueOn,
    type: "ctoup_plan_milestone",
    waitsOn: waits.map(({ id, title, status, dueOn }) => ({
      id,
      title,
      status,
      dueOn,
      team: "Marketing",
    })),
  });
const read = (cards: AppCard[], shown = cards) =>
  stonesOf(shown, new Map(cards.map((c) => [c.id, c])), today);

it("puts milestones by date, each with what is late first and what is done last", () => {
  const [late, soon, never, done] = [
    card({ title: "Site", dueOn: "2027-01-30" }),
    card({ title: "Pages", dueOn: "2027-02-04" }),
    card({ title: "Cookies" }),
    card({ title: "Talks", dueOn: "2027-01-02", status: "DONE" }),
  ];
  const live = stone("Site live", "2027-03-09");
  const approved = stone("Approved", "2027-02-05", [done, never, soon, late]);
  const party = stone("Party", null);
  const all = [party, live, approved, late, soon, never, done];
  const stones = read(all);
  expect(stones.map((s) => s.card.title)).toEqual([
    "Approved",
    "Site live",
    "Party",
  ]);
  expect(stones[0]).toMatchObject({ done: 1, after: 0, behind: 1, late: 0 });
  expect(stones[0]!.rows.map((r) => [r.title, r.late])).toEqual([
    ["Site", 2],
    ["Pages", 0],
    ["Cookies", 0],
    ["Talks", 0],
  ]);
});

it("is at risk by a card due after it, as the board has it now", () => {
  const c = card({ title: "Pages", dueOn: "2027-01-29" });
  const s = stone("Approved", "2027-02-05", [c]);
  // The link says how it was; the board says where it is.
  const moved = { ...c, dueOn: "2027-02-08" };
  expect(read([s, moved])[0]).toMatchObject({ after: 1, behind: 0 });
  expect(read([s, { ...moved, status: "DONE" }])[0]).toMatchObject({
    after: 0,
    ready: true,
  });
  expect(read([{ ...s, status: "DONE" }, moved])[0]!.after).toBe(0);
});

it("is never at risk without a date", () => {
  const c = card({ dueOn: "2027-01-02" });
  expect(read([stone("Party", null, [c]), c])[0]).toMatchObject({
    after: 0,
    behind: 0,
  });
});

it("counts a card this person may not see, and is not ready before it", () => {
  const c = card({ status: "DONE" });
  const s = stone("Approved", "2027-02-05", [c]);
  s.waitsOn.push({ hidden: true });
  const [found] = read([s, c]);
  expect(found).toMatchObject({ done: 1, ready: false });
  expect(found!.rows.map((r) => r.id)).toEqual([c.id, null]);
});

it("shows a card of another board, without what is not known of it", () => {
  const c = card({ title: "Keys", dueOn: "2027-02-09" });
  const [found] = read([stone("Approved", "2027-02-05", [c])]);
  expect(found!.after).toBe(1);
  expect(found!.rows[0]).toMatchObject({ title: "Keys", team: "Marketing" });
  expect(found!.rows[0]!.card).toBeUndefined();
});

it("leaves apart the cards that no milestone of the plan waits on", () => {
  const [a, b, done] = [
    card({ title: "A", dueOn: "2027-02-09" }),
    card({ title: "B" }),
    card({ title: "C", status: "DONE" }),
  ];
  const mine = stone("Approved", "2027-02-05", [a]);
  const elsewhere = stone("Of another plan", "2027-02-05", [b]);
  const plan = [mine, a, done, b];
  const stones = read([...plan, elsewhere], plan);
  expect(outside(plan, stones, today).map((r) => r.title)).toEqual(["B", "C"]);
});
