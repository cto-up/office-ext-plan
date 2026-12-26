import { describe, expect, it } from "vitest";
import { dayOf, isoOf } from "../page/src/days";
import { byWhen, dueOnDay, quickDays, startsBefore } from "../page/src/phone";
import { datesOf, entryOf } from "../page/src/plan";
import { board, card, task } from "./board";

const { types } = board([]);
/** A Thursday. */
const NOW = dayOf("2027-01-14");
const at = (start: string | null, due: string) => ({
  start: start ? dayOf(start) : null,
  due: dayOf(due),
});

describe("the list of a phone", () => {
  const cards = [
    card({ title: "late", dueOn: "2027-01-12" }),
    task("begun", "2027-01-04", "2027-03-01"),
    card({ title: "sunday", dueOn: "2027-01-17" }),
    task("monday", "2027-01-18", "2027-01-20"),
    card({ title: "in 4 weeks", dueOn: "2027-02-14" }),
    card({ title: "after", dueOn: "2027-02-15" }),
    card({ title: "done", dueOn: "2027-01-12", status: "DONE" }),
  ];
  const list = (locale: string) =>
    byWhen(
      cards.map((c) => entryOf(c, datesOf(c, types), NOW)!),
      NOW,
      locale,
    ).map((g) => [g.when, ...g.entries.map((e) => e.card.title)]);
  it("is late, now, next and later, with what is done left out", () => {
    expect(list("fr-FR")).toEqual([
      ["late", "late"],
      ["now", "sunday", "begun"],
      ["next", "monday", "in 4 weeks"],
      ["later", "after"],
    ]);
  });
  it("ends the week as the person's country does", () => {
    // In the United States, Sunday 17 is the first day of the next week.
    expect(list("en-US").find(([w]) => w === "now")).toEqual(["now", "begun"]);
  });
});

describe("a new day", () => {
  it("is tomorrow, Monday or in a week, each once", () => {
    const days = (iso: string) =>
      quickDays(dayOf(iso)).map((q) => [q.key, isoOf(q.day)]);
    expect(days("2027-01-14")).toEqual([
      ["tomorrow", "2027-01-15"],
      ["monday", "2027-01-18"],
      ["week", "2027-01-21"],
    ]);
    expect(days("2027-01-17")).toEqual([
      ["tomorrow", "2027-01-18"],
      ["week", "2027-01-24"],
    ]);
    expect(days("2027-01-18")).toEqual([
      ["tomorrow", "2027-01-19"],
      ["monday", "2027-01-25"],
    ]);
  });
  it("keeps the start, and moves a card whole that starts after it", () => {
    expect(
      dueOnDay(at("2027-01-04", "2027-01-12"), dayOf("2027-01-18")),
    ).toEqual(at("2027-01-04", "2027-01-18"));
    expect(
      dueOnDay(at("2027-02-01", "2027-02-05"), dayOf("2027-01-18")),
    ).toEqual(at("2027-01-14", "2027-01-18"));
    expect(
      dueOnDay(at("2027-02-10", "2027-02-01"), dayOf("2027-01-18")),
    ).toEqual(at("2027-01-18", "2027-01-18"));
    expect(dueOnDay({ start: null, due: null }, NOW)).toEqual({
      start: null,
      due: NOW,
    });
  });
  it("runs into what its owner starts before it, not into what anybody else does", () => {
    const eli = { ownerId: "e", ownerName: "Eli" };
    const late = task("Site", "2027-01-04", "2027-01-12", eli);
    const next = task("Templates", "2027-01-16", "2027-02-12", eli);
    const cards = [
      late,
      next,
      task("Begun", "2027-01-10", "2027-02-12", eli),
      task("Hers", "2027-01-15", "2027-02-12", { ownerId: "a" }),
    ];
    expect(
      startsBefore(late, cards, types, dayOf("2027-01-18"), NOW)?.card.title,
    ).toBe("Templates");
    expect(
      startsBefore(late, cards, types, dayOf("2027-01-15"), NOW),
    ).toBeUndefined();
    expect(
      startsBefore(
        { ...late, ownerId: null },
        cards,
        types,
        dayOf("2027-01-18"),
        NOW,
      ),
    ).toBeUndefined();
  });
});
