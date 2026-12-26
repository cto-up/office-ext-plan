import { describe, expect, it } from "vitest";
import {
  away,
  dayOf,
  firstOfWeek,
  isoOf,
  short,
  today,
  weekOf,
} from "../page/src/days";
import { wordsFor } from "../page/src/i18n";
import { MONTHS, pathOf, placeOf, WEEKS } from "../page/src/place";
import {
  changeOf,
  choiceFields,
  datesOf,
  entryOf,
  groupsOf,
  isBy,
  mayStart,
  movedBy,
  nextMilestone,
  rangeOf,
  undoOf,
  type Entry,
} from "../page/src/plan";
import { board, card, task } from "./board";

const { types } = board([]);
const NOW = dayOf("2027-01-14");
const entry = (c: ReturnType<typeof card>) =>
  entryOf(c, datesOf(c, types), NOW)!;
const d = (start: string | null, due: string | null) =>
  ({
    start: start && dayOf(start),
    due: due && dayOf(due),
  }) as { start: number | null; due: number | null };

describe("days", () => {
  it("counts the days of a month whose clock changes", () => {
    expect(dayOf("2027-04-01") - dayOf("2027-03-01")).toBe(31);
    expect(isoOf(dayOf("2028-02-29"))).toBe("2028-02-29");
  });
  it("is today where the person is, a minute before midnight too", () => {
    expect(isoOf(today(new Date(2027, 0, 14, 23, 59)))).toBe("2027-01-14");
    expect(isoOf(today(new Date(2027, 0, 14, 0, 1)))).toBe("2027-01-14");
  });
  it("starts the week as the person's country does", () => {
    const thursday = dayOf("2027-01-14");
    expect(isoOf(weekOf(thursday, 1))).toBe("2027-01-11");
    expect(isoOf(weekOf(thursday, 7))).toBe("2027-01-10");
    expect(isoOf(weekOf(dayOf("2027-01-11"), 1))).toBe("2027-01-11");
    expect([1, 7]).toContain(firstOfWeek("en-US"));
  });
  it("names the year only where it could be another one", () => {
    expect(short(dayOf("2027-02-01"), "en-GB", NOW)).toBe("1 Feb");
    expect(short(dayOf("2026-12-31"), "en-GB", NOW)).toBe("31 Dec");
    expect(short(dayOf("2028-02-01"), "en-GB", NOW)).toBe("1 Feb 2028");
    expect(away(NOW + 22, "en", NOW)).toBe("in 22 days");
  });
});

describe("what a card is", () => {
  it("is a bar with a start and a due date, a mark without a start, nothing without a due date", () => {
    expect(entry(task("a", "2027-01-20", "2027-02-01"))).toMatchObject(
      d("2027-01-20", "2027-02-01"),
    );
    expect(entry(card({ dueOn: "2027-02-01" }))).toMatchObject({
      start: null,
      due: dayOf("2027-02-01"),
    });
    expect(entry(card())).toBeNull();
  });
  it("is a mark on its due date when its start is after it", () => {
    expect(entry(task("a", "2027-02-10", "2027-02-01"))).toMatchObject({
      start: null,
      backwards: true,
      due: dayOf("2027-02-01"),
    });
  });
  it("does not use a start that its type hides", () => {
    const bug = card({
      type: "bug",
      dueOn: "2027-02-01",
      fields: { ctoup_plan_start: "2027-01-20" },
    });
    expect(entry(bug)).toMatchObject({ start: null, backwards: false });
  });
  it("is late from the day after its due date, never once done", () => {
    expect(entry(card({ dueOn: "2027-01-14" })).late).toBe(0);
    expect(entry(card({ dueOn: "2027-01-12" })).late).toBe(2);
    expect(entry(card({ dueOn: "2027-01-12", status: "DONE" })).late).toBe(0);
  });
  it("may take a start when it is a Task or has no type", () => {
    expect(mayStart(card(), types)).toBe(true);
    expect(mayStart(task("a", "", ""), types)).toBe(true);
    expect(mayStart(card({ type: "bug" }), types)).toBe(false);
    expect(mayStart(card({ type: "ctoup_plan_milestone" }), types)).toBe(false);
    // The extension's types left the board.
    expect(mayStart(card(), [types[0]!])).toBe(false);
  });
});

describe("a move", () => {
  const from = d("2027-01-20", "2027-01-25");
  it("moves both dates, or one end that stops at the other", () => {
    expect(movedBy(from, "all", -3)).toEqual(d("2027-01-17", "2027-01-22"));
    expect(movedBy(from, "start", 2)).toEqual(d("2027-01-22", "2027-01-25"));
    expect(movedBy(from, "start", 9)).toEqual(d("2027-01-25", "2027-01-25"));
    expect(movedBy(from, "due", -9)).toEqual(d("2027-01-20", "2027-01-20"));
  });
  it("gives a mark stretched to the left a start, and moves a mark alone", () => {
    expect(movedBy(d(null, "2027-01-25"), "start", -3)).toEqual(
      d("2027-01-22", "2027-01-25"),
    );
    expect(movedBy(d(null, "2027-01-25"), "all", 3)).toEqual(
      d(null, "2027-01-28"),
    );
  });
  it("leaves a start after the due date alone, and never writes one", () => {
    const wrong = d("2027-02-10", "2027-02-01");
    expect(movedBy(wrong, "all", 1)).toEqual(d("2027-02-10", "2027-02-02"));
    expect(movedBy(wrong, "start", -2)).toEqual(d("2027-01-30", "2027-02-01"));
    expect(movedBy(wrong, "start", 5)).toEqual(d("2027-02-01", "2027-02-01"));
  });
  it("sends what changes only, with what it replaces", () => {
    const c = task("a", "2027-01-20", "2027-01-25");
    expect(changeOf(c, types, from)).toBeNull();
    expect(changeOf(c, types, d("2027-01-20", "2027-01-26"))).toEqual({
      id: c.id,
      was: { dueOn: "2027-01-25" },
      set: { dueOn: "2027-01-26" },
    });
  });
  it("makes a card without a type a Task, in one change, and back in the order Office takes", () => {
    const c = card({ dueOn: "2027-01-25" });
    const change = changeOf(c, types, from)!;
    expect(change).toEqual({
      id: c.id,
      was: { type: null, fields: { ctoup_plan_start: null } },
      set: {
        type: "ctoup_plan_task",
        fields: { ctoup_plan_start: "2027-01-20" },
      },
    });
    expect(undoOf(change)).toEqual([
      {
        id: c.id,
        was: { fields: { ctoup_plan_start: "2027-01-20" } },
        set: { fields: { ctoup_plan_start: null } },
      },
      { id: c.id, was: { type: "ctoup_plan_task" }, set: { type: null } },
    ]);
  });
});

describe("groups", () => {
  const none = wordsFor("en").none;
  const cards = [
    task("Pages", "2027-01-20", "2027-01-25", {
      ownerId: "b",
      ownerName: "Ben",
      tags: ["x", "y"],
      fields: { ctoup_plan_start: "2027-01-20", stream: "ads" },
    }),
    card({
      title: "Live",
      dueOn: "2027-01-19",
      ownerId: "a",
      ownerName: "Ana",
      type: "ctoup_plan_milestone",
      fields: { stream: "web" },
    }),
    card({ title: "Loose", dueOn: "2027-01-18" }),
  ];
  const entries = cards.map(entry);
  const names = (by: string) =>
    groupsOf(entries, by, board([]), none, "en").map((g) => [
      g.name,
      ...g.entries.map((e) => e.card.title),
    ]);

  it("is by person, by tag with a card in each of its own, by type, or by a choice of the board in its order", () => {
    expect(names("person")).toEqual([
      ["Ana", "Live"],
      ["Ben", "Pages"],
      ["Nobody yet", "Loose"],
    ]);
    expect(names("tag")).toEqual([
      ["x", "Pages"],
      ["y", "Pages"],
      ["No tag", "Loose", "Live"],
    ]);
    expect(names("type")).toEqual([
      ["Task", "Pages"],
      ["Milestone", "Live"],
      ["No type", "Loose"],
    ]);
    expect(names("field.stream")).toEqual([
      ["Web", "Live"],
      ["Ads", "Pages"],
      ["Not said", "Loose"],
    ]);
  });
  it("offers the board's own choice fields, not the extension's", () => {
    expect(choiceFields(board([])).map((f) => f.key)).toEqual(["stream"]);
    expect(isBy("field.stream", board([]))).toBe(true);
    expect(isBy("field.gone", board([]))).toBe(false);
    expect(isBy("field.ctoup_plan_impact", board([]))).toBe(false);
  });
  it("keeps the line of a card while it is moved", () => {
    const [a, b] = [
      task("A", "2027-01-20", "2027-01-25"),
      task("B", "2027-01-22", "2027-01-25"),
    ];
    const moved = entryOf(
      a,
      d("2027-03-01", "2027-03-06"),
      NOW,
      datesOf(a, types),
    )!;
    expect(
      groupsOf([entry(b), moved], "tag", board([]), none, "en")[0]!.entries.map(
        (e) => e.card.title,
      ),
    ).toEqual(["A", "B"]);
  });
  it("finds the next milestone that is not done", () => {
    const m = (title: string, dueOn: string, status = "TODO") =>
      entry(card({ title, dueOn, status, type: "ctoup_plan_milestone" }));
    const list: Entry[] = [
      m("Later", "2027-03-01"),
      m("Past", "2027-01-01"),
      m("Done", "2027-01-15", "DONE"),
      m("Next", "2027-02-05"),
    ];
    expect(nextMilestone(list, NOW)?.card.title).toBe("Next");
  });
});

describe("the calendar and the address", () => {
  it("holds every card and today, and not a year typed wrong", () => {
    const r = rangeOf(
      [
        entry(card({ dueOn: "2026-10-01" })),
        entry(card({ dueOn: "2207-01-01" })),
      ],
      NOW,
      70,
    );
    expect(r.from).toBeLessThan(dayOf("2026-10-01"));
    expect(r.to - r.from).toBeLessThan(6 * 366);
  });
  it("keeps the grouping in the address, and reads one it does not know", () => {
    const view = "timeline" as const;
    expect(pathOf({ plan: "", by: "person", days: WEEKS, view })).toBe("");
    expect(pathOf({ plan: "p1", by: "person", days: WEEKS, view })).toBe("p1");
    const place = { plan: "all", by: "field.stream", days: MONTHS, view };
    expect(pathOf(place)).toBe("all/by=field.stream/show=months");
    expect(placeOf("all/by=field.stream/show=months")).toEqual(place);
    expect(placeOf("by=tag")).toEqual({
      plan: "",
      by: "tag",
      days: WEEKS,
      view,
    });
    expect(placeOf("")).toEqual({ plan: "", by: "person", days: WEEKS, view });
    // The milestones, of a plan or of a team that has none.
    for (const plan of ["", "p1"]) {
      const there = {
        plan,
        by: "person",
        days: WEEKS,
        view: "milestones" as const,
      };
      const path = plan ? "p1/milestones" : "milestones";
      expect(pathOf(there)).toBe(path);
      expect(placeOf(path)).toEqual(there);
    }
  });
});

it("has the same words in French", () => {
  const shape = (o: object): unknown =>
    Object.fromEntries(
      Object.entries(o).map(([k, v]) => [
        k,
        typeof v === "object" ? shape(v) : typeof v,
      ]),
    );
  expect(shape(wordsFor("fr-FR"))).toEqual(shape(wordsFor("en-US")));
});
