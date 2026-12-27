import { flushPromises } from "@vue/test-utils";
import type {
  AppCard,
  AppCardChange,
  AppElement,
  AppOp,
  OfficeApp,
} from "office-ext-sdk";
import { expect, it, describe, vi } from "vitest";
import { useCards } from "../page/src/cards";
import { dayOf, monthsOf, isoOf } from "../page/src/days";
import { wordsFor } from "../page/src/i18n";
import {
  cardsWith,
  elementOf,
  found,
  freeTag,
  MAX_NAME,
  MAX_PLANS,
  newId,
  plansOf,
  sumsOf,
  tagFor,
} from "../page/src/plans";
import { usePlans } from "../page/src/usePlans";
import { board, card, task } from "./board";

const w = wordsFor("en");
const NOW = dayOf("2027-01-14");
const { types } = board([]);

describe("the tag of a name", () => {
  it.each([
    ["Trade fair in Lyon", "trade-fair-in-lyon"],
    ["  Été 2027 : l'équipe ! ", "ete-2027-l-equipe"],
    ["发布", "发布"],
    ["🚀", "plan"],
    [`${"a".repeat(39)} b`, "a".repeat(39)],
  ])("%s is %s", (name, tag) => expect(tagFor(name)).toBe(tag));
  it("is the first that nothing has, never over the longest", () => {
    expect(freeTag("fair", new Set())).toBe("fair");
    expect(freeTag("fair", new Set(["fair", "fair-2"]))).toBe("fair-3");
    const long = "a".repeat(MAX_NAME);
    expect(freeTag(long, new Set([long]))).toBe(
      `${"a".repeat(MAX_NAME - 2)}-2`,
    );
  });
});

it("sums a plan: what is done, late and next, its days and its people", () => {
  const ana = { ownerId: "a", ownerName: "Ana" };
  const cards = [
    task("Site", "2027-01-05", "2027-01-12", ana),
    task("Talks", "2027-01-02", "2027-01-08", { status: "DONE", ...ana }),
    card({
      title: "Approved",
      dueOn: "2027-02-05",
      type: "ctoup_plan_milestone",
      ownerId: "b",
      ownerName: "Ben",
    }),
    card({ title: "Loose" }),
  ];
  const s = sumsOf(cards, types, NOW);
  expect([
    s.cards,
    s.done,
    s.late.map((e) => e.card.title),
    s.next?.card.title,
  ]).toEqual([4, 1, ["Site"], "Approved"]);
  expect([isoOf(s.from!), isoOf(s.to!)]).toEqual(["2027-01-02", "2027-02-05"]);
  expect(s.people.map((p) => p.name)).toEqual(["Ana", "Ben"]);
  expect(sumsOf([card()], types, NOW)).toMatchObject({
    cards: 1,
    from: null,
    to: null,
  });
});

it("finds cards by word, tag or person, without accents", () => {
  const cards = [
    card({ title: "Réserver le stand", tags: ["lyon"] }),
    card({ title: "Badges", ownerName: "Chloé" }),
  ];
  expect(found(cards, "reserver LYON")).toEqual([cards[0]]);
  expect(found(cards, "chloe")).toEqual([cards[1]]);
  expect(found(cards, " ")).toHaveLength(2);
});

it("names the first day of each month between two days", () => {
  expect(monthsOf(dayOf("2026-12-15"), dayOf("2027-03-01")).map(isoOf)).toEqual(
    ["2027-01-01", "2027-02-01"],
  );
});

function office(cards: AppCard[], elements: Record<string, AppElement> = {}) {
  const held = new Map(cards.map((c) => [c.id, c]));
  let heard = () => {};
  const calls: AppCardChange[][] = [];
  const said: { sentence: string; undo?: () => void }[] = [];
  const apply = vi.fn(async (ops: AppOp[]) => {
    outside(ops);
    return 1;
  });
  const outside = (ops: AppOp[]) => {
    for (const op of ops)
      if (op.op === "put") elements[op.id] = op.element;
      else delete elements[op.id];
    heard();
  };
  const app = {
    context: { locale: "en" },
    canEdit: true,
    elements,
    apply,
    onChange: (fn: () => void) => ((heard = fn), () => {}),
    onCards: () => () => {},
    board: async () => board(cards),
    changeCards: async (sent: AppCardChange[]) => {
      calls.push(sent);
      return sent.map(({ id, was, set }) => {
        const c = held.get(id)!;
        if (JSON.stringify(c.tags) !== JSON.stringify(was?.tags))
          return { id, card: c, code: "changed_since", message: "x" };
        const now = { ...c, ...set, version: c.version + 1 } as AppCard;
        held.set(id, now);
        return { id, card: now };
      });
    },
  } as unknown as OfficeApp;
  const say = (sentence: string, undo?: () => void) =>
    void said.push({ sentence, undo });
  const list = useCards(app, w, say);
  const team = usePlans(app, list, w, say);
  return { app, apply, outside, calls, held, said, list, team, elements };
}
const tagsOf = (o: ReturnType<typeof office>, c: AppCard) =>
  o.held.get(c.id)!.tags;

describe("the plans of a team", () => {
  it("makes one, tags its cards 50 a call, and never the same card twice", async () => {
    const cards = Array.from({ length: 51 }, () => card({ tags: ["x"] }));
    cards.push(card({ tags: ["fair"] }));
    const o = office(cards);
    await o.list.load();
    const { id } = await o.team.make("Fair", "fair", cards);
    expect(o.team.of(id!)).toEqual({
      id,
      type: "plan",
      name: "Fair",
      tag: "fair",
    });
    expect(o.calls.map((c) => c.length)).toEqual([50, 1]);
    expect(tagsOf(o, cards[0]!)).toEqual(["x", "fair"]);
    expect(cardsWith("fair", [...o.list.cards.value.values()])).toHaveLength(
      52,
    );
  });

  it("names a card that has 20 tags, and adds the others", async () => {
    const full = card({
      title: "Full",
      tags: Array.from({ length: 20 }, (_, i) => `t${i}`),
    });
    const nineteen = card({ tags: full.tags.slice(1) });
    const o = office([full, nineteen]);
    await o.list.load();
    await o.team.make("Fair", "fair", [full, nineteen]);
    expect(tagsOf(o, nineteen)).toHaveLength(20);
    expect(tagsOf(o, full)).toHaveLength(20);
    expect(o.said).toEqual([
      {
        sentence: "Not added: “Full” (it has 20 tags already)",
        undo: undefined,
      },
    ]);
  });

  it("keeps a tag that somebody else put on meanwhile", async () => {
    const c = card({ tags: ["a"] });
    const o = office([c]);
    await o.list.load();
    o.held.set(c.id, { ...c, tags: ["a", "theirs"], version: 2 });
    await o.team.make("Fair", "fair", [c]);
    expect(tagsOf(o, c)).toEqual(["a", "theirs", "fair"]);
    expect(o.said).toEqual([]);
  });

  it("takes the 50th, finished ones included, and refuses the 51st with the limit", async () => {
    const some = Object.fromEntries(
      Array.from({ length: MAX_PLANS - 1 }, (_, i) => [
        `p${i}`,
        elementOf({
          name: `P${i}`,
          tag: `p${i}`,
          ...(i === 0 && { finishedAt: "2027-01-01" }),
        }),
      ]),
    );
    const o = office([], some);
    await o.list.load();
    expect((await o.team.make("Fiftieth", "fiftieth", [])).id).toBeTruthy();
    const { id, why } = await o.team.make("More", "more", []);
    expect([id, why]).toEqual([undefined, expect.stringContaining("50 plans")]);
    expect(Object.keys(o.elements)).toHaveLength(MAX_PLANS);
  });

  it("gives way to a plan with the same tag made a moment before, and says so", async () => {
    const o = office([]);
    await o.list.load();
    o.apply.mockImplementationOnce(async (ops) => {
      o.outside(ops);
      o.outside([
        {
          op: "put",
          id: "p0-first",
          element: elementOf({ name: "Fair!", tag: "fair" }),
        },
      ]);
      return 2;
    });
    const { id, why } = await o.team.make("Fair", "fair", []);
    expect(id).toBeUndefined();
    expect(why).toMatch(
      /“Fair” was not kept: “Fair!” was made a moment before, with the same tag, fair/,
    );
    await flushPromises();
    expect(Object.keys(o.elements)).toEqual(["p0-first"]);
  });

  it("gives way too when the first one is heard of later, and stays when it was the first", async () => {
    const o = office([]);
    await o.list.load();
    const { id } = await o.team.make("Fair", "fair", []);
    o.outside([
      {
        op: "put",
        id: "zz",
        element: elementOf({ name: "Second", tag: "fair" }),
      },
    ]);
    expect(o.team.of(id!)).toBeTruthy();
    o.outside([
      {
        op: "put",
        id: "p0",
        element: elementOf({ name: "First", tag: "fair" }),
      },
    ]);
    await flushPromises();
    expect(o.team.of(id!)).toBeUndefined();
    expect(o.said.at(-1)!.sentence).toContain(
      "“First” was made a moment before",
    );
  });

  it("renames without a change of tag, finishes and opens again", async () => {
    const o = office([], { p1: elementOf({ name: "Fair", tag: "fair" }) });
    await o.list.load();
    await o.team.rename(o.team.of("p1")!, "Lyon");
    expect(o.elements.p1).toEqual({ type: "plan", name: "Lyon", tag: "fair" });
    await o.team.finish(o.team.of("p1")!, true);
    expect(o.elements.p1!.finishedAt).toMatch(/^\d{4}-\d\d-\d\d$/);
    o.said.at(-1)!.undo!();
    await flushPromises();
    expect(o.elements.p1).toEqual({ type: "plan", name: "Lyon", tag: "fair" });
  });

  it("deletes a plan and never a card; the tag goes when asked, and Undo gives all back", async () => {
    const c = card({ tags: ["fair", "x"] });
    const o = office([c], { p1: elementOf({ name: "Fair", tag: "fair" }) });
    await o.list.load();
    await o.team.remove(o.team.of("p1")!, false);
    expect([Object.keys(o.elements), tagsOf(o, c)]).toEqual([
      [],
      ["fair", "x"],
    ]);
    o.said.at(-1)!.undo!();
    await flushPromises();
    await o.team.remove(o.team.of("p1")!, true);
    expect(tagsOf(o, c)).toEqual(["x"]);
    o.said.at(-1)!.undo!();
    await flushPromises();
    expect([Object.keys(o.elements), tagsOf(o, c)]).toEqual([
      ["p1"],
      ["x", "fair"],
    ]);
  });

  it("says why Office did not take it", async () => {
    const o = office([]);
    await o.list.load();
    o.apply.mockRejectedValueOnce(new Error("No network."));
    expect(await o.team.make("Fair", "fair", [])).toEqual({
      why: "No network.",
    });
  });

  it("makes later ids greater, and reads the plans by name", () => {
    expect(newId(2e12) > newId(1.9e12)).toBe(true);
    expect(
      plansOf(
        {
          a: elementOf({ name: "Zoo", tag: "z" }),
          b: elementOf({ name: "Été", tag: "e" }),
          c: { type: "x" },
        },
        "fr",
      ).map((p) => p.name),
    ).toEqual(["Été", "Zoo"]);
  });
});
