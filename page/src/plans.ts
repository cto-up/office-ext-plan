/** A plan is a name and a tag: its cards are those of the board with the tag. */
import type { AppCard, AppElement } from "office-app-sdk";
import {
  datesOf,
  entryOf,
  isDone,
  MILESTONE,
  nextMilestone,
  type Entry,
} from "./plan";
import type { AppCardType } from "office-app-sdk";

export interface Plan {
  id: string;
  name: string;
  tag: string;
  finishedAt?: string;
}

/** Finished ones included. */
export const MAX_PLANS = 50;
/** The longest tag Office takes, so that a tag can be the name. */
export const MAX_NAME = 40;
/** The most tags Office keeps on a card. */
export const MAX_TAGS = 20;

export function plansOf(
  elements: Record<string, AppElement>,
  locale: string,
): Plan[] {
  return Object.entries(elements)
    .flatMap(([id, e]) =>
      e.type === "plan" ? [{ ...(e as unknown as Omit<Plan, "id">), id }] : [],
    )
    .sort(
      (a, b) =>
        a.name.localeCompare(b.name, locale) || a.id.localeCompare(b.id),
    );
}

export const elementOf = ({ name, tag, finishedAt }: Omit<Plan, "id">) => ({
  type: "plan",
  name,
  tag,
  ...(finishedAt && { finishedAt }),
});

/** Later ones are greater: of two plans with one tag, the first stays. */
export const newId = (now = Date.now()): string =>
  `p${now.toString(36)}-${Math.random().toString(36).slice(2, 8).padEnd(6, "0")}`;

const cut = (text: string, to: number) => [...text].slice(0, to).join("");

/** "Trade fair in Lyon" is trade-fair-in-lyon: lower case, as Office keeps it. */
export const tagFor = (name: string): string =>
  cut(
    name
      .normalize("NFD")
      .replace(/\p{Diacritic}/gu, "")
      .normalize("NFC")
      .toLowerCase()
      .replace(/[^\p{L}\p{N}]+/gu, "-")
      .replace(/^-+/, ""),
    MAX_NAME,
  ).replace(/-+$/, "") || "plan";

/** The tag, or the first of tag-2, tag-3… that nothing has. */
export function freeTag(tag: string, taken: ReadonlySet<string>): string {
  if (!taken.has(tag)) return tag;
  for (let n = 2; ; n++) {
    const next = `${cut(tag, MAX_NAME - String(n).length - 1)}-${n}`;
    if (!taken.has(next)) return next;
  }
}

export const cardsWith = (tag: string, cards: AppCard[]): AppCard[] =>
  cards.filter((c) => c.tags.includes(tag));

export interface Sums {
  cards: number;
  done: number;
  late: Entry[];
  next: Entry | undefined;
  milestones: Entry[];
  /** From its first date to its last; null when no card has one. */
  from: number | null;
  to: number | null;
  people: { id: string; name: string }[];
}

export function sumsOf(
  cards: AppCard[],
  types: AppCardType[],
  today: number,
): Sums {
  const entries = cards.flatMap(
    (c) => entryOf(c, datesOf(c, types), today) ?? [],
  );
  const people = new Map<string, string>();
  for (const c of cards)
    if (c.ownerId) people.set(c.ownerId, c.ownerName ?? "");
  const days = entries.flatMap((e) => [e.start ?? e.due, e.due]);
  return {
    cards: cards.length,
    done: cards.filter(isDone).length,
    late: entries.filter((e) => e.late).sort((a, b) => a.due - b.due),
    next: nextMilestone(entries, today),
    milestones: entries
      .filter((e) => e.card.type === MILESTONE)
      .sort((a, b) => a.due - b.due),
    from: days.length ? Math.min(...days) : null,
    to: days.length ? Math.max(...days) : null,
    people: [...people].map(([id, name]) => ({ id, name })),
  };
}

/** The cards whose title, tag or owner has every word. */
export function found(cards: AppCard[], words: string): AppCard[] {
  const plain = (s: string) =>
    s
      .normalize("NFD")
      .replace(/\p{Diacritic}/gu, "")
      .toLowerCase();
  const all = plain(words).split(/\s+/).filter(Boolean);
  return cards.filter((c) => {
    const text = plain([c.title, c.ownerName ?? "", ...c.tags].join(" "));
    return all.every((w) => text.includes(w));
  });
}
