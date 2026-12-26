/** What a phone shows: a list by when, and a new day in two taps. */
import type { AppCard, AppCardType } from "office-app-sdk";
import { firstOfWeek, weekOf } from "./days";
import { datesOf, isDone, type Dates, type Entry } from "./plan";

export type When = "late" | "now" | "next" | "later";
const WEEKS_NEXT = 4;

/** What is not done, by when: late; begun or due this week; in the four weeks
 * after; the rest. */
export function byWhen(
  entries: Entry[],
  today: number,
  locale: string,
): { when: When; entries: Entry[] }[] {
  const week = weekOf(today, firstOfWeek(locale)) + 6;
  const whenOf = (e: Entry): When => {
    if (e.late) return "late";
    const from = e.start ?? e.due;
    return from <= week
      ? "now"
      : from <= week + 7 * WEEKS_NEXT
        ? "next"
        : "later";
  };
  const open = entries
    .filter((e) => !isDone(e.card))
    .sort((a, b) =>
      whenOf(a) === "next" || whenOf(a) === "later"
        ? (a.start ?? a.due) - (b.start ?? b.due)
        : a.due - b.due,
    );
  return (["late", "now", "next", "later"] as const)
    .map((when) => ({ when, entries: open.filter((e) => whenOf(e) === when) }))
    .filter((g) => g.entries.length);
}

/** Tomorrow, the next Monday and in a week, each day once. */
export function quickDays(today: number) {
  const monday = weekOf(today, 1) + 7;
  return [
    { key: "tomorrow" as const, day: today + 1 },
    { key: "monday" as const, day: monday },
    { key: "week" as const, day: today + 7 },
  ].filter(({ day }, i, all) => all.findIndex((d) => d.day === day) === i);
}

/** Due on day. A card that starts after it moves whole. */
export function dueOnDay({ start, due }: Dates, day: number): Dates {
  if (start === null || start <= day) return { start, due: day };
  return {
    start: due === null || start > due ? day : day - (due - start),
    due: day,
  };
}

/** The first other card its owner starts between the card's date and the new
 * one: moving the card runs into it. */
export function startsBefore(
  card: AppCard,
  cards: AppCard[],
  types: AppCardType[],
  day: number,
  today: number,
): { card: AppCard; start: number } | undefined {
  if (!card.ownerId) return undefined;
  const from = Math.max(datesOf(card, types).due ?? today, today);
  return cards
    .flatMap((c) => {
      if (c.id === card.id || c.ownerId !== card.ownerId || isDone(c))
        return [];
      const { start } = datesOf(c, types);
      return start !== null && start >= from && start <= day
        ? [{ card: c, start }]
        : [];
    })
    .sort((a, b) => a.start - b.start)[0];
}
