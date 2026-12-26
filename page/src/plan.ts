/** What a card is on the timeline, and what a move changes on it. The cards are
 * the plan: nothing else is kept. */
import type {
  AppBoard,
  AppCard,
  AppCardChange,
  AppCardType,
  AppCardValues,
} from "office-app-sdk";
import { dayOf, isoOf } from "./days";

export const START = "ctoup_plan_start";
export const TASK = "ctoup_plan_task";
export const MILESTONE = "ctoup_plan_milestone";
export const RISK = "ctoup_plan_risk";
const OWN = "ctoup_plan_";

export interface Dates {
  start: number | null;
  due: number | null;
}

export interface Entry {
  card: AppCard;
  /** Null when it is drawn as a mark on its due date. */
  start: number | null;
  due: number;
  /** Days since its due date, when it is not done; 0 when it is not late. */
  late: number;
  /** Its start is after its due date: the mark says why it is no bar. */
  backwards: boolean;
  /** Where it stands in its group: a card being moved keeps its line. */
  order: number;
}

const showsStart = (card: AppCard, types: AppCardType[]): boolean =>
  !!types.find((t) => t.key === card.type)?.fields.includes(START);

/** A card without a type may take a start: it becomes a Task. */
export const mayStart = (card: AppCard, types: AppCardType[]): boolean =>
  showsStart(card, types) || (!card.type && types.some((t) => t.key === TASK));

export function datesOf(card: AppCard, types: AppCardType[]): Dates {
  const start = card.fields[START];
  return {
    // A value the type hides is kept by Office, and is not this card's now.
    start:
      showsStart(card, types) && typeof start === "string"
        ? dayOf(start)
        : null,
    due: card.dueOn ? dayOf(card.dueOn) : null,
  };
}

export const isDone = (card: AppCard): boolean => card.status === "DONE";

/** The card at these dates; none without a due date. */
export function entryOf(
  card: AppCard,
  { start, due }: Dates,
  today: number,
  saved: Dates = { start, due },
): Entry | null {
  if (due === null) return null;
  const backwards = start !== null && start > due;
  return {
    card,
    start: backwards ? null : start,
    due,
    late: isDone(card) ? 0 : Math.max(0, today - due),
    backwards,
    order: Math.min(saved.start ?? Infinity, saved.due ?? due),
  };
}

/** How it is drawn: what is not begun is pale, what is done is grey. */
export const lookOf = (card: AppCard): "todo" | "doing" | "done" =>
  isDone(card) ? "done" : card.status === "TODO" ? "todo" : "doing";

export type Edge = "start" | "due" | "all";

/** The dates after a drag of n days; an end never goes past the other. */
export function movedBy({ start, due }: Dates, edge: Edge, n: number): Dates {
  if (due === null) return { start, due };
  // A start after the due date is not this drag's to write.
  const own = start !== null && start <= due ? start : null;
  if (edge === "start") return { start: Math.min((own ?? due) + n, due), due };
  if (edge === "due" || start !== own)
    return { start, due: Math.max(due + n, own ?? -Infinity) };
  return { start: own === null ? null : own + n, due: due + n };
}

/** What one write changes for the card to have these dates; null when it has
 * them. A card without a type that gets a start is a Task from then on. */
export function changeOf(
  card: AppCard,
  types: AppCardType[],
  to: Dates,
): AppCardChange | null {
  const now = datesOf(card, types);
  const was: AppCardValues = {};
  const set: AppCardValues = {};
  if (to.due !== now.due) {
    was.dueOn = card.dueOn;
    set.dueOn = to.due === null ? null : isoOf(to.due);
  }
  if (to.start !== now.start) {
    was.fields = { [START]: card.fields[START] ?? null };
    set.fields = { [START]: to.start === null ? null : isoOf(to.start) };
    if (!card.type) {
      was.type = null;
      set.type = TASK;
    }
  }
  return Object.keys(set).length ? { id: card.id, was, set } : null;
}

/** The way back. A card that became a Task gives its start back first: Office
 * takes no value for a field its type does not show. */
export function undoOf({
  id,
  was = {},
  set = {},
}: AppCardChange): AppCardChange[] {
  if (!("type" in set)) return [{ id, was: set, set: was }];
  const { type: typeNow, ...now } = set;
  const { type: typeWas, ...before } = was;
  return [
    { id, was: now, set: before },
    { id, was: { type: typeNow }, set: { type: typeWas } },
  ];
}

// ---- Groups ---------------------------------------------------------------

export interface Group {
  key: string;
  name: string;
  entries: Entry[];
}

/** "person", "tag", "type", or "field.<key>": it is in the address too. */
export type By = string;

export interface NoneWords {
  person: string;
  tag: string;
  type: string;
  value: string;
}

/** The fields to group by: the choices of the board's own, never of Plan. */
export const choiceFields = (board: AppBoard) =>
  board.fields.filter((f) => f.kind === "choice" && !f.key.startsWith(OWN));

export const isBy = (by: string, board: AppBoard): boolean =>
  ["person", "tag", "type"].includes(by) ||
  choiceFields(board).some((f) => by === `field.${f.key}`);

export function groupsOf(
  entries: Entry[],
  by: By,
  board: AppBoard,
  none: NoneWords,
  locale: string,
): Group[] {
  const field = by.startsWith("field.") ? by.slice(6) : "";
  const known: { key: string; name: string }[] =
    by === "type"
      ? board.types.map((t) => ({ key: t.key, name: t.label }))
      : field
        ? (board.fields.find((f) => f.key === field)?.choices ?? []).map(
            (c) => ({ key: c.key, name: c.label }),
          )
        : [];
  const valuesOf = (c: AppCard): { key: string; name: string }[] => {
    if (by === "person")
      return c.ownerId
        ? [{ key: c.ownerId, name: c.ownerName ?? c.ownerId }]
        : [];
    if (by === "tag") return c.tags.map((tag) => ({ key: tag, name: tag }));
    const key = by === "type" ? c.type : c.fields[field];
    if (typeof key !== "string" || !key) return [];
    return [known.find((k) => k.key === key) ?? { key, name: key }];
  };
  const groups = new Map<string, Group>();
  const put = (key: string, name: string, e: Entry) => {
    const g = groups.get(key) ?? { key, name, entries: [] };
    g.entries.push(e);
    groups.set(key, g);
  };
  const noneName = field ? none.value : none[by as "person" | "tag" | "type"];
  for (const e of entries) {
    const values = valuesOf(e.card);
    for (const v of values) put(v.key, v.name, e);
    if (!values.length) put("", noneName, e);
  }
  const place = (g: Group) => {
    if (!g.key) return Infinity;
    const at = known.findIndex((k) => k.key === g.key);
    return at < 0 ? known.length : at;
  };
  for (const g of groups.values())
    g.entries.sort(
      (a, b) =>
        a.order - b.order ||
        a.card.title.localeCompare(b.card.title, locale) ||
        a.card.id.localeCompare(b.card.id),
    );
  return [...groups.values()].sort((a, b) => {
    const pa = place(a);
    const pb = place(b);
    return pa === pb ? a.name.localeCompare(b.name, locale) : pa - pb;
  });
}

/** The first milestone to come that is not done. */
export const nextMilestone = (entries: Entry[], today: number) =>
  entries
    .filter(
      (e) => e.card.type === MILESTONE && !isDone(e.card) && e.due >= today,
    )
    .sort((a, b) => a.due - b.due)[0];

// ---- The calendar ---------------------------------------------------------

/** A date typed wrong, such as 2207, must not make a page of 180 years. */
const FAR = 5 * 366;
const MARGIN = 14;

/** The days to draw: today, every card, and room to move one later. */
export function rangeOf(entries: Entry[], today: number, shown: number) {
  let from = today - MARGIN;
  let to = today + shown;
  for (const e of entries) {
    from = Math.min(from, (e.start ?? e.due) - MARGIN);
    to = Math.max(to, e.due + 2 * MARGIN);
  }
  return {
    from: Math.max(from, today - FAR),
    to: Math.min(to, today + FAR),
  };
}

export const between = (n: number, low: number, high: number) =>
  Math.min(high, Math.max(low, n));
