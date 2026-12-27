/** A plan by milestones: each with the cards it waits on. Office keeps the
 * links; nothing is kept here. */
import type { AppCard } from "office-ext-sdk";
import { dayOf } from "./days";
import { isDone, MILESTONE } from "./plan";

/** A card that a milestone waits on. */
export interface Row {
  /** Null for a card this person may not open. */
  id: string | null;
  title: string;
  done: boolean;
  due: number | null;
  /** Days since its due date, when it is not done. */
  late: number;
  /** Not done, and due after the milestone. */
  after: boolean;
  /** The card, when it is on this team's board; it can be changed here. */
  card?: AppCard;
  /** The team of a card of another board; null for the person's own. */
  team?: string | null;
}

export interface Stone {
  card: AppCard;
  due: number | null;
  /** Days since its own date, when it is not done. */
  late: number;
  rows: Row[];
  done: number;
  /** What puts it at risk: cards due after it, and cards already late. */
  after: number;
  behind: number;
  /** All that it waits on is done, and it is not. */
  ready: boolean;
}

const dueOf = (iso: string | null) => (iso ? dayOf(iso) : null);
const lateBy = (due: number | null, done: boolean, today: number) =>
  done || due === null ? 0 : Math.max(0, today - due);

/** What is still to do first, the late ones before the others; no date last. */
const byDue = (
  a: { done: boolean; due: number | null; title: string },
  b: { done: boolean; due: number | null; title: string },
) =>
  +a.done - +b.done ||
  (a.due ?? Infinity) - (b.due ?? Infinity) ||
  a.title.localeCompare(b.title);

function rowsOf(
  stone: AppCard,
  due: number | null,
  board: Map<string, AppCard>,
  today: number,
): Row[] {
  return stone.waitsOn
    .map((link): Row => {
      if (link.hidden)
        return {
          id: null,
          title: "",
          done: false,
          due: null,
          late: 0,
          after: false,
        };
      // The board is told of every change; a link only says how it was.
      const card = board.get(link.id);
      const at = card ?? link;
      const done = at.status === "DONE";
      const on = dueOf(at.dueOn);
      return {
        id: link.id,
        title: at.title,
        done,
        due: on,
        late: lateBy(on, done, today),
        after: !done && on !== null && due !== null && on > due,
        ...(card ? { card } : { team: link.team }),
      };
    })
    .sort((a, b) => +!a.id - +!b.id || byDue(a, b));
}

/** The milestones among cards, by date; those without one last. */
export const stonesOf = (
  cards: AppCard[],
  board: Map<string, AppCard>,
  today: number,
): Stone[] =>
  cards
    .filter((c) => c.type === MILESTONE)
    .map((card): Stone => {
      const due = dueOf(card.dueOn);
      const rows = rowsOf(card, due, board, today);
      const done = rows.filter((r) => r.done).length;
      const dated = due !== null && !isDone(card);
      return {
        card,
        due,
        late: lateBy(due, isDone(card), today),
        rows,
        done,
        after: dated ? rows.filter((r) => r.after).length : 0,
        behind: dated ? rows.filter((r) => r.late && !r.after).length : 0,
        ready: rows.length > 0 && done === rows.length && !isDone(card),
      };
    })
    .sort(
      (a, b) =>
        (a.due ?? Infinity) - (b.due ?? Infinity) ||
        a.card.title.localeCompare(b.card.title),
    );

/** The cards that none of these milestones waits on. */
export function outside(
  cards: AppCard[],
  stones: Stone[],
  today: number,
): Row[] {
  const under = new Set(stones.flatMap((s) => s.rows.map((r) => r.id)));
  return cards
    .filter((c) => c.type !== MILESTONE && !under.has(c.id))
    .map((card): Row => {
      const due = dueOf(card.dueOn);
      const done = isDone(card);
      return {
        id: card.id,
        title: card.title,
        done,
        due,
        late: lateBy(due, done, today),
        after: false,
        card,
      };
    })
    .sort(byDue);
}

export const waitsOnIt = (stone: Stone, id: string) =>
  stone.rows.some((r) => r.id === id);
