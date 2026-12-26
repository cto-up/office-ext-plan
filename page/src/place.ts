/** Where the person is, in the page's address: the plan, how its cards are
 * grouped, and how much of the calendar shows. */
export interface Place {
  /** Empty for all plans, EVERY for every card of the board. */
  plan: string;
  by: string;
  days: number;
  view: "timeline" | "milestones";
}

export const EVERY = "all";
const STONES = "milestones";
export const WEEKS = 70;
export const MONTHS = 150;

export function placeOf(path: string): Place {
  const all = path.split("/").filter(Boolean);
  const parts = all.filter((part) => part !== STONES);
  const said = new Map(
    parts
      .filter((part) => part.includes("="))
      .map((part) => part.split("=", 2) as [string, string]),
  );
  return {
    plan: parts[0]?.includes("=") ? "" : (parts[0] ?? ""),
    by: said.get("by") ?? "person",
    days: said.get("show") === "months" ? MONTHS : WEEKS,
    view: all.includes(STONES) ? STONES : "timeline",
  };
}

export const pathOf = ({ plan, by, days, view }: Place): string =>
  [
    ...(plan ? [plan] : []),
    ...(view === STONES ? [STONES] : []),
    ...(by === "person" ? [] : [`by=${by}`]),
    ...(days === MONTHS ? ["show=months"] : []),
  ].join("/");
