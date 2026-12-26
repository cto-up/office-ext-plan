/** Where the person is, in the page's address: how the cards are grouped, and
 * how much of the calendar shows. */
export interface Place {
  by: string;
  days: number;
}

export const WEEKS = 70;
export const MONTHS = 150;

export function placeOf(path: string): Place {
  const said = new Map(
    path
      .split("/")
      .filter((part) => part.includes("="))
      .map((part) => part.split("=", 2) as [string, string])
  );
  return {
    by: said.get("by") ?? "person",
    days: said.get("show") === "months" ? MONTHS : WEEKS,
  };
}

export const pathOf = ({ by, days }: Place): string =>
  [
    ...(by === "person" ? [] : [`by=${by}`]),
    ...(days === MONTHS ? ["show=months"] : []),
  ].join("/");
