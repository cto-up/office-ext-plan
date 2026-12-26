/** A day as a number, so that a date has no hour and no time zone. */
export const dayOf = (iso: string): number =>
  Math.round(Date.parse(`${iso.slice(0, 10)}T00:00:00Z`) / 864e5);

export const isoOf = (day: number): string =>
  new Date(day * 864e5).toISOString().slice(0, 10);

/** Today where the person is. */
export function today(now = new Date()): number {
  return Math.round(
    Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) / 864e5
  );
}

const inWords = (day: number, locale: string, o: Intl.DateTimeFormatOptions) =>
  new Date(day * 864e5).toLocaleDateString(locale, { ...o, timeZone: "UTC" });

/** With the year only where it could be another one. */
export const short = (day: number, locale: string, now = today()): string =>
  inWords(day, locale, {
    day: "numeric",
    month: "short",
    ...(Math.abs(day - now) > 300 && { year: "numeric" }),
  });

export const long = (day: number, locale: string): string =>
  inWords(day, locale, { weekday: "long", day: "numeric", month: "long" });

/** "today", "tomorrow", "in 22 days". */
export const away = (day: number, locale: string, now = today()): string =>
  new Intl.RelativeTimeFormat(locale, { numeric: "auto" }).format(
    day - now,
    "day"
  );

/** 1 is Monday, 7 Sunday: the first day of a week where the person lives. */
export function firstOfWeek(locale: string): number {
  const at = new Intl.Locale(locale) as Intl.Locale & {
    getWeekInfo?: () => { firstDay: number };
    weekInfo?: { firstDay: number };
  };
  return (at.getWeekInfo?.() ?? at.weekInfo)?.firstDay ?? 1;
}

/** Day 0, 1 January 1970, was a Thursday. */
const weekday = (day: number) => ((((day + 3) % 7) + 7) % 7) + 1;

export const weekOf = (day: number, first: number): number =>
  day - ((weekday(day) - first + 7) % 7);
