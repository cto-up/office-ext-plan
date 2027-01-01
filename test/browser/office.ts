/** A page that stands for Office: one board in memory, and a frame for each
 * person, sandboxed as Office's own. It checks `was` as Office does. */
import type { Page } from "@playwright/test";
import type { AppBoard, AppCard, AppElement, AppOp } from "office-ext-sdk";
import { readFileSync } from "node:fs";
import { APP_SANDBOX, appSrcdoc } from "office-ext-sdk/frame";

/** The day n days from now. */
export const day = (n: number) => {
  const now = new Date();
  return new Date(
    Date.UTC(now.getFullYear(), now.getMonth(), now.getDate() + n),
  )
    .toISOString()
    .slice(0, 10);
};

export interface Person {
  id: string;
  locale?: string;
  path?: string;
  /** The card whose button opened the page. */
  card?: { id: string; title: string };
}
declare global {
  interface Window {
    office: {
      cards: Map<string, AppCard>;
      calls: { who: string; method: string; params: any }[];
      paths: Record<string, string>;
      elements: Record<string, AppElement>;
      apply: (ops: AppOp[]) => number;
      /** Where Back leads. */
      goTo: (who: string, path: string, card?: Person["card"]) => void;
      change: (id: string, set: Partial<AppCard>) => void;
      quiet: boolean;
      /** Who may not open which cards. */
      hidden: Record<string, string[]>;
    };
  }
}

const LIGHT = {
  background: "40 17% 94%",
  foreground: "215 18% 13%",
  card: "60 20% 98%",
  "card-foreground": "215 18% 13%",
  popover: "60 20% 98%",
  "popover-foreground": "215 18% 13%",
  primary: "218 39% 19%",
  "primary-foreground": "60 20% 98%",
  muted: "40 13% 91%",
  "muted-foreground": "212 8% 36%",
  accent: "40 13% 91%",
  "accent-foreground": "215 18% 13%",
  border: "42 13% 85%",
  input: "216 6% 52%",
  ring: "214 42% 42%",
};
const DARK = {
  ...LIGHT,
  background: "218 22% 9%",
  foreground: "40 17% 94%",
  card: "218 20% 12%",
  "card-foreground": "40 17% 94%",
  popover: "218 20% 14%",
  "popover-foreground": "40 17% 94%",
  primary: "40 17% 94%",
  "primary-foreground": "218 39% 12%",
  muted: "218 16% 18%",
  "muted-foreground": "216 10% 68%",
  accent: "218 16% 20%",
  "accent-foreground": "40 17% 94%",
  border: "218 14% 24%",
  input: "218 10% 46%",
  ring: "213 55% 66%",
};

export async function openOffice(
  page: Page,
  board: AppBoard,
  people: Person[],
  {
    dark = false,
    elements = {} as Record<string, AppElement>,
    hidden = {} as Record<string, string[]>,
    /** Cards of another board, with its team. */
    elsewhere = [] as (AppCard & { team: string })[],
  } = {},
) {
  const bundle = appSrcdoc(
    readFileSync(
      new URL("../../apps/ctoup_plan_timeline/index.html", import.meta.url),
      "utf8",
    ),
  );
  const size = page.viewportSize()!;
  await page.setContent(
    `<!doctype html><title>Office</title><body style="margin:0">${people
      .map(
        (p) =>
          `<iframe id="${p.id}" title="${p.id}" sandbox="${APP_SANDBOX}" style="display:block;border:0;width:${size.width}px;height:${size.height / people.length}px"></iframe>`,
      )
      .join("")}`,
  );
  await page.evaluate(
    ({ board, people, bundle, theme, elements, hidden, elsewhere }) => {
      const cards = new Map(board.cards.map((c) => [c.id, c]));
      const frame = (id: string) =>
        document.getElementById(id) as HTMLIFrameElement;
      const tell = (id: string, m: object) =>
        frame(id).contentWindow!.postMessage({ v: 1, ...m }, "*");
      // Who waits on what is kept once, and read as each person may see it.
      const links = board.cards.flatMap((c) =>
        c.waitsOn.map((l) => [c.id, l.hidden ? "" : l.id] as const),
      );
      const others = new Map(elsewhere.map((c) => [c.id, c]));
      const seen = (who: string, c: AppCard): AppCard => {
        const at = (id: string) => {
          const l = cards.get(id) ?? others.get(id);
          if (!l || hidden[who]?.includes(id)) return { hidden: true as const };
          const { title, status, dueOn } = l;
          const team = others.get(id)?.team ?? "Marketing";
          return { id, title, status, dueOn, team };
        };
        return {
          ...c,
          waitsOn: links.filter(([a]) => a === c.id).map(([, b]) => at(b)),
          neededBy: links.filter(([, b]) => b === c.id).map(([a]) => at(a)),
        };
      };
      const heard = (...of: AppCard[]) => {
        if (!window.office.quiet)
          for (const p of people)
            tell(p.id, { event: "cards", data: of.map((c) => seen(p.id, c)) });
      };
      const same = (a: unknown, b: unknown) =>
        JSON.stringify(a ?? null) === JSON.stringify(b ?? null);
      let version = 0;
      window.office = {
        elements,
        apply(ops) {
          version++;
          for (const op of ops)
            if (op.op === "put") elements[op.id] = op.element;
            else delete elements[op.id];
          for (const p of people)
            tell(p.id, {
              event: "ops",
              data: { version, ops, userId: "", clientId: "" },
            });
          return version;
        },
        goTo: (who, path, card) =>
          tell(who, { event: "navigate", data: { path, card } }),
        cards,
        calls: [],
        paths: {},
        quiet: false,
        hidden,
        change(id, set) {
          const c = {
            ...cards.get(id)!,
            ...set,
            version: cards.get(id)!.version + 1,
          };
          cards.set(id, c);
          heard(c);
        },
      };
      const answer = (who: string, method: string, params: any): unknown => {
        window.office.calls.push({ who, method, params });
        if (method === "connect") {
          const p = people.find((x) => x.id === who)!;
          return {
            elements: structuredClone(elements),
            version,
            canEdit: true,
            me: { userId: who, name: who, color: "#123456" },
            locale: p.locale ?? "en-GB",
            surface: "full_page",
            full: false,
            page: { path: p.path ?? "" },
            card: p.card,
            theme,
          };
        }
        if (method === "apply")
          return { version: window.office.apply(params.ops) };
        if (method === "board")
          return {
            ...board,
            cards: [...cards.values()].map((c) => seen(who, c)),
          };
        if (method === "action")
          return params.args.cards.map((asked: any) => {
            const id = `10000000-0000-4000-8000-${String(cards.size).padStart(12, "0")}`;
            const made = { ...board.cards[0]!, ownerId: null, ownerName: null };
            Object.assign(made, {
              status: "TODO",
              columnId: "todo",
              type: null,
            });
            cards.set(id, { ...made, tags: [], ...asked, id, version: 1 });
            heard(cards.get(id)!);
            return { elementId: "", itemId: id };
          });
        if (method === "navigate") window.office.paths[who] = params.path;
        if (method !== "changeCards") return true;
        return params.changes.map(
          ({ id, was = {}, set = {}, waitsOn }: any) => {
            const c = cards.get(id)!;
            const { fields = {}, ...rest } = was;
            const stale =
              Object.entries(rest).some(([k, v]) => !same((c as any)[k], v)) ||
              Object.entries(fields).some(([k, v]) => !same(c.fields[k], v));
            const unsaid = Object.keys(set).find(
              (k) => k !== "fields" && !(k in was),
            );
            if (unsaid)
              return {
                id,
                code: "field_invalid",
                message: `was.${unsaid} is missing.`,
              };
            if (stale)
              return {
                id,
                card: seen(who, c),
                code: "changed_since",
                message: "It changed.",
              };
            const { add = [], remove = [] } = waitsOn ?? {};
            if (add.includes(id))
              return { id, code: "waits_on_itself", message: "Not on itself." };
            for (const on of add) links.push([id, on]);
            for (const on of remove)
              links.splice(
                links.findIndex(([a, b]) => a === id && b === on),
                1,
              );
            const next = { ...c.fields, ...set.fields };
            for (const k of Object.keys(next))
              if (next[k] === null) delete next[k];
            if (set.tags?.length > 20)
              return {
                id,
                code: "invalid_tags",
                message: "A card has 20 tags at most.",
              };
            const column = board.columns.find((x) =>
              set.columnId ? x.id === set.columnId : x.kind === set.status,
            );
            window.office.change(id, {
              ...set,
              ...(column && { columnId: column.id, status: column.kind }),
              fields: next,
            });
            return { id, card: seen(who, cards.get(id)!) };
          },
        );
      };
      window.addEventListener("message", (e) => {
        const who = people.find(
          (p) => frame(p.id).contentWindow === e.source,
        )?.id;
        if (who)
          tell(who, {
            id: e.data.id,
            result: answer(who, e.data.method, e.data.params),
          });
      });
      for (const p of people) frame(p.id).srcdoc = bundle;
    },
    {
      board,
      people,
      elements,
      hidden,
      elsewhere,
      bundle,
      theme: {
        dark,
        vars: {
          ...(dark ? DARK : LIGHT),
          secondary: LIGHT.muted,
          "secondary-foreground": LIGHT.foreground,
          destructive: "0 70% 45%",
        },
        tokens: {
          error: dark ? "14 85% 66%" : "14 75% 38%",
          radius: "0.5rem",
          spacing: "0.25rem",
        },
      },
    },
  );
  return Object.fromEntries(
    people.map((p) => [
      p.id,
      page.frameLocator(`#${p.id}`).frameLocator("iframe"),
    ]),
  );
}
