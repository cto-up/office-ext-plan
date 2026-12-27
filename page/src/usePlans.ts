import type { AppCard, OfficeApp } from "office-ext-sdk";
import { computed, shallowRef } from "vue";
import type { Cards } from "./cards";
import { isoOf, today } from "./days";
import type { Words } from "./i18n";
import {
  cardsWith,
  elementOf,
  MAX_PLANS,
  newId,
  plansOf,
  type Plan,
} from "./plans";

type Say = (sentence: string, undo?: () => void) => void;

/** The team's plans, live: Office keeps them in the page's state. */
export function usePlans(app: OfficeApp, cards: Cards, w: Words, say: Say) {
  const plans = shallowRef<Plan[]>([]);
  /** Those made here, which may turn out to be the second with their tag. */
  const mine = new Set<string>();
  /** The one whose dialog is still open: it says there why it was not kept. */
  let making = "";
  let lost = "";
  const read = () => {
    plans.value = plansOf(app.elements, app.context.locale);
    for (const id of mine) void yieldTo(id);
  };
  read();
  const stop = app.onChange(read);

  const canEdit = computed(() => app.canEdit && !!cards.board.value?.canChange);
  const full = computed(() => plans.value.length >= MAX_PLANS);
  const of = (id: string) => plans.value.find((p) => p.id === id);

  /** Two people made a plan with one tag at once: the first stays. */
  async function yieldTo(id: string) {
    const own = of(id);
    const first =
      own && plans.value.find((p) => p.tag === own.tag && p.id < id);
    if (!own || !first) return;
    mine.delete(id);
    const why = w.tagTaken(own.name, own.tag, first.name);
    if (id === making) lost = why;
    else say(why);
    await app.apply([{ op: "del", id }]).catch(() => say(w.failed));
  }

  type Ops = Parameters<OfficeApp["apply"]>[0];
  async function keep(ops: Ops): Promise<boolean> {
    try {
      await app.apply(ops);
      return true;
    } catch (e) {
      say((e as Error).message || w.failed);
      return false;
    }
  }
  const put = ({ id, ...plan }: Plan) =>
    keep([{ op: "put", id, element: elementOf(plan) }]);

  /** Answers its id, or why it was not made. */
  async function make(
    name: string,
    tag: string,
    picked: AppCard[],
  ): Promise<{ id?: string; why?: string }> {
    if (full.value) return { why: w.tooManyPlans(MAX_PLANS) };
    const id = newId();
    making = id;
    mine.add(id);
    try {
      await app.apply([{ op: "put", id, element: elementOf({ name, tag }) }]);
      if (!of(id)) return { why: lost };
      await add(tag, picked);
      return of(id) ? { id } : { why: lost };
    } catch (e) {
      mine.delete(id);
      return { why: (e as Error).message || w.failed };
    } finally {
      making = "";
    }
  }

  async function add(tag: string, picked: AppCard[]) {
    const kept = await cards.retag(
      picked.map((c) => c.id),
      { add: tag },
    );
    if (kept.length) say(w.notAdded(kept));
  }

  async function rename(plan: Plan, name: string) {
    await put({ ...plan, name });
  }

  async function finish(plan: Plan, on: boolean) {
    const { finishedAt: _, ...open } = plan;
    if (await put(on ? { ...open, finishedAt: isoOf(today()) } : open))
      say((on ? w.finished : w.reopened)(plan.name), () => void put(plan));
  }

  /** Never deletes a card: it takes the tag off them, when asked to. */
  async function remove(plan: Plan, tagToo: boolean) {
    const had = cardsWith(plan.tag, [...cards.cards.value.values()]).map(
      (c) => c.id,
    );
    if (!(await keep([{ op: "del", id: plan.id }]))) return;
    const kept = tagToo ? await cards.retag(had, { remove: plan.tag }) : [];
    say(
      [w.deleted(plan.name), kept.length ? w.tagKept(kept) : ""]
        .join(" ")
        .trim(),
      () => {
        void put(plan);
        if (tagToo) void cards.retag(had, { add: plan.tag });
      },
    );
  }

  return { plans, canEdit, full, of, make, add, rename, finish, remove, stop };
}

export type Plans = ReturnType<typeof usePlans>;
