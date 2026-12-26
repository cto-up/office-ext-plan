import { computed, ref, shallowRef, triggerRef } from "vue";
import type {
  AppBoard,
  AppCard,
  AppCardChange,
  OfficeApp,
} from "office-app-sdk";
import { short } from "./days";
import type { Words } from "./i18n";
import { changeOf, datesOf, undoOf, type Dates } from "./plan";
import { MAX_TAGS } from "./plans";

/** Somebody who holds an arrow key makes one change, not thirty. */
const PAUSE_MS = 600;
/** The most Office takes in one call. */
const A_CALL = 50;

type Say = (sentence: string, undo?: () => void) => void;

/** The team's cards, live, and the dates this person is giving them. A date
 * shows at once; Office says whether it is kept. */
export function useCards(app: OfficeApp, w: Words, say: Say) {
  const { locale } = app.context;
  const board = shallowRef<AppBoard>();
  const cards = shallowRef(new Map<string, AppCard>());
  const failed = ref("");
  /** The dates being given, by card: not saved yet. */
  const drafts = shallowRef(new Map<string, Dates>());
  /** The card as it was when the person began, which their change replaces. */
  const begun = new Map<string, AppCard>();
  const pauses = new Map<string, ReturnType<typeof setTimeout>>();
  const saving = new Map<string, Promise<void>>();

  const types = computed(() => board.value?.types ?? []);
  const datesNow = (card: AppCard): Dates =>
    drafts.value.get(card.id) ?? datesOf(card, types.value);

  /** News that come while the board is read are newer than what it answers. */
  let early: Parameters<Parameters<OfficeApp["onCards"]>[0]>[0] | null = null;
  const stop = app.onCards((news) =>
    early ? early.push(...news) : take(news),
  );

  function take(news: NonNullable<typeof early>) {
    for (const c of news) {
      if (!("deleted" in c)) {
        const held = cards.value.get(c.id);
        if (!held || held.version <= c.version) cards.value.set(c.id, c);
        continue;
      }
      cards.value.delete(c.id);
      if (drafts.value.has(c.id)) say(w.gone);
      forget(c.id);
    }
    triggerRef(cards);
  }

  async function load() {
    failed.value = "";
    early = [];
    try {
      const read = await app.board();
      cards.value = new Map(read.cards.map((c) => [c.id, c]));
      board.value = read;
    } catch (e) {
      failed.value = (e as Error).message || w.failed;
    }
    const news = early;
    early = null;
    if (news.length) take(news);
  }

  function forget(id: string) {
    clearTimeout(pauses.get(id));
    pauses.delete(id);
    begun.delete(id);
    if (drafts.value.delete(id)) triggerRef(drafts);
  }

  /** Shows the card at these dates, without saving them. */
  function draft(id: string, to: Dates) {
    const card = cards.value.get(id);
    if (!card || !board.value?.canChange) return;
    // What is being saved is the card's next value, not known yet.
    if (!begun.has(id) && !saving.has(id)) begun.set(id, card);
    drafts.value.set(id, to);
    triggerRef(drafts);
  }

  /** Saves them once the person pauses. */
  function draftThenSave(id: string, to: Dates) {
    draft(id, to);
    clearTimeout(pauses.get(id));
    pauses.set(
      id,
      setTimeout(() => void save(id), PAUSE_MS),
    );
  }

  async function save(id: string): Promise<void> {
    clearTimeout(pauses.get(id));
    pauses.delete(id);
    const before = saving.get(id);
    const mine = (async () => {
      await before;
      const to = drafts.value.get(id);
      const from = begun.get(id) ?? cards.value.get(id);
      if (!to || !from) return forget(id);
      begun.delete(id);
      const change = changeOf(from, types.value, to);
      if (change) await send([change], from, () => undo(change, from));
      // Dates given meanwhile are the next to be saved.
      if (drafts.value.get(id) === to) forget(id);
    })();
    saving.set(id, mine);
    await mine;
    if (saving.get(id) === mine) saving.delete(id);
  }

  const undo = (change: AppCardChange, from: AppCard) =>
    void send(undoOf(change), from, undefined);

  async function send(
    changes: AppCardChange[],
    from: AppCard,
    back: (() => void) | undefined,
  ) {
    try {
      const answers = await app.changeCards(changes);
      for (const { card } of answers) if (card) cards.value.set(card.id, card);
      triggerRef(cards);
      const refused = answers.find((a) => a.code);
      if (refused?.code === "changed_since" && refused.card)
        say(
          w.meanwhile(
            refused.card.title,
            inWords(datesOf(refused.card, types.value)),
          ),
        );
      else if (refused) say(refused.message ?? w.failed);
      else if (!back) say(w.undone(from.title));
      else {
        const now = answers.at(-1)?.card ?? from;
        const dates = inWords(datesOf(now, types.value));
        const became = changes.some((c) => c.set?.type);
        say((became ? w.nowTask : w.moved)(now.title, dates), back);
      }
    } catch (e) {
      say((e as Error).message || w.failed);
    }
  }

  /** Makes one change of a card, and says it, with the way back. */
  async function make(
    change: AppCardChange,
    says: () => string,
    back?: (now: AppCard) => void,
  ) {
    try {
      const [done] = await app.changeCards([change]);
      if (done?.card) cards.value.set(done.card.id, done.card);
      triggerRef(cards);
      say(
        done?.code ? (done.message ?? w.failed) : says(),
        done?.card && !done.code && back ? () => back(done.card!) : undefined,
      );
    } catch (e) {
      say((e as Error).message || w.failed);
    }
  }

  /** Has a milestone wait on a card, or no more. No date changes. */
  async function link(stone: AppCard, id: string, on: boolean, was = !on) {
    const title = () =>
      cards.value.get(id)?.title ??
      titleIn(cards.value.get(stone.id) ?? stone, id);
    if (was === on) return say(w.waitsAlready(stone.title, title()));
    const to = (on: boolean): AppCardChange => ({
      id: stone.id,
      waitsOn: on ? { add: [id] } : { remove: [id] },
    });
    // Office is the first to know the title of a card just made.
    const before = title();
    await make(
      to(on),
      () => (on ? w.waits : w.waitsNoMore)(stone.title, before || title()),
      () => void make(to(!on), () => w.undone(stone.title)),
    );
  }

  /** Done, or to do again; Undo puts it back in the column it was in. */
  const finish = (card: AppCard, done: boolean) => {
    const status = done ? "DONE" : "TODO";
    return make(
      { id: card.id, was: { status: card.status }, set: { status } },
      () => (done ? w.isDone : w.toDoAgain)(card.title),
      (now) =>
        void make(
          {
            id: card.id,
            was: { columnId: now.columnId },
            set: { columnId: card.columnId },
          },
          () => w.undone(card.title),
        ),
    );
  };

  /** Puts a tag on cards, or takes it off, 50 a call. Answers why for each
   * that was not changed. */
  async function retag(
    ids: string[],
    { add, remove }: { add?: string; remove?: string },
  ): Promise<{ title: string; why: string }[]> {
    const refused: { title: string; why: string }[] = [];
    const changeFor = (card: AppCard): AppCardChange[] => {
      const tags = card.tags.filter((t) => t !== remove && t !== add);
      if (add) tags.push(add);
      const same =
        tags.length === card.tags.length &&
        tags.every((t) => card.tags.includes(t));
      return same
        ? []
        : [{ id: card.id, was: { tags: card.tags }, set: { tags } }];
    };
    const tell = (id: string, why: string) =>
      refused.push({ title: cards.value.get(id)?.title ?? "", why });
    let left = ids.flatMap((id) => {
      const card = cards.value.get(id);
      return card ? [card] : [];
    });
    // Somebody else's tag, put on meanwhile, is kept: once more, on top of it.
    for (let again = true; left.length; again = false) {
      const moved: AppCard[] = [];
      const changes = left.flatMap(changeFor).filter(({ id, set }) => {
        const fits = set!.tags!.length <= MAX_TAGS || !add;
        if (!fits) tell(id, w.tagsFull(MAX_TAGS));
        return fits;
      });
      for (let i = 0; i < changes.length; i += A_CALL) {
        const some = changes.slice(i, i + A_CALL);
        try {
          for (const { id, card, code, message } of await app.changeCards(
            some,
          )) {
            if (card) cards.value.set(id, card);
            if (code === "changed_since" && card && again) moved.push(card);
            else if (code) tell(id, message ?? w.failed);
          }
        } catch (e) {
          for (const { id } of some) tell(id, (e as Error).message || w.failed);
        }
      }
      triggerRef(cards);
      left = moved;
    }
    return refused;
  }

  const inWords = ({ start, due }: Dates): string => {
    if (due === null) return w.noDueDate;
    const end = short(due, locale);
    return start === null || start > due
      ? end
      : `${short(start, locale)} ${w.to} ${end}`;
  };

  return {
    board,
    cards,
    drafts,
    failed,
    types,
    load,
    stop,
    draft,
    draftThenSave,
    save,
    forget,
    retag,
    link,
    finish,
    datesNow,
    inWords,
  };
}

const titleIn = (stone: AppCard, id: string) =>
  stone.waitsOn.flatMap((l) => (l.hidden || l.id !== id ? [] : [l.title]))[0] ??
  "";

export type Cards = ReturnType<typeof useCards>;
