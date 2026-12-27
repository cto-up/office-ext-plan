<script setup lang="ts">
import {
  computed,
  nextTick,
  onBeforeUnmount,
  onMounted,
  ref,
  watch,
} from "vue";
import type { AppCard } from "office-ext-sdk";
import type { Cards } from "./cards";
import FaceOf from "./FaceOf.vue";
import { firstOfWeek, short, weekOf } from "./days";
import type { Words } from "./i18n";
import {
  between,
  lookOf,
  mayStart,
  MILESTONE,
  movedBy,
  rangeOf,
  RISK,
  type Dates,
  type Edge,
  type Entry,
  type Group,
} from "./plan";

const props = defineProps<{
  groups: Group[];
  entries: Entry[];
  plan: Cards;
  days: number;
  now: number;
  selected: string | null;
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{
  select: [id: string, byKeyboard: boolean];
  say: [sentence: string];
}>();

/** The names of the groups, and room for a title after the last day. */
const NAMES = 124;
const AFTER = 240;
/** Room for a date at the top. */
const DATE = 72;
/** A drag begins here: under it, a hand that shakes still selects. */
const SLOP = 4;

const box = ref<HTMLElement>();
const wide = ref(1000);
const dayPx = computed(() => Math.max(4, (wide.value - NAMES) / props.days));
/** Kept while a card is moved: the days must not slide under the hand. */
const range = ref(rangeOf(props.entries, props.now, props.days));
const drag = ref<{
  id: string;
  edge: Edge;
  x: number;
  from: Dates;
  moved: boolean;
  loose: boolean;
  day: number | null;
} | null>(null);

const x = (day: number) =>
  between(day, range.value.from, range.value.to) * dayPx.value -
  range.value.from * dayPx.value;
const width = computed(() => x(range.value.to) + AFTER);

const next = computed(() => rangeOf(props.entries, props.now, props.days));
watch([next, drag], ([to]) => {
  const { from } = range.value;
  if (drag.value || (to.from === from && to.to === range.value.to)) return;
  range.value = to;
  if (to.from !== from)
    void nextTick(
      () => (box.value!.scrollLeft += (from - to.from) * dayPx.value),
    );
});
watch(dayPx, (px, was) => {
  const at = box.value!.scrollLeft / was;
  void nextTick(() => (box.value!.scrollLeft = at * px));
});

const canChange = computed(() => !!props.plan.board.value?.canChange);
const types = computed(() => props.plan.types.value);

const ticks = computed(() => {
  const step = [7, 14, 28].find((n) => n * dayPx.value >= DATE) ?? 56;
  const days = [];
  for (
    let d = weekOf(range.value.from, firstOfWeek(props.locale)) + 7;
    d < range.value.to;
    d += step
  )
    days.push({ d, name: short(d, props.locale, props.now) });
  return days;
});

interface Row {
  key: string;
  card: AppCard;
  e: Entry;
  kind: "bar" | "milestone" | "risk" | "mark";
  hit: Record<string, string>;
  inside: boolean;
  after: Record<string, string>;
  tail: Record<string, string> | null;
  stretch: boolean;
}

function rowOf(group: string, e: Entry): Row {
  const px = dayPx.value;
  const bar = e.start !== null;
  const left = bar ? x(e.start!) : x(e.due) + px / 2 - 20;
  const end = bar ? x(e.due + 1) : left + 40;
  const long = Math.max(end - left, bar ? 6 : 0);
  const lateEnd = bar && e.late ? x(props.now + 1) : end;
  return {
    key: `${group}|${e.card.id}`,
    card: e.card,
    e,
    kind: bar
      ? "bar"
      : e.card.type === MILESTONE
        ? "milestone"
        : e.card.type === RISK
          ? "risk"
          : "mark",
    hit: { left: `${left}px`, width: `${long}px` },
    inside: bar && long > e.card.title.length * 7.4 + 24,
    after: { left: `${Math.max(lateEnd, left + long) + (bar ? 8 : -2)}px` },
    tail:
      lateEnd > end
        ? { left: `${left + long}px`, width: `${lateEnd - end}px` }
        : null,
    stretch: canChange.value && (bar || mayStart(e.card, types.value)),
  };
}
const lines = computed(() =>
  props.groups.map((g) => ({
    ...g,
    rows: g.entries.map((e) => rowOf(g.key, e)),
  })),
);

function labelOf({ card, e }: Row): string {
  const board = props.plan.board.value!;
  const dates = props.plan.datesNow(card);
  return [
    types.value.find((t) => t.key === card.type)?.label,
    card.title,
    card.ownerName ?? props.w.none.person,
    props.plan.inWords(dates),
    board.columns.find((c) => c.id === card.columnId)?.name,
    e.late ? props.w.daysLate(e.late) : "",
    e.backwards
      ? props.w.startsAfter(
          short(dates.start!, props.locale),
          short(dates.due!, props.locale),
        )
      : "",
  ]
    .filter(Boolean)
    .join(", ");
}

// ---- By hand --------------------------------------------------------------

/** Where the pointer is on the calendar, which may scroll meanwhile. */
const along = (e: PointerEvent) =>
  e.clientX - box.value!.getBoundingClientRect().left + box.value!.scrollLeft;

let skipClick = false;
function down(e: PointerEvent) {
  skipClick = false;
  const target = e.target as HTMLElement;
  const id = target.closest<HTMLElement>("[data-id]")?.dataset.id;
  if (id && e.button === 0)
    begin(e, id, (target.dataset.edge as Edge) ?? "all");
}

function begin(e: PointerEvent, id: string, edge: Edge) {
  const card = props.plan.cards.value.get(id);
  if (!card || !canChange.value) return;
  const from = props.plan.datesNow(card);
  drag.value = {
    id,
    edge,
    x: along(e),
    from,
    moved: false,
    loose: from.due === null,
    day: null,
  };
  window.addEventListener("pointermove", move);
  window.addEventListener("pointerup", up);
  window.addEventListener("pointercancel", cancel);
  window.addEventListener("keydown", escape, true);
}

function move(e: PointerEvent) {
  const d = drag.value;
  if (!d) return;
  const by = along(e) - d.x;
  if (!d.moved && Math.abs(by) < SLOP && !d.loose) return;
  if (d.loose) return over(e, d);
  d.moved = true;
  props.plan.draft(d.id, movedBy(d.from, d.edge, Math.round(by / dayPx.value)));
}

/** A card without a date is over a day, or not yet on the calendar. */
function over(e: PointerEvent, d: NonNullable<typeof drag.value>) {
  d.moved ||= Math.abs(along(e) - d.x) > SLOP || e.movementY !== 0;
  const r = box.value!.getBoundingClientRect();
  const inside =
    e.clientX > r.left + NAMES &&
    e.clientX < r.right &&
    e.clientY > r.top &&
    e.clientY < r.bottom;
  d.day = inside
    ? Math.floor((along(e) - NAMES) / dayPx.value) + range.value.from
    : null;
}

function up() {
  const d = drag.value;
  stop();
  if (!d?.moved) return;
  skipClick = true;
  if (!d.loose) return void props.plan.save(d.id);
  if (d.day === null) return;
  props.plan.draft(d.id, { start: d.from.start, due: d.day });
  void props.plan.save(d.id);
}

function cancel() {
  const d = drag.value;
  stop();
  if (d?.moved) props.plan.forget(d.id);
}

function escape(e: KeyboardEvent) {
  if (e.key !== "Escape") return;
  e.stopPropagation();
  skipClick = true;
  cancel();
}

function stop() {
  drag.value = null;
  window.removeEventListener("pointermove", move);
  window.removeEventListener("pointerup", up);
  window.removeEventListener("pointercancel", cancel);
  window.removeEventListener("keydown", escape, true);
}

function click(e: MouseEvent) {
  const id = (e.target as HTMLElement).closest<HTMLElement>("[data-id]")
    ?.dataset.id;
  if (id && !skipClick) emit("select", id, e.detail === 0);
  skipClick = false;
}

// ---- By keyboard ----------------------------------------------------------

/** The one card that Tab reaches; Up and Down go to the others. */
const held = ref("");
const keys = computed(() =>
  lines.value.flatMap((g) => g.rows.map((r) => r.key)),
);
const stop1 = computed(() =>
  keys.value.includes(held.value) ? held.value : keys.value[0],
);
const buttonOf = (key: string) =>
  box.value?.querySelector<HTMLElement>(`[data-key="${CSS.escape(key)}"]`);

function focused(e: FocusEvent) {
  const key = (e.target as HTMLElement).dataset?.key;
  if (key) held.value = key;
}

function key(e: KeyboardEvent) {
  const { key: at, id } = (e.target as HTMLElement).dataset;
  if (!at || !id) return;
  const goes = { ArrowUp: -1, ArrowDown: 1, Home: -Infinity, End: Infinity }[
    e.key
  ];
  if (goes !== undefined) {
    e.preventDefault();
    const to = between(keys.value.indexOf(at) + goes, 0, keys.value.length - 1);
    return buttonOf(keys.value[to]!)?.focus();
  }
  const n = { ArrowLeft: -1, ArrowRight: 1 }[e.key];
  const card = props.plan.cards.value.get(id);
  if (!n || !card || !canChange.value || e.altKey || e.ctrlKey || e.metaKey)
    return;
  e.preventDefault();
  const to = movedBy(props.plan.datesNow(card), e.shiftKey ? "due" : "all", n);
  props.plan.draftThenSave(id, to);
  emit("say", props.plan.inWords(to));
}

// A card that takes another line, once it is saved, keeps the keyboard.
watch(
  keys,
  () => {
    const at = document.activeElement as HTMLElement | null;
    const key = box.value?.contains(at) ? at?.dataset.key : undefined;
    if (key)
      void nextTick(() => {
        const button = buttonOf(key);
        if (button && button !== document.activeElement) button.focus();
      });
  },
  { flush: "pre" },
);

// ---- What shows -----------------------------------------------------------

function toDay(day: number) {
  box.value!.scrollLeft = x(day) - (dayPx.value * props.days) / 7;
}
function reveal(id: string) {
  const row = lines.value.flatMap((g) => g.rows).find((r) => r.card.id === id);
  if (!row) return;
  toDay(row.e.start ?? row.e.due);
  void nextTick(() => {
    const button = buttonOf(row.key);
    button?.scrollIntoView({ block: "nearest", inline: "nearest" });
    button?.focus({ preventScroll: true });
  });
}

let watching: ResizeObserver | undefined;
onMounted(() => {
  const read = () => (wide.value = box.value!.clientWidth);
  read();
  void nextTick(() => toDay(props.now));
  watching = new ResizeObserver(read);
  watching.observe(box.value!);
});
onBeforeUnmount(() => {
  watching?.disconnect();
  stop();
});

defineExpose({
  begin,
  toDay,
  reveal,
  focusCard: (id: string) =>
    box.value
      ?.querySelector<HTMLElement>(`[data-id="${CSS.escape(id)}"]`)
      ?.focus(),
  /** Whether the click that follows ends a drag. */
  dragged: () => skipClick,
});
</script>

<template>
  <section
    ref="box"
    class="timeline"
    :class="{ moving: drag?.moved, fixed: !canChange }"
    :aria-label="w.timeline"
    :style="{ '--names': `${NAMES}px` }"
    @pointerdown="down"
    @click="click"
    @keydown="key"
    @focusin="focused"
  >
    <div class="sheet" :style="{ width: `${NAMES + width}px` }">
      <div class="days" aria-hidden="true">
        <span class="corner" />
        <span
          v-for="t in ticks"
          :key="t.d"
          class="tick"
          :style="{ left: `${NAMES + x(t.d)}px` }"
          >{{ t.name }}</span
        >
        <span
          class="now"
          :style="{ left: `${NAMES + x(now) + dayPx / 2}px` }"
          >{{ w.today }}</span
        >
        <span
          v-if="drag?.loose && drag.day !== null"
          class="now drop"
          :style="{ left: `${NAMES + x(drag.day) + dayPx / 2}px` }"
          >{{ short(drag.day, locale, now) }}</span
        >
      </div>
      <div class="lines" aria-hidden="true">
        <i
          v-for="t in ticks"
          :key="t.d"
          :style="{ left: `${NAMES + x(t.d)}px` }"
        />
        <i
          class="today"
          :style="{ left: `${NAMES + x(now) + dayPx / 2 - 1}px` }"
        />
        <i
          v-if="drag?.loose && drag.day !== null"
          class="drop"
          :style="{ left: `${NAMES + x(drag.day)}px`, width: `${dayPx}px` }"
        />
      </div>
      <section v-for="g in lines" :key="g.key" class="group">
        <div class="name">
          <h2 dir="auto">{{ g.name }}</h2>
        </div>
        <ul>
          <li v-for="r in g.rows" :key="r.key">
            <span v-if="r.tail" class="tail" :style="r.tail" />
            <button
              type="button"
              class="hit"
              :class="[lookOf(r.card), { chosen: selected === r.card.id }]"
              :style="r.hit"
              :data-id="r.card.id"
              :data-key="r.key"
              :tabindex="r.key === stop1 ? 0 : -1"
              :aria-label="labelOf(r)"
              :aria-pressed="selected === r.card.id"
              aria-describedby="hint"
            >
              <span v-if="r.kind === 'bar'" class="bar"
                ><span v-if="r.inside" class="in" dir="auto">{{
                  r.card.title
                }}</span></span
              >
              <svg v-else-if="r.kind === 'milestone'" viewBox="0 0 16 16">
                <path class="stone" d="M8 1l7 7-7 7-7-7z" />
              </svg>
              <svg v-else-if="r.kind === 'risk'" viewBox="0 0 24 24">
                <path class="danger" d="M12 4l9 16H3zM12 10v4M12 17v.1" />
              </svg>
              <span v-else class="dot" />
              <span v-if="r.stretch" class="end left" data-edge="start" />
              <span
                v-if="r.stretch && r.kind === 'bar'"
                class="end right"
                data-edge="due"
              />
            </button>
            <span class="after" :style="r.after" aria-hidden="true">
              <FaceOf :id="r.card.ownerId" :name="r.card.ownerName" />
              <span v-if="!r.inside" dir="auto">{{ r.card.title }}</span>
              <strong v-if="r.e.late" class="late">{{
                w.daysLate(r.e.late)
              }}</strong>
              <strong v-if="r.e.backwards" class="late">{{
                w.backwards
              }}</strong>
            </span>
          </li>
        </ul>
      </section>
    </div>
  </section>
</template>
