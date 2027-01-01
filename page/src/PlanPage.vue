<script setup lang="ts">
/** The cards of one plan, or of the whole board, on the timeline. */
import type { AppCard, OfficeApp } from "office-ext-sdk";
import { computed, nextTick, onMounted, ref, useTemplateRef } from "vue";
import type { Cards } from "./cards";
import { away, isoOf, long } from "./days";
import type { Words } from "./i18n";
import { MONTHS, WEEKS, type Place } from "./place";
import {
  choiceFields,
  entryOf,
  datesOf,
  groupsOf,
  isBy,
  isDone,
  MILESTONE,
  nextMilestone,
  type Entry,
} from "./plan";
import type { Plan } from "./plans";
import MileStones from "./MileStones.vue";
import PhoneList from "./PhoneList.vue";
import SelectedCard from "./SelectedCard.vue";
import TimeLine from "./TimeLine.vue";

const props = defineProps<{
  app: OfficeApp;
  plan: Cards;
  /** The plan these cards are of; none for every card. */
  of?: Plan;
  cards: AppCard[];
  place: Place;
  now: number;
  /** A phone: a list in place of the timeline. */
  narrow: boolean;
  /** A card to show first. */
  first: string | null;
  /** Whether that card is open too, as when its button led here. */
  chosen?: boolean;
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{
  go: [to: Partial<Place>];
  act: [run: () => Promise<unknown>];
}>();

const stones = computed(() => props.place.view === "milestones");
const board = computed(() => props.plan.board.value!);
const canChange = computed(() => board.value.canChange);
const said = ref("");
const entries = computed(() =>
  props.cards.flatMap((card): Entry[] => {
    const e = entryOf(
      card,
      props.plan.datesNow(card),
      props.now,
      props.plan.drafts.value.has(card.id)
        ? datesOf(card, props.plan.types.value)
        : undefined,
    );
    return e ? [e] : [];
  }),
);
/** What is done needs no date any more. */
const loose = computed(() =>
  props.cards.filter((c) => props.plan.datesNow(c).due === null && !isDone(c)),
);
/** A field that the board no longer has is not a way to group. */
const by = computed(() =>
  isBy(props.place.by, board.value) ? props.place.by : "person",
);
const groups = computed(() =>
  groupsOf(entries.value, by.value, board.value, props.w.none, props.locale),
);
const ways = computed(() => [
  { key: "person", name: props.w.person },
  { key: "tag", name: props.w.tag },
  { key: "type", name: props.w.type },
  ...choiceFields(board.value).map((f) => ({
    key: `field.${f.key}`,
    name: f.label,
  })),
]);
const late = computed(() =>
  entries.value.filter((e) => e.late).sort((a, b) => a.due - b.due),
);
const next = computed(() => nextMilestone(entries.value, props.now));
const done = computed(() => props.cards.filter(isDone).length);

const chosen = ref(props.chosen ? props.first : null);
const refused = ref(false);
const card = computed(() =>
  chosen.value ? props.cards.find((c) => c.id === chosen.value) : undefined,
);
const line = useTemplateRef("line");
const panel = useTemplateRef("panel");

function select(id: string, byKeyboard: boolean) {
  chosen.value = id;
  refused.value = false;
  if (byKeyboard) requestAnimationFrame(() => panel.value?.focus());
}
function close() {
  const id = chosen.value;
  chosen.value = null;
  if (!id) return;
  const chip = document.querySelector<HTMLElement>(
    `.loose [data-id="${CSS.escape(id)}"]`,
  );
  if (chip) chip.focus();
  else line.value?.focusCard(id);
}
function pressChip(e: MouseEvent, id: string) {
  if (!line.value?.dragged()) select(id, e.detail === 0);
}

/** Office's own panel takes the place of the page's. */
function open(id: string) {
  chosen.value = null;
  emit("act", () => props.app.openCard(id));
}
const add = () =>
  emit("act", () =>
    props.app.action("cards.create", {
      cards: [
        {
          title: props.w.newCard,
          dueOn: isoOf(props.now + 7),
          ...(props.of && { tags: [props.of.tag] }),
        },
      ],
    }),
  );
/** Makes a milestone, or a card that one then waits on. */
const addStone = (before?: AppCard) =>
  emit("act", async () => {
    const made = await props.app.action<{ itemId: string }[]>("cards.create", {
      cards: [
        {
          title: before ? props.w.newCard : props.w.newStone,
          dueOn: before?.dueOn ?? isoOf(props.now + 28),
          ...(!before && { type: MILESTONE }),
          ...(props.of && { tags: [props.of.tag] }),
        },
      ],
    });
    if (before && made?.[0])
      await props.plan.link(before, made[0].itemId, true);
  });
function toLate() {
  const { id } = late.value[0]!.card;
  if (line.value) return line.value.reveal(id);
  document
    .querySelector<HTMLElement>(`.when [data-id="${CSS.escape(id)}"]`)
    ?.focus();
}
onMounted(() => {
  if (!props.first) return;
  void nextTick(() => line.value?.reveal(props.first!));
  if (props.chosen && !props.narrow) select(props.first, true);
});
</script>

<template>
  <header class="top">
    <div class="sums">
      <slot name="title" />
      <p>
        {{ w.cards(cards.length) }} · {{ w.done(done) }}
        <template v-if="late.length && !stones">
          ·
          <button type="button" class="late link" @click="toLate">
            {{ w.late(late.length) }}
          </button>
        </template>
      </p>
      <p v-if="!stones" class="next">
        <svg viewBox="0 0 16 16" aria-hidden="true">
          <path class="stone" d="M8 1l7 7-7 7-7-7z" />
        </svg>
        <span v-if="next"
          >{{ w.next }} <strong dir="auto">{{ next.card.title }}</strong>
          {{ w.on }} {{ long(next.due, locale) }},
          {{ away(next.due, locale, now) }}</span
        >
        <span v-else class="muted">{{ w.noMilestone }}</span>
      </p>
    </div>
    <div class="ways">
      <div role="group" :aria-label="w.view" class="seg">
        <button
          v-for="[view, name] in [
            ['timeline', w.timeline],
            ['milestones', w.milestones],
          ] as const"
          :key="view"
          type="button"
          :aria-pressed="place.view === view"
          @click="emit('go', { view })"
        >
          {{ name }}
        </button>
      </div>
      <template v-if="!narrow && !stones">
        <label>
          {{ w.by }}
          <span class="pick">
            <select
              :value="by"
              @change="
                emit('go', { by: ($event.target as HTMLSelectElement).value })
              "
            >
              <option v-for="o in ways" :key="o.key" :value="o.key">
                {{ o.name }}
              </option>
            </select>
            <svg viewBox="0 0 24 24" aria-hidden="true">
              <path d="M6 9l6 6 6-6" />
            </svg>
          </span>
        </label>
        <div role="group" :aria-label="w.show" class="seg">
          <button
            v-for="[days, name] in [
              [WEEKS, w.weeks],
              [MONTHS, w.months],
            ] as const"
            :key="days"
            type="button"
            :aria-pressed="place.days === days"
            @click="emit('go', { days })"
          >
            {{ name }}
          </button>
        </div>
        <office-button @click="line?.toDay(now)">{{ w.toToday }}</office-button>
      </template>
      <office-button
        v-if="canChange && stones && cards.some((c) => c.type === MILESTONE)"
        @click="addStone()"
        >{{ w.addStone }}</office-button
      >
      <office-button v-if="canChange" look="primary" @click="add">{{
        w.add
      }}</office-button>
    </div>
  </header>
  <p v-if="board.truncated" class="note">{{ w.truncated }}</p>
  <p v-if="!canChange" class="note muted">{{ w.readOnly }}</p>
  <p v-if="!cards.length" class="note">{{ of ? w.planEmpty : w.noCard }}</p>
  <slot />
  <MileStones
    v-if="stones"
    :cards="cards"
    :plan="plan"
    :now="now"
    :narrow="narrow"
    :w="w"
    :locale="locale"
    @open="open"
    @add="addStone"
  />
  <PhoneList
    v-else-if="narrow"
    :entries="entries"
    :loose="loose"
    :plan="plan"
    :now="now"
    :first="first"
    :w="w"
    :locale="locale"
    @open="open"
  />
  <template v-else>
    <p v-if="cards.length && !entries.length" class="note">{{ w.empty }}</p>
    <TimeLine
      v-if="cards.length"
      ref="line"
      :groups="groups"
      :entries="entries"
      :plan="plan"
      :days="place.days"
      :now="now"
      :selected="chosen"
      :w="w"
      :locale="locale"
      @select="select"
      @say="said = $event"
    />
    <ul v-if="cards.length" class="key muted" :aria-label="w.key">
      <li v-for="(name, look) in w.looks" :key="look">
        <i :class="look" aria-hidden="true" />{{ name }}
      </li>
    </ul>
    <section v-if="loose.length" class="loose" :class="{ aside: card }">
      <h2>{{ w.noDate(loose.length) }}</h2>
      <p v-if="canChange && entries.length" class="muted small">
        {{ w.noDateHint }}
      </p>
      <ul>
        <li v-for="c in loose" :key="c.id">
          <button
            type="button"
            :data-id="c.id"
            :aria-pressed="chosen === c.id"
            aria-describedby="hint-loose"
            dir="auto"
            @pointerdown="
              $event.button === 0 && line?.begin($event, c.id, 'all')
            "
            @click="pressChip($event, c.id)"
          >
            {{ c.title }}
          </button>
        </li>
      </ul>
    </section>
    <SelectedCard
      v-if="card"
      :key="card.id"
      ref="panel"
      v-model:refused="refused"
      :card="card"
      :plan="plan"
      :w="w"
      :locale="locale"
      @close="close"
      @open="open(card.id)"
    />
  </template>
  <p id="hint" hidden>{{ canChange ? w.hint : w.hintRead }}</p>
  <p id="hint-loose" hidden>{{ canChange ? w.hintLoose : w.hintRead }}</p>
  <p class="sr" aria-live="polite">{{ said }}</p>
</template>
