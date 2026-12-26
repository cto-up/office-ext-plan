<script setup lang="ts">
import type { OfficeApp } from "office-app-sdk";
import type { OfficeToast } from "office-app-sdk/parts";
import { computed, onBeforeUnmount, ref, useTemplateRef } from "vue";
import { useCards } from "./cards";
import { away, isoOf, long, today } from "./days";
import { wordsFor } from "./i18n";
import { MONTHS, pathOf, placeOf, WEEKS, type Place } from "./place";
import {
  choiceFields,
  entryOf,
  datesOf,
  groupsOf,
  isBy,
  isDone,
  nextMilestone,
  type Entry,
} from "./plan";
import SelectedCard from "./SelectedCard.vue";
import TimeLine from "./TimeLine.vue";

const props = defineProps<{ app: OfficeApp }>();
const { locale } = props.app.context;
const w = wordsFor(locale);

const toast = useTemplateRef<OfficeToast>("toast");
const said = ref("");
const plan = useCards(props.app, w, (sentence, undo) =>
  toast.value?.show(sentence, undo)
);
const { board, cards, drafts, failed } = plan;
void plan.load();

const now = ref(today());
const midnight = setInterval(() => (now.value = today()), 60_000);

const place = ref<Place>(placeOf(props.app.context.page?.path ?? ""));
const stopPlace = props.app.onNavigate((path) => (place.value = placeOf(path)));
function go(to: Partial<Place>) {
  place.value = { ...place.value, ...to };
  props.app.navigate(pathOf(place.value));
}
onBeforeUnmount(() => {
  clearInterval(midnight);
  stopPlace();
  plan.stop();
});

const canChange = computed(() => !!board.value?.canChange);
const all = computed(() => [...cards.value.values()]);
const entries = computed(() =>
  all.value.flatMap((card): Entry[] => {
    const e = entryOf(
      card,
      plan.datesNow(card),
      now.value,
      drafts.value.has(card.id) ? datesOf(card, plan.types.value) : undefined
    );
    return e ? [e] : [];
  })
);
/** What is done needs no date any more. */
const loose = computed(() =>
  all.value.filter((c) => plan.datesNow(c).due === null && !isDone(c))
);
/** A field that the board no longer has is not a way to group. */
const by = computed(() =>
  board.value && isBy(place.value.by, board.value) ? place.value.by : "person"
);
const groups = computed(() =>
  board.value ? groupsOf(entries.value, by.value, board.value, w.none, locale) : []
);
const ways = computed(() => [
  { key: "person", name: w.person },
  { key: "tag", name: w.tag },
  { key: "type", name: w.type },
  ...(board.value ? choiceFields(board.value) : []).map((f) => ({
    key: `field.${f.key}`,
    name: f.label,
  })),
]);
const late = computed(() =>
  entries.value.filter((e) => e.late).sort((a, b) => a.due - b.due)
);
const next = computed(() => nextMilestone(entries.value, now.value));
const done = computed(() => entries.value.filter((e) => isDone(e.card)).length);

const chosen = ref<string | null>(null);
const refused = ref(false);
const card = computed(() =>
  chosen.value ? cards.value.get(chosen.value) : undefined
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
    `.loose [data-id="${CSS.escape(id)}"]`
  );
  if (chip) chip.focus();
  else line.value?.focusCard(id);
}
function pressChip(e: MouseEvent, id: string) {
  if (!line.value?.dragged()) select(id, e.detail === 0);
}

async function act(run: () => Promise<unknown>) {
  try {
    await run();
  } catch (e) {
    if ((e as { code?: string }).code !== "cancelled")
      toast.value?.show((e as Error).message);
  }
}
/** Office's own panel takes the place of the page's. */
function open(id: string) {
  chosen.value = null;
  void act(() => props.app.openCard(id));
}
const add = () =>
  act(() =>
    props.app.action("cards.create", {
      cards: [{ title: w.newCard, dueOn: isoOf(now.value + 7) }],
    })
  );
</script>

<template>
  <main :aria-busy="!board && !failed">
    <h1 class="sr">Plan</h1>
    <p v-if="failed" role="alert" class="note">
      {{ failed }} <office-button @click="plan.load()">{{ w.retry }}</office-button>
    </p>
    <p v-else-if="!board" class="note muted" role="status">{{ w.loading }}</p>
    <template v-else>
      <header class="top">
        <div class="sums">
          <p>
            {{ w.cards(entries.length + loose.length) }} · {{ w.done(done) }}
            <template v-if="late.length">
              ·
              <button
                type="button"
                class="late link"
                @click="line?.reveal(late[0]!.card.id)"
              >
                {{ w.late(late.length) }}
              </button>
            </template>
          </p>
          <p class="next">
            <svg viewBox="0 0 16 16" aria-hidden="true">
              <path class="stone" d="M8 1l7 7-7 7-7-7z" />
            </svg>
            <span v-if="next"
              >{{ w.next }} <strong dir="auto">{{ next.card.title }}</strong> {{ w.on }}
              {{ long(next.due, locale) }}, {{ away(next.due, locale, now) }}</span
            >
            <span v-else class="muted">{{ w.noMilestone }}</span>
          </p>
        </div>
        <div class="ways">
          <label>
            {{ w.by }}
            <span class="pick">
              <select
                :value="by"
                @change="go({ by: ($event.target as HTMLSelectElement).value })"
              >
                <option v-for="o in ways" :key="o.key" :value="o.key">{{ o.name }}</option>
              </select>
              <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 9l6 6 6-6" /></svg>
            </span>
          </label>
          <div role="group" :aria-label="w.show" class="seg">
            <button
              v-for="[days, name] in [[WEEKS, w.weeks], [MONTHS, w.months]] as const"
              :key="days"
              type="button"
              :aria-pressed="place.days === days"
              @click="go({ days })"
            >
              {{ name }}
            </button>
          </div>
          <office-button @click="line?.toDay(now)">{{ w.toToday }}</office-button>
          <office-button v-if="canChange" look="primary" @click="add">{{
            w.add
          }}</office-button>
        </div>
      </header>
      <p v-if="board.truncated" class="note">{{ w.truncated }}</p>
      <p v-if="!canChange" class="note muted">{{ w.readOnly }}</p>
      <p v-if="!all.length" class="note">{{ w.noCard }}</p>
      <p v-else-if="!entries.length" class="note">{{ w.empty }}</p>
      <TimeLine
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
      <ul class="key muted" :aria-label="w.key">
        <li v-for="(name, look) in w.looks" :key="look">
          <i :class="look" aria-hidden="true" />{{ name }}
        </li>
      </ul>
      <section v-if="loose.length" class="loose" :class="{ aside: card }">
        <h2>{{ w.noDate(loose.length) }}</h2>
        <p v-if="canChange && entries.length" class="muted small">{{ w.noDateHint }}</p>
        <ul>
          <li v-for="c in loose" :key="c.id">
            <button
              type="button"
              :data-id="c.id"
              :aria-pressed="chosen === c.id"
              aria-describedby="hint-loose"
              dir="auto"
              @pointerdown="$event.button === 0 && line?.begin($event, c.id, 'all')"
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
    <office-toast ref="toast" />
  </main>
</template>
