<script setup lang="ts">
/** What each milestone waits on, side by side by date; one under the other on
 * a phone. */
import type { AppCard } from "office-app-sdk";
import { computed, onMounted, ref, useTemplateRef } from "vue";
import type { Cards } from "./cards";
import { away, long } from "./days";
import { useDragCard } from "./dragCard";
import type { Words } from "./i18n";
import {
  outside,
  stonesOf,
  waitsOnIt,
  type Row,
  type Stone,
} from "./milestones";
import { isDone } from "./plan";
import StoneCard from "./StoneCard.vue";
import StoneSheet from "./StoneSheet.vue";

const props = defineProps<{
  cards: AppCard[];
  plan: Cards;
  now: number;
  narrow: boolean;
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{
  open: [id: string];
  /** A new milestone, or a new card that one waits on. */
  add: [before?: AppCard];
}>();

const canChange = computed(() => props.plan.board.value!.canChange);
const stones = computed(() =>
  stonesOf(props.cards, props.plan.cards.value, props.now),
);
const loose = computed(() => outside(props.cards, stones.value, props.now));
/** Every milestone but the card itself. */
const others = computed(() =>
  stones.value.filter((s) => s.card.id !== menu.value?.id),
);

/** A finger scrolls: the card's menu does what dragging does. */
const finger = matchMedia("(pointer: coarse)").matches;
const menu = ref<Row | null>(null);
const columns = useTemplateRef<HTMLElement>("columns");
const { held, over, begin, dragged } = useDragCard({
  may: () => canChange.value,
  scroller: () => columns.value,
  drop(id, to) {
    const stone = stones.value.find((s) => s.card.id === to);
    if (stone && id !== to) put(stone, id, true);
  },
});

function put(stone: Stone, id: string, on: boolean) {
  void props.plan.link(stone.card, id, on, waitsOnIt(stone, id));
}
function fromMenu(stone: Stone, on: boolean) {
  const { id } = menu.value!;
  menu.value = null;
  put(stone, id!, on);
}
function open(id: string) {
  menu.value = null;
  if (!dragged()) emit("open", id);
}

/** What is behind is on the left: the page begins at what is to come. */
onMounted(() => {
  const at = stones.value.findIndex((s) => !isDone(s.card));
  const box = columns.value;
  const first = box?.querySelectorAll<HTMLElement>("[data-stone]")[at];
  if (box && first && at > 0)
    box.scrollLeft = first.offsetLeft - box.offsetLeft;
});
</script>

<template>
  <div v-if="!stones.length" class="note no-stone">
    <p>{{ w.whatStone }}</p>
    <office-button v-if="canChange" look="primary" @click="emit('add')">{{
      w.addStone
    }}</office-button>
  </div>
  <div class="stones" :class="{ moving: held }">
    <div v-if="stones.length" ref="columns" class="columns">
      <section
        v-for="s in stones"
        :key="s.card.id"
        class="column"
        :class="{ target: over === s.card.id }"
        :data-stone="s.card.id"
        :aria-labelledby="`s-${s.card.id}`"
      >
        <svg class="rail" viewBox="0 0 16 16" aria-hidden="true">
          <path class="stone" d="M8 1l7 7-7 7-7-7z" />
        </svg>
        <h2 :id="`s-${s.card.id}`">
          <button type="button" dir="auto" @click="open(s.card.id)">
            {{ s.card.title }}
          </button>
        </h2>
        <p class="muted">
          <template v-if="s.due === null">{{ w.noDateYet }}</template>
          <template v-else
            >{{ long(s.due, locale) }}, {{ away(s.due, locale, now) }}</template
          >
        </p>
        <div v-if="s.rows.length" class="progress">
          <i aria-hidden="true"
            ><b :style="{ width: `${(100 * s.done) / s.rows.length}%` }"
          /></i>
          <span>{{ w.doneOf(s.done, s.rows.length) }}</span>
        </div>
        <p v-else class="muted">{{ w.waitsOnNone }}</p>
        <p v-if="isDone(s.card)" class="state">{{ w.looks.done }}</p>
        <p v-else-if="s.ready" class="state">
          {{ w.ready }}
          <button
            v-if="canChange"
            type="button"
            class="link steel"
            @click="plan.finish(s.card, true)"
          >
            {{ w.markDone }}
          </button>
        </p>
        <p v-else-if="s.after || s.behind" class="state late">
          {{ w.atRisk(s.after, s.behind) }}
        </p>
        <details v-if="s.rows.length" :open="!isDone(s.card)">
          <summary :class="{ folds: isDone(s.card) }">
            {{ w.cards(s.rows.length) }}
          </summary>
          <ul>
            <li
              v-for="(r, i) in s.rows"
              :key="r.id ?? `hidden-${i}`"
              @pointerdown="r.id && begin($event, r.id, r.title)"
            >
              <StoneCard
                :row="r"
                :can-change="canChange"
                movable
                :w="w"
                :locale="locale"
                @open="open(r.id!)"
                @menu="menu = r"
                @tick="plan.finish(r.card!, $event)"
              />
            </li>
          </ul>
        </details>
        <button
          v-if="canChange && !isDone(s.card)"
          type="button"
          class="before"
          @click="emit('add', s.card)"
        >
          <span aria-hidden="true">+</span> {{ w.addBefore(s.card.title) }}
        </button>
      </section>
    </div>
    <section v-if="loose.length" class="outside" aria-labelledby="outside">
      <h2 id="outside">{{ w.inNone }}</h2>
      <p v-if="canChange && stones.length" class="muted small">
        {{ narrow || finger ? w.inNoneTap : w.inNoneHint }}
      </p>
      <ul>
        <li
          v-for="r in loose"
          :key="r.id!"
          @pointerdown="stones.length && begin($event, r.id!, r.title)"
        >
          <StoneCard
            :row="r"
            :can-change="canChange"
            :movable="stones.length > 0"
            :w="w"
            :locale="locale"
            @open="open(r.id!)"
            @menu="menu = r"
            @tick="plan.finish(r.card!, $event)"
          />
        </li>
      </ul>
    </section>
  </div>
  <div
    v-if="held"
    class="ghost"
    :style="{ left: `${held.x}px`, top: `${held.y}px` }"
    aria-hidden="true"
  >
    {{ held.title }}
  </div>
  <StoneSheet
    v-if="menu"
    :key="menu.id!"
    :row="menu"
    :stones="others"
    :w="w"
    :locale="locale"
    @close="menu = null"
    @open="open(menu.id!)"
    @put="fromMenu"
  />
</template>
