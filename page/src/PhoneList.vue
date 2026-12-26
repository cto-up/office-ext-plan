<script setup lang="ts">
import type { AppCard } from "office-app-sdk";
import { computed, ref } from "vue";
import type { Cards } from "./cards";
import { short } from "./days";
import FaceOf from "./FaceOf.vue";
import type { Words } from "./i18n";
import MoveSheet from "./MoveSheet.vue";
import { byWhen } from "./phone";
import { between, isDone, lookOf, MILESTONE, RISK, type Entry } from "./plan";

const props = defineProps<{
  entries: Entry[];
  loose: AppCard[];
  plan: Cards;
  now: number;
  first: string | null;
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{ open: [id: string] }>();

const chosen = ref(props.first);
const card = computed(() =>
  chosen.value ? props.plan.cards.value.get(chosen.value) : undefined,
);
const groups = computed(() => [
  ...byWhen(props.entries, props.now, props.locale).map((g) => ({
    key: g.when,
    name: props.w.when[g.when],
    rows: g.entries.map((e) => ({
      card: e.card,
      late: e.late,
      says: saysOf(e),
    })),
  })),
  ...(props.loose.length
    ? [
        {
          key: "none",
          name: props.w.noDateYet,
          rows: props.loose.map((c) => ({ card: c, late: 0, says: "" })),
        },
      ]
    : []),
]);

function saysOf(e: Entry): string {
  const due = short(e.due, props.locale);
  if (e.late) return props.w.wasDue(due, props.w.daysLate(e.late));
  if (e.start === null) return props.w.dueOn(due);
  if (e.start <= props.now) return props.w.until(due);
  return `${short(e.start, props.locale)} ${props.w.to} ${due}`;
}

const kindOf = ({ type }: AppCard) =>
  type === MILESTONE ? "milestone" : type === RISK ? "risk" : "dot";

/** Today and the milestones to come, on one line. */
const GAP = 19;
const strip = computed(() => {
  const all = props.entries
    .filter(
      (e) => e.card.type === MILESTONE && !isDone(e.card) && e.due >= props.now,
    )
    .sort((a, b) => a.due - b.due);
  const last = all.at(-1)?.due;
  if (last === undefined) return [];
  const span = Math.max(last - props.now, 1);
  let said = 0;
  return all.map((e) => {
    const at = between(((e.due - props.now) / span) * 84 + 12, 12, 96);
    const fits = at - said >= GAP || (said === 0 && at > 12 + GAP);
    if (fits) said = at;
    return { id: e.card.id, at, name: fits ? short(e.due, props.locale) : "" };
  });
});
</script>

<template>
  <div v-if="strip.length" class="track" aria-hidden="true">
    <i class="past" />
    <span class="today-dot" /><b class="today-word">{{ w.today }}</b>
    <template v-for="m in strip" :key="m.id">
      <svg viewBox="0 0 16 16" :style="{ left: `${m.at}%` }">
        <path class="stone" d="M8 1l7 7-7 7-7-7z" />
      </svg>
      <b v-if="m.name" :style="{ left: `${m.at}%` }">{{ m.name }}</b>
    </template>
  </div>
  <section v-for="g in groups" :key="g.key" class="when">
    <h2>{{ g.name }}</h2>
    <ul>
      <li v-for="r in g.rows" :key="r.card.id">
        <button type="button" :data-id="r.card.id" @click="chosen = r.card.id">
          <span class="mark" :class="lookOf(r.card)">
            <svg
              v-if="kindOf(r.card) === 'milestone'"
              viewBox="0 0 16 16"
              aria-hidden="true"
            >
              <path class="stone" d="M8 1l7 7-7 7-7-7z" />
            </svg>
            <svg
              v-else-if="kindOf(r.card) === 'risk'"
              viewBox="0 0 24 24"
              aria-hidden="true"
            >
              <path class="danger" d="M12 4l9 16H3zM12 10v4M12 17v.1" />
            </svg>
            <span v-else class="dot" />
          </span>
          <span class="text">
            <strong dir="auto">{{ r.card.title }}</strong>
            <span v-if="r.says" :class="r.late ? 'late' : 'muted'">{{
              r.says
            }}</span>
          </span>
          <FaceOf :id="r.card.ownerId" :name="r.card.ownerName" />
          <span class="sr">{{ r.card.ownerName ?? w.none.person }}</span>
        </button>
      </li>
    </ul>
  </section>
  <MoveSheet
    v-if="card"
    :key="card.id"
    :card="card"
    :plan="plan"
    :now="now"
    :w="w"
    :locale="locale"
    @close="chosen = null"
    @open="
      emit('open', card.id);
      chosen = null;
    "
  />
</template>
