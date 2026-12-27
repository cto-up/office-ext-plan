<script setup lang="ts">
import type { AppCard, AppCardType } from "office-ext-sdk";
import { computed } from "vue";
import { away, monthName, monthsOf, short } from "./days";
import FaceOf from "./FaceOf.vue";
import type { Words } from "./i18n";
import { between } from "./plan";
import { cardsWith, sumsOf, type Plan, type Sums } from "./plans";

const props = defineProps<{
  plans: Plan[];
  cards: AppCard[];
  types: AppCardType[];
  now: number;
  canEdit: boolean;
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{
  open: [id: string];
  late: [plan: string, card: string];
  make: [];
}>();

const FACES = 6;
/** Six months: one before today and five after, or as far as the plans go. */
const BEFORE = 30;
const SHOWN = 180;
const FAR = 730;

interface Row extends Plan {
  sums: Sums;
}
const rows = computed<Row[]>(() =>
  props.plans.map((p) => ({
    ...p,
    sums: sumsOf(cardsWith(p.tag, props.cards), props.types, props.now),
  })),
);
const open = computed(() =>
  rows.value
    .filter((p) => !p.finishedAt)
    .sort((a, b) => (a.sums.from ?? Infinity) - (b.sums.from ?? Infinity) || 0),
);
const finished = computed(() =>
  rows.value
    .filter((p) => p.finishedAt)
    .sort((a, b) => b.finishedAt!.localeCompare(a.finishedAt!)),
);
/** A card in two plans is late once. */
const late = computed(() => {
  const all = new Map(
    open.value.flatMap((p) =>
      p.sums.late.map((e) => [e.card.id, { e, plan: p }] as const),
    ),
  );
  return [...all.values()].sort((a, b) => a.e.due - b.e.due);
});

const range = computed(() => {
  const ends = open.value.flatMap(({ sums }) =>
    sums.to === null ? [] : [sums.from!, sums.to],
  );
  const from = between(
    Math.min(props.now, ...ends) - 7,
    props.now - FAR,
    props.now - BEFORE,
  );
  return {
    from,
    to: between(
      Math.max(props.now, ...ends) + 14,
      from + SHOWN,
      props.now + FAR,
    ),
  };
});
const at = (day: number) => {
  const { from, to } = range.value;
  return `${(between(day - from, 0, to - from) / (to - from)) * 100}%`;
};
const months = computed(() => {
  const all = monthsOf(range.value.from, range.value.to);
  const step = Math.ceil(all.length / 8);
  return all.filter((_, i) => i % step === 0);
});
const wide = (from: number, to: number) => ({
  left: at(from),
  width: `calc(${at(to + 1)} - ${at(from)})`,
});
</script>

<template>
  <header class="top">
    <div>
      <h1>{{ w.plans }}</h1>
      <p class="muted">{{ w.underWay(open.length) }}</p>
    </div>
    <div class="ways">
      <button type="button" class="link steel" @click="emit('open', 'all')">
        {{ w.everyCard }}
      </button>
      <office-button v-if="canEdit" look="primary" @click="emit('make')">{{
        w.newPlan
      }}</office-button>
    </div>
  </header>
  <p v-if="late.length" class="banner">
    <button
      type="button"
      @click="emit('late', late[0]!.plan.id, late[0]!.e.card.id)"
    >
      <svg viewBox="0 0 24 24" aria-hidden="true">
        <path class="danger" d="M12 4l9 16H3zM12 10v4M12 17v.1" />
      </svg>
      <strong class="late">{{
        late.length === 1 ? w.oneLate : w.someLate(late.length)
      }}</strong>
      <span dir="auto">{{
        w.inPlan(
          late[0]!.e.card.title,
          w.daysLate(late[0]!.e.late),
          late[0]!.plan.name,
        )
      }}</span>
    </button>
  </p>
  <section v-if="open.length" class="plans">
    <div class="months" aria-hidden="true">
      <div>
        <span v-for="m in months" :key="m" :style="{ left: at(m) }">{{
          monthName(m, locale)
        }}</span>
        <span class="now" :style="{ left: at(now) }">{{ w.today }}</span>
      </div>
    </div>
    <ul>
      <li v-for="p in open" :key="p.id">
        <div class="about">
          <h2>
            <button type="button" dir="auto" @click="emit('open', p.id)">
              {{ p.name }}
            </button>
          </h2>
          <p class="muted">
            {{ w.cards(p.sums.cards) }} ·
            {{
              p.sums.from !== null && p.sums.from > now && !p.sums.done
                ? w.starts(short(p.sums.from, locale))
                : w.done(p.sums.done)
            }}<template v-if="p.sums.late.length">
              ·
              <strong class="late">{{
                w.late(p.sums.late.length)
              }}</strong></template
            >
          </p>
          <p v-if="p.sums.next" class="next">
            <svg viewBox="0 0 16 16" aria-hidden="true">
              <path class="stone" d="M8 1l7 7-7 7-7-7z" />
            </svg>
            <span
              ><strong dir="auto">{{ p.sums.next.card.title }}</strong
              >, {{ short(p.sums.next.due, locale) }},
              {{ away(p.sums.next.due, locale, now) }}</span
            >
          </p>
          <p v-if="p.sums.people.length" class="faces">
            <FaceOf
              v-for="f in p.sums.people.slice(0, FACES)"
              v-bind="f"
              :key="f.id"
              :title="f.name"
            />
            <span
              v-if="p.sums.people.length > FACES"
              class="muted small"
              aria-hidden="true"
              >+{{ p.sums.people.length - FACES }}</span
            >
            <span class="sr">{{
              p.sums.people.map((f) => f.name).join(", ")
            }}</span>
          </p>
        </div>
        <div class="strip" aria-hidden="true">
          <i class="today" :style="{ left: at(now) }" />
          <template v-if="p.sums.from !== null">
            <i class="span" :style="wide(p.sums.from, p.sums.to!)" />
            <svg
              v-for="m in p.sums.milestones"
              :key="m.card.id"
              viewBox="0 0 16 16"
              :style="{ left: at(m.due) }"
            >
              <title>{{ m.card.title }}, {{ short(m.due, locale) }}</title>
              <path class="stone" d="M8 1l7 7-7 7-7-7z" />
            </svg>
          </template>
          <span v-else class="muted small">{{ w.noDateYet }}</span>
        </div>
      </li>
    </ul>
  </section>
  <details v-if="finished.length" class="finished">
    <summary>{{ w.finishedPlans(finished.length) }}</summary>
    <ul>
      <li v-for="p in finished" :key="p.id">
        <button
          type="button"
          class="link steel"
          dir="auto"
          @click="emit('open', p.id)"
        >
          {{ p.name }}
        </button>
        <span class="muted">{{ w.cards(p.sums.cards) }}</span>
      </li>
    </ul>
  </details>
</template>
