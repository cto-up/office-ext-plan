<script setup lang="ts">
import type { AppCard } from "office-app-sdk";
import { computed, nextTick, useTemplateRef } from "vue";
import type { Cards } from "./cards";
import DateField from "./DateField.vue";
import type { Words } from "./i18n";
import { short } from "./days";
import { mayStart, type Dates } from "./plan";

const props = defineProps<{
  card: AppCard;
  plan: Cards;
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{ close: []; open: [] }>();

const board = computed(() => props.plan.board.value!);
const dates = computed(() => props.plan.datesNow(props.card));
const type = computed(
  () => board.value.types.find((t) => t.key === props.card.type)?.label,
);
const column = computed(
  () => board.value.columns.find((c) => c.id === props.card.columnId)?.name,
);
const refused = defineModel<boolean>("refused");
const start = useTemplateRef("start");
const due = useTemplateRef("due");
const panel = useTemplateRef<HTMLElement>("panel");

function pick(change: Partial<Dates>) {
  const to = { ...dates.value, ...change };
  const tooLate = to.start !== null && to.due !== null && to.start > to.due;
  refused.value = tooLate;
  if (!tooLate) return props.plan.draftThenSave(props.card.id, to);
  void nextTick(() => {
    start.value?.reset();
    due.value?.reset();
  });
}

defineExpose({ focus: () => panel.value?.focus() });
</script>

<template>
  <aside
    ref="panel"
    class="selected"
    tabindex="-1"
    :aria-label="w.selected"
    @keydown.esc.stop="emit('close')"
  >
    <header>
      <div>
        <p class="muted small">
          {{ [type ?? w.card, column].filter(Boolean).join(" · ") }}
        </p>
        <h2 dir="auto">{{ card.title }}</h2>
        <p class="muted">{{ card.ownerName ?? w.none.person }}</p>
      </div>
      <button
        type="button"
        class="icon"
        :aria-label="w.close"
        @click="emit('close')"
      >
        <svg viewBox="0 0 24 24" aria-hidden="true">
          <path d="M6 6l12 12M18 6L6 18" />
        </svg>
      </button>
    </header>
    <div class="fields">
      <DateField
        v-if="mayStart(card, board.types)"
        ref="start"
        :label="w.start"
        :day="dates.start"
        :disabled="!board.canChange"
        @pick="pick({ start: $event })"
      />
      <DateField
        ref="due"
        :label="w.due"
        :day="dates.due"
        :disabled="!board.canChange"
        @pick="pick({ due: $event })"
      />
    </div>
    <p v-if="refused" class="late small" role="alert">{{ w.startTooLate }}</p>
    <p
      v-else-if="
        dates.start !== null && dates.due !== null && dates.start > dates.due
      "
      class="small"
    >
      {{ w.startsAfter(short(dates.start, locale), short(dates.due, locale)) }}
    </p>
    <p
      v-else-if="!card.type && board.canChange && mayStart(card, board.types)"
      class="muted small"
    >
      {{ w.becomes }}
    </p>
    <office-button @click="emit('open')">{{ w.open }}</office-button>
  </aside>
</template>
