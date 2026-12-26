<script setup lang="ts">
/** A card under a milestone, or under none yet. */
import { computed } from "vue";
import { short } from "./days";
import FaceOf from "./FaceOf.vue";
import type { Words } from "./i18n";
import type { Row } from "./milestones";
import { RISK } from "./plan";

const props = defineProps<{
  row: Row;
  canChange: boolean;
  /** There is a milestone to put it under. */
  movable: boolean;
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{ open: []; menu: []; tick: [done: boolean] }>();

const says = computed(() => {
  const { row, w, locale } = props;
  const day = row.due === null ? "" : short(row.due, locale);
  if (row.after) return w.dueAfter(day);
  if (row.late) return w.wasDue(day, w.daysLate(row.late));
  return day || w.noDue;
});
const team = computed(() =>
  props.row.card ? "" : (props.row.team ?? props.w.yourBoard),
);
/** It is ticked once Office has it. */
function tick(e: Event) {
  const box = e.target as HTMLInputElement;
  emit("tick", box.checked);
  box.checked = props.row.done;
}
</script>

<template>
  <div v-if="!row.id" class="stone-card unseen">
    <svg class="lock" viewBox="0 0 24 24" aria-hidden="true">
      <path d="M6 11h12v9H6zM9 11V8a3 3 0 0 1 6 0v3" />
    </svg>
    <span class="text muted">{{ w.unseen }}</span>
  </div>
  <div v-else class="stone-card" :class="{ over: row.done }">
    <label v-if="row.card && canChange" class="tick-box">
      <input
        type="checkbox"
        :checked="row.done"
        :aria-label="w.tick(row.title)"
        @change="tick"
      />
    </label>
    <span v-else class="tick-box">
      <svg v-if="row.done" viewBox="0 0 24 24" aria-hidden="true">
        <path d="M5 13l4 4L19 7" />
      </svg>
      <span class="sr">{{ row.done ? w.looks.done : w.notDone }}</span>
    </span>
    <button type="button" class="text" @click="emit('open')">
      <strong dir="auto">
        <svg
          v-if="row.card?.type === RISK"
          viewBox="0 0 24 24"
          aria-hidden="true"
        >
          <path class="danger" d="M12 4l9 16H3zM12 10v4M12 17v.1" />
        </svg>
        {{ row.title }}</strong
      >
      <span :class="row.late || row.after ? 'late' : 'muted'">{{ says }}</span>
      <span v-if="team" class="muted" dir="auto">{{ team }}</span>
    </button>
    <template v-if="row.card">
      <FaceOf :id="row.card.ownerId" :name="row.card.ownerName" />
      <span class="sr">{{ row.card.ownerName ?? w.none.person }}</span>
    </template>
    <button
      v-if="canChange && movable"
      type="button"
      class="icon"
      aria-haspopup="dialog"
      :aria-label="w.stonesOfCard(row.title)"
      :title="w.stonesOfCard(row.title)"
      @click="emit('menu')"
    >
      <svg viewBox="0 0 24 24" aria-hidden="true">
        <path d="M5 12h.01M12 12h.01M19 12h.01" />
      </svg>
    </button>
  </div>
</template>
