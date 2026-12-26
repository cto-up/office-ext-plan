<script setup lang="ts">
/** The milestones a card is under: what dragging does, without dragging. */
import { short } from "./days";
import DialogBox from "./DialogBox.vue";
import type { Words } from "./i18n";
import { waitsOnIt, type Row, type Stone } from "./milestones";

defineProps<{ row: Row; stones: Stone[]; w: Words; locale: string }>();
const emit = defineEmits<{
  close: [];
  open: [];
  put: [stone: Stone, on: boolean];
}>();
</script>

<template>
  <DialogBox :heading="row.title" :close="w.close" @close="emit('close')">
    <div class="scroll">
      <p>{{ w.whichWait }}</p>
      <ul class="to-plan">
        <li v-for="s in stones" :key="s.card.id">
          <button
            type="button"
            :aria-pressed="waitsOnIt(s, row.id!)"
            @click="emit('put', s, !waitsOnIt(s, row.id!))"
          >
            <span class="mark-on" aria-hidden="true">
              <svg v-if="waitsOnIt(s, row.id!)" viewBox="0 0 24 24">
                <path d="M5 13l4 4L19 7" />
              </svg>
            </span>
            <span class="text">
              <strong dir="auto">{{ s.card.title }}</strong>
              <span class="muted">{{
                s.due === null ? w.noDateYet : short(s.due, locale)
              }}</span>
            </span>
          </button>
        </li>
      </ul>
      <p class="muted small">{{ w.datesStay }}</p>
      <button type="button" class="link steel" @click="emit('open')">
        {{ w.open }}
      </button>
    </div>
  </DialogBox>
</template>
