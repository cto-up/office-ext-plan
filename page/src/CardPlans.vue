<script setup lang="ts">
/** A card whose button opened Plan is in several plans, or in none. */
import DialogBox from "./DialogBox.vue";
import type { Words } from "./i18n";
import type { Plan } from "./plans";

defineProps<{
  title: string;
  /** Those to choose among. */
  plans: Plan[];
  /** The card is in none of them yet. */
  none: boolean;
  /** Whether the person may add it to one, or make one. */
  canEdit: boolean;
  w: Words;
}>();
const emit = defineEmits<{
  close: [];
  pick: [plan: Plan];
  make: [];
  every: [];
}>();
</script>

<template>
  <DialogBox
    :heading="none ? w.cardInNone(title) : w.cardInSome(title)"
    :close="w.close"
    @close="emit('close')"
  >
    <div class="form">
      <div class="scroll">
        <p v-if="!none || (canEdit && plans.length)" class="muted">
          {{ none ? w.toOne : w.whichPlan }}
        </p>
        <ul v-if="!none || canEdit" class="to-plan">
          <li v-for="p in plans" :key="p.id">
            <button type="button" @click="emit('pick', p)">
              <strong dir="auto">{{ p.name }}</strong>
            </button>
          </li>
        </ul>
      </div>
      <footer>
        <button type="button" class="plain" @click="emit('every')">
          {{ w.amongEvery }}
        </button>
        <button
          v-if="none && canEdit"
          type="button"
          class="main"
          @click="emit('make')"
        >
          {{ w.newPlan }}
        </button>
      </footer>
    </div>
  </DialogBox>
</template>
