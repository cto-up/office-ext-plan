<script setup lang="ts">
/** The plans to change to, on a phone, each with what is late in it. */
import type { AppCard, AppCardType } from "office-ext-sdk";
import { computed } from "vue";
import { away, short } from "./days";
import DialogBox from "./DialogBox.vue";
import type { Words } from "./i18n";
import { cardsWith, sumsOf, type Plan } from "./plans";

const props = defineProps<{
  plans: Plan[];
  here: string;
  cards: AppCard[];
  types: AppCardType[];
  now: number;
  canEdit: boolean;
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{ close: []; open: [id: string]; make: [] }>();

const rows = computed(() =>
  props.plans
    .filter((p) => !p.finishedAt || p.id === props.here)
    .map((p) => {
      const { late, next, from } = sumsOf(
        cardsWith(p.tag, props.cards),
        props.types,
        props.now,
      );
      const says = next
        ? `${next.card.title}, ${away(next.due, props.locale, props.now)}`
        : from !== null && from > props.now
          ? props.w.starts(short(from, props.locale))
          : "";
      return { ...p, late: late.length, says };
    }),
);
</script>

<template>
  <DialogBox :heading="w.plans" :close="w.close" @close="emit('close')">
    <div class="scroll">
      <ul class="to-plan">
        <li v-for="p in rows" :key="p.id">
          <button
            type="button"
            :aria-current="p.id === here ? 'page' : undefined"
            @click="emit('open', p.id)"
          >
            <span class="text">
              <strong dir="auto">{{ p.name }}</strong>
              <span v-if="p.says" class="muted" dir="auto">{{ p.says }}</span>
            </span>
            <strong v-if="p.late" class="late">{{ w.late(p.late) }}</strong>
          </button>
        </li>
        <li>
          <button type="button" @click="emit('open', '')">
            <strong>{{ w.allPlans }}</strong>
          </button>
        </li>
        <li>
          <button
            type="button"
            :aria-current="here ? undefined : 'page'"
            @click="emit('open', 'all')"
          >
            <strong>{{ w.everyCard }}</strong>
          </button>
        </li>
      </ul>
      <button v-if="canEdit" type="button" class="plain" @click="emit('make')">
        {{ w.newPlan }}
      </button>
    </div>
  </DialogBox>
</template>
