<script setup lang="ts">
import type { AppCard } from "office-ext-sdk";
import { computed, ref } from "vue";
import { dayOf, short } from "./days";
import type { Words } from "./i18n";
import { isDone } from "./plan";
import { found } from "./plans";

/** The rest is found by a word: a list of 5,000 helps nobody. */
const SHOWN = 100;

const props = defineProps<{ cards: AppCard[]; w: Words; locale: string }>();
const picked = defineModel<Set<string>>({ required: true });
const words = ref("");
/** What is still to do first, then as on the board: the last changed first. */
const all = computed(() =>
  found(props.cards, words.value).sort((a, b) => +isDone(a) - +isDone(b)),
);

function toggle(id: string) {
  const next = new Set(picked.value);
  if (!next.delete(id)) next.add(id);
  picked.value = next;
}
</script>

<template>
  <div class="picker">
    <input
      v-model="words"
      type="search"
      :placeholder="w.find"
      :aria-label="w.find"
    />
    <ul>
      <li v-for="c in all.slice(0, SHOWN)" :key="c.id">
        <label>
          <input
            type="checkbox"
            :checked="picked.has(c.id)"
            @change="toggle(c.id)"
          />
          <span dir="auto">{{ c.title }}</span>
          <span class="muted">{{
            c.dueOn ? short(dayOf(c.dueOn), locale) : w.noDue
          }}</span>
        </label>
      </li>
    </ul>
    <p v-if="!all.length" class="muted">{{ w.noneFound }}</p>
    <p v-if="all.length > SHOWN" class="muted small">
      {{ w.moreCards(all.length - SHOWN) }}
    </p>
  </div>
</template>
