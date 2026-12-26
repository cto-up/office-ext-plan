<script setup lang="ts">
import { computed } from "vue";

const props = defineProps<{ id: string | null; name: string | null }>();

/** Office's own seven, picked the same way: a person has one colour everywhere. */
const INKS = [
  ["#115e59", "#99f6e4"],
  ["#3730a3", "#c7d2fe"],
  ["#5b21b6", "#ddd6fe"],
  ["#9f1239", "#fecdd3"],
  ["#92400e", "#fde68a"],
  ["#3f6212", "#d9f99d"],
  ["#075985", "#bae6fd"],
];
const ink = computed(() => {
  let h = 0;
  for (const c of props.id ?? "") h = (h * 31 + c.charCodeAt(0)) | 0;
  const [light, dark] = INKS[Math.abs(h) % INKS.length]!;
  return { "--ink": light, "--ink-dark": dark };
});
const initials = computed(() => {
  const words = (props.name ?? "").trim().split(/\s+/);
  const last = words.length > 1 ? words.at(-1)! : "";
  return ([...(words[0] ?? "")][0] ?? "") + ([...last][0] ?? "");
});
</script>

<template>
  <span class="face" :class="{ nobody: !id }" :style="ink" aria-hidden="true">{{
    initials.toUpperCase()
  }}</span>
</template>
