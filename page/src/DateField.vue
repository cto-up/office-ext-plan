<script setup lang="ts">
/** A date to type. Apart, so that news of the board, which draw the page again,
 * leave a date half typed as it is. */
import { ref } from "vue";
import { dayOf, isoOf } from "./days";

const props = defineProps<{
  label: string;
  day: number | null;
  disabled?: boolean;
}>();
const emit = defineEmits<{ pick: [day: number | null] }>();
const input = ref<HTMLInputElement>();

/** A year being typed is 0002, then 0020: it is a date once it has four digits. */
function typed() {
  const { value, validity } = input.value!;
  if (validity.badInput || (value && Number(value.slice(0, 4)) < 1970)) return;
  emit("pick", value ? dayOf(value) : null);
}

defineExpose({
  /** Shows the card's date again, when the one typed was refused. */
  reset: () =>
    (input.value!.value = props.day === null ? "" : isoOf(props.day)),
});
</script>

<template>
  <label class="field">
    {{ label }}
    <input
      ref="input"
      type="date"
      max="9999-12-31"
      :value="day === null ? '' : isoOf(day)"
      :disabled="disabled"
      @change="typed"
    />
  </label>
</template>
