<script setup lang="ts">
import { onBeforeUnmount, onMounted, useTemplateRef } from "vue";

defineProps<{ heading: string; close: string }>();
const emit = defineEmits<{ close: [] }>();
const box = useTemplateRef<HTMLDialogElement>("box");
const before = document.activeElement as HTMLElement | null;
onMounted(() => box.value?.showModal());
onBeforeUnmount(() => {
  box.value?.close();
  before?.focus();
});

// No <form> in it: Office's frame lets none send, and Chrome then says nothing.
/** What was typed is not lost to a click beside. */
const escape = (e: Event) => {
  e.preventDefault();
  emit("close");
};
</script>

<template>
  <dialog
    ref="box"
    aria-labelledby="heading"
    @cancel="escape"
    @keydown.esc.stop
  >
    <header>
      <h2 id="heading">{{ heading }}</h2>
      <button
        type="button"
        class="icon"
        :aria-label="close"
        @click="emit('close')"
      >
        <svg viewBox="0 0 24 24" aria-hidden="true">
          <path d="M6 6l12 12M18 6L6 18" />
        </svg>
      </button>
    </header>
    <slot />
  </dialog>
</template>
