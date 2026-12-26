<script setup lang="ts">
/** What the menu of a plan asks: its new name, cards to add, or whether to
 * delete it. */
import type { AppCard } from "office-app-sdk";
import { computed, ref } from "vue";
import CardPicker from "./CardPicker.vue";
import DialogBox from "./DialogBox.vue";
import type { Words } from "./i18n";
import { cardsWith, MAX_NAME, type Plan } from "./plans";

const props = defineProps<{
  what: "rename" | "pick" | "remove";
  plan: Plan;
  cards: AppCard[];
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{
  close: [];
  rename: [name: string];
  pick: [cards: AppCard[]];
  remove: [tagToo: boolean];
}>();

const name = ref(props.plan.name);
const wrong = ref("");
const picked = ref(new Set<string>());
const tagToo = ref(false);
const inside = computed(() => cardsWith(props.plan.tag, props.cards));
const others = computed(() =>
  props.cards.filter((c) => !c.tags.includes(props.plan.tag)),
);
const heading = computed(() =>
  props.what === "remove"
    ? props.w.removeAsk(props.plan.name)
    : props.what === "rename"
      ? props.w.rename
      : props.w.pick,
);

function yes() {
  if (props.what === "remove") return emit("remove", tagToo.value);
  if (props.what === "pick")
    return emit(
      "pick",
      others.value.filter((c) => picked.value.has(c.id)),
    );
  const said = name.value.trim();
  const { length } = [...said];
  if (!length) wrong.value = props.w.nameNeeded;
  else if (length > MAX_NAME)
    wrong.value = props.w.nameTooLong(length, MAX_NAME);
  else emit("rename", said);
}
</script>

<template>
  <DialogBox :heading="heading" :close="w.close" @close="emit('close')">
    <div class="form">
      <div class="scroll">
        <template v-if="what === 'rename'">
          <label class="named">
            {{ w.name }}
            <input
              v-model="name"
              type="text"
              autofocus
              autocomplete="off"
              :aria-invalid="!!wrong"
              aria-describedby="wrong"
              @input="wrong = ''"
              @keydown.enter="yes"
            />
          </label>
          <p id="wrong" class="late small" role="alert">{{ wrong }}</p>
        </template>
        <CardPicker
          v-else-if="what === 'pick'"
          v-model="picked"
          :cards="others"
          :w="w"
          :locale="locale"
        />
        <template v-else-if="inside.length">
          <p>{{ w.removeSays(inside.length) }}</p>
          <label class="check"
            ><input v-model="tagToo" type="checkbox" />{{
              w.removeTag(plan.tag)
            }}</label
          >
        </template>
      </div>
      <footer>
        <p class="muted small">
          {{
            what === "rename"
              ? w.renameHint(plan.tag)
              : what === "pick"
                ? w.tagSays(plan.tag)
                : ""
          }}
        </p>
        <button type="button" class="plain" @click="emit('close')">
          {{ w.cancel }}
        </button>
        <button
          type="button"
          class="main"
          @click="yes"
          :class="{ danger: what === 'remove' }"
          :disabled="what === 'pick' && !picked.size"
        >
          {{
            what === "remove"
              ? w.remove
              : what === "rename"
                ? w.save
                : w.addSome(picked.size)
          }}
        </button>
      </footer>
    </div>
  </DialogBox>
</template>
