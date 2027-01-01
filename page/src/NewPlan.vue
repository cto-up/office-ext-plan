<script setup lang="ts">
import type { AppCard } from "office-ext-sdk";
import { computed, ref } from "vue";
import CardPicker from "./CardPicker.vue";
import DialogBox from "./DialogBox.vue";
import type { Words } from "./i18n";
import { cardsWith, freeTag, MAX_NAME, tagFor, type Plan } from "./plans";

const props = defineProps<{
  cards: AppCard[];
  /** The one it is made for. */
  first?: string;
  plans: Plan[];
  busy: boolean;
  /** Why Office did not take it. */
  refused: string;
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{
  close: [];
  make: [name: string, tag: string, cards: AppCard[]];
}>();

const name = ref("");
const empty = ref(false);
const picked = ref(new Set(props.first ? [props.first] : []));
const takeIn = ref(false);
const wrong = ref("");

const wish = computed(() => tagFor(name.value.trim()));
const ofPlans = computed(() => new Set(props.plans.map((p) => p.tag)));
const ofCards = computed(() => new Set(props.cards.flatMap((c) => c.tags)));
/** Of another plan: never shared. On cards only: the person chooses. */
const free = computed(() =>
  freeTag(wish.value, new Set([...ofPlans.value, ...ofCards.value])),
);
const used = computed(() =>
  name.value.trim() && !ofPlans.value.has(wish.value)
    ? cardsWith(wish.value, props.cards)
    : [],
);
const tag = computed(() =>
  used.value.length && takeIn.value ? wish.value : free.value,
);
const chosen = computed(() => {
  const ids = new Set(empty.value ? [] : picked.value);
  if (tag.value === wish.value) for (const c of used.value) ids.add(c.id);
  return props.cards.filter((c) => ids.has(c.id));
});

function make() {
  const said = name.value.trim();
  const { length } = [...said];
  wrong.value = !length
    ? props.w.nameNeeded
    : length > MAX_NAME
      ? props.w.nameTooLong(length, MAX_NAME)
      : "";
  if (!wrong.value && !props.busy) emit("make", said, tag.value, chosen.value);
}
</script>

<template>
  <DialogBox :heading="w.newPlan" :close="w.close" @close="emit('close')">
    <div class="form">
      <div class="scroll">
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
            @keydown.enter="make"
          />
        </label>
        <p id="wrong" class="late small" role="alert">{{ wrong || refused }}</p>
        <fieldset v-if="used.length" class="choice">
          <legend>{{ w.tagUsed(used.length, wish) }}</legend>
          <label
            ><input v-model="takeIn" type="radio" :value="true" />{{
              w.takeIn(used.length)
            }}</label
          >
          <label
            ><input v-model="takeIn" type="radio" :value="false" />{{
              w.useOther(free)
            }}</label
          >
        </fieldset>
        <fieldset class="ways-in">
          <legend>{{ w.startWith }}</legend>
          <label :class="{ on: !empty }">
            <input v-model="empty" type="radio" :value="false" class="sr" />
            <strong>{{ w.fromBoard }}</strong>{{ w.fromBoardHint }}
          </label>
          <label :class="{ on: empty }">
            <input v-model="empty" type="radio" :value="true" class="sr" />
            <strong>{{ w.fromNothing }}</strong>{{ w.fromNothingHint }}
          </label>
        </fieldset>
        <CardPicker
          v-if="!empty"
          v-model="picked"
          :cards="cards"
          :w="w"
          :locale="locale"
        />
      </div>
      <footer>
        <p class="muted small">{{ name.trim() ? w.tagSays(tag) : "" }}</p>
        <button type="button" class="main" @click="make" :disabled="busy">
          {{ chosen.length ? w.createWith(chosen.length) : w.create }}
        </button>
      </footer>
    </div>
  </DialogBox>
</template>
