<script setup lang="ts">
import type { AppCard } from "office-app-sdk";
import { computed, ref } from "vue";
import type { Cards } from "./cards";
import DateField from "./DateField.vue";
import { long, short } from "./days";
import DialogBox from "./DialogBox.vue";
import type { Words } from "./i18n";
import { dueOnDay, quickDays, startsBefore } from "./phone";
import { entryOf } from "./plan";

const props = defineProps<{
  card: AppCard;
  plan: Cards;
  now: number;
  w: Words;
  locale: string;
}>();
const emit = defineEmits<{ close: []; open: [] }>();

const board = computed(() => props.plan.board.value!);
const dates = computed(() => props.plan.datesNow(props.card));
const late = computed(
  () => entryOf(props.card, dates.value, props.now)?.late ?? 0,
);
const about = computed(() =>
  [
    board.value.types.find((t) => t.key === props.card.type)?.label,
    board.value.columns.find((c) => c.id === props.card.columnId)?.name,
    props.card.ownerName ?? props.w.none.person,
  ]
    .filter(Boolean)
    .join(" · "),
);

const day = ref<number | null>(null);
const other = ref(false);
const quick = computed(() => quickDays(props.now));
const clash = computed(() =>
  day.value === null
    ? undefined
    : startsBefore(
        props.card,
        [...props.plan.cards.value.values()],
        board.value.types,
        day.value,
        props.now,
      ),
);

function choose(to: number) {
  other.value = false;
  day.value = to;
}
function move() {
  if (day.value === null) return;
  props.plan.draft(props.card.id, dueOnDay(dates.value, day.value));
  void props.plan.save(props.card.id);
  emit("close");
}
</script>

<template>
  <DialogBox :heading="card.title" :close="w.close" @close="emit('close')">
    <div class="scroll">
      <p class="muted small">{{ about }}</p>
      <p v-if="late" class="late">
        {{ w.wasDue(long(dates.due!, locale), w.daysLate(late)) }}
      </p>
      <p v-else>{{ dates.due === null ? w.noDateYet : plan.inWords(dates) }}</p>
      <template v-if="board.canChange">
        <div role="group" :aria-label="w.newDue" class="days-to-pick">
          <h3>{{ w.newDue }}</h3>
          <button
            v-for="q in quick"
            :key="q.key"
            type="button"
            :aria-pressed="!other && day === q.day"
            @click="choose(q.day)"
          >
            {{ w.quick[q.key](short(q.day, locale)) }}
          </button>
          <button
            type="button"
            :aria-pressed="other"
            @click="
              other = true;
              day = null;
            "
          >
            {{ w.otherDay }}
          </button>
        </div>
        <DateField
          v-if="other"
          :label="w.due"
          :day="day"
          @pick="day = $event"
        />
        <p v-if="clash" class="clash" role="status">
          {{
            w.clash(
              card.ownerName ?? "",
              clash.card.title,
              short(clash.start, locale),
            )
          }}
        </p>
        <button
          type="button"
          class="main"
          :disabled="day === null"
          @click="move"
        >
          {{ day === null ? w.chooseDay : w.moveTo(short(day, locale)) }}
        </button>
      </template>
      <button type="button" class="link steel" @click="emit('open')">
        {{ w.open }}
      </button>
    </div>
  </DialogBox>
</template>
