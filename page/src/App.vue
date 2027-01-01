<script setup lang="ts">
import type { AppCard, AppOpenedFrom, OfficeApp } from "office-ext-sdk";
import type { OfficeToast } from "office-ext-sdk/parts";
import { computed, onBeforeUnmount, ref, useTemplateRef, watch } from "vue";
import CardPlans from "./CardPlans.vue";
import { useCards } from "./cards";
import { today } from "./days";
import { wordsFor } from "./i18n";
import NewPlan from "./NewPlan.vue";
import { EVERY, pathOf, placeOf, type Place } from "./place";
import PlanAsk from "./PlanAsk.vue";
import PlanPage from "./PlanPage.vue";
import { cardsWith, MAX_PLANS, type Plan } from "./plans";
import PlansHome from "./PlansHome.vue";
import PlansSheet from "./PlansSheet.vue";
import { usePlans } from "./usePlans";

const props = defineProps<{ app: OfficeApp }>();
const { locale } = props.app.context;
const w = wordsFor(locale);

const toast = useTemplateRef<OfficeToast>("toast");
const say = (sentence: string, undo?: () => void) =>
  toast.value?.show(sentence, undo);
const plan = useCards(props.app, w, say);
const { board, cards, failed } = plan;
void plan.load();
const team = usePlans(props.app, plan, w, say);

const now = ref(today());
const midnight = setInterval(() => (now.value = today()), 60_000);

const ask = ref<"plans" | "new" | "rename" | "pick" | "remove" | "card" | null>(
  null,
);
const place = ref<Place>(placeOf(props.app.context.page?.path ?? ""));
/** The card whose button opened the page. */
const from = ref<AppOpenedFrom["card"]>(props.app.context.card);
const stopPlace = props.app.onNavigate((path, { card }) => {
  place.value = placeOf(path);
  ask.value = null;
  from.value = card;
});
function go(to: Partial<Place>, replace = false) {
  place.value = { ...place.value, ...to };
  props.app.navigate(pathOf(place.value), { replace });
}
onBeforeUnmount(() => {
  clearInterval(midnight);
  stopPlace();
  team.stop();
  plan.stop();
});

const all = computed(() => [...cards.value.values()]);
const here = computed(() => team.of(place.value.plan));
/** A team without a plan sees its cards at once. */
const home = computed(
  () =>
    !here.value && place.value.plan !== EVERY && team.plans.value.length > 0,
);
const gone = computed(
  () => !here.value && !["", EVERY].includes(place.value.plan),
);
const shown = computed(() =>
  here.value ? cardsWith(here.value.tag, all.value) : all.value,
);

/** The late card that the person selected on the page of all plans. */
const first = ref<string | null>(null);
function open(id: string, card: string | null = null) {
  first.value = card;
  // A late card is shown on its day.
  go({ plan: id, ...(card && { view: "timeline" }) });
}

const landed = ref<AppCard>();
const inPlans = ref<Plan[]>([]);
/** Each time a card is shown from its button, the page starts again on it. */
const times = ref(0);
/** Back then returns to the card, not to where the page was before it. */
function show(plan: string, { id }: AppCard) {
  ask.value = null;
  first.value = id;
  times.value++;
  go({ plan, view: "timeline" }, true);
}
watch(
  [from, board],
  ([card, there]) => {
    if (!card || !there) return;
    from.value = undefined;
    const known = cards.value.get(card.id);
    if (!known) return say(w.cardNotHere(card.title));
    inPlans.value = team.plans.value.filter((p) => known.tags.includes(p.tag));
    landed.value = known;
    if (inPlans.value.length === 1) show(inPlans.value[0]!.id, known);
    else ask.value = "card";
  },
  { immediate: true, flush: "post" },
);
const choices = computed(() =>
  inPlans.value.length
    ? inPlans.value
    : team.plans.value.filter((p) => !p.finishedAt),
);
async function showIn(p: Plan) {
  const card = landed.value!;
  if (!inPlans.value.length) await team.add(p.tag, [card]);
  show(p.id, card);
}

const phone = matchMedia("(max-width: 639px)");
const narrow = ref(phone.matches);
const turned = () => (narrow.value = phone.matches);
phone.addEventListener("change", turned);
onBeforeUnmount(() => phone.removeEventListener("change", turned));

const busy = ref(false);
const refused = ref("");
const others = computed(() => [
  { id: "", label: w.allPlans },
  { id: EVERY, label: w.everyCard },
  ...team.plans.value
    .filter((p) => !p.finishedAt && p.id !== here.value?.id)
    .map((p) => ({ id: p.id, label: p.name })),
  ...(team.canEdit.value ? [{ id: "+", label: w.newPlan }] : []),
]);
const actions = computed(() => [
  { id: "pick", label: w.pick },
  { id: "rename", label: w.rename },
  { id: "finish", label: here.value?.finishedAt ? w.reopen : w.finish },
  { id: "remove", label: w.remove, look: "delete" as const },
]);
type Picked = CustomEvent<{ id: string }>;
const change = ({ detail: { id } }: Picked) =>
  id === "+" ? begin() : open(id);
function pick({ detail: { id } }: Picked) {
  if (id === "finish") void team.finish(here.value!, !here.value!.finishedAt);
  else ask.value = id as "pick";
}

function begin(withCard = false) {
  if (!withCard) landed.value = undefined;
  if (team.full.value) say(w.tooManyPlans(MAX_PLANS));
  else ask.value = "new";
  refused.value = "";
}
async function make(name: string, tag: string, picked: AppCard[]) {
  busy.value = true;
  const { id, why } = await team.make(name, tag, picked);
  busy.value = false;
  refused.value = why ?? "";
  if (!id) return;
  ask.value = null;
  if (landed.value && picked.some((c) => c.id === landed.value!.id))
    show(id, landed.value);
  else open(id);
}
function done(run: (p: NonNullable<typeof here.value>) => unknown) {
  ask.value = null;
  void run(here.value!);
}
function remove(tagToo: boolean) {
  done((p) => {
    go({ plan: "" });
    return team.remove(p, tagToo);
  });
}

async function act(run: () => Promise<unknown>) {
  try {
    await run();
  } catch (e) {
    if ((e as { code?: string }).code !== "cancelled")
      say((e as Error).message);
  }
}
</script>

<template>
  <main :aria-busy="!board && !failed" :class="{ home }">
    <p v-if="failed" role="alert" class="note">
      {{ failed }}
      <office-button @click="plan.load()">{{ w.retry }}</office-button>
    </p>
    <p v-else-if="!board" class="note muted" role="status">{{ w.loading }}</p>
    <template v-else>
      <p v-if="gone" class="note" role="status">{{ w.planGone }}</p>
      <PlansHome
        v-if="home"
        :plans="team.plans.value"
        :cards="all"
        :types="board.types"
        :now="now"
        :can-edit="team.canEdit.value"
        :w="w"
        :locale="locale"
        @open="open"
        @late="open"
        @make="begin()"
      />
      <PlanPage
        v-else
        :key="`${place.plan} ${times}`"
        :chosen="!!times && first === landed?.id"
        :app="app"
        :plan="plan"
        :of="here"
        :cards="shown"
        :place="place"
        :now="now"
        :first="first"
        :narrow="narrow"
        :w="w"
        :locale="locale"
        @go="go"
        @act="act"
      >
        <template #title>
          <div class="title">
            <h1>
              <button
                v-if="team.plans.value.length && narrow"
                type="button"
                class="to-plans"
                aria-haspopup="dialog"
                @click="ask = 'plans'"
              >
                <span dir="auto">{{ here?.name ?? w.everyCard }}</span>
                <svg viewBox="0 0 24 24" aria-hidden="true">
                  <path d="M6 9l6 6 6-6" />
                </svg>
              </button>
              <office-menu
                v-else-if="team.plans.value.length"
                :items="others"
                :label="w.otherPlan"
                @pick="change"
                ><span dir="auto">{{ here?.name ?? w.everyCard }}</span
                ><svg viewBox="0 0 24 24" aria-hidden="true">
                  <path d="M6 9l6 6 6-6" /></svg
              ></office-menu>
              <template v-else>{{ w.everyCard }}</template>
            </h1>
            <office-menu
              v-if="here && team.canEdit.value"
              :items="actions"
              :label="w.morePlan"
              @pick="pick"
            />
          </div>
        </template>
        <p
          v-if="!team.plans.value.length && all.length && team.canEdit.value"
          class="note muted"
        >
          {{ w.noPlan }}
          <button type="button" class="link steel" @click="begin()">
            {{ w.newPlan }}
          </button>
        </p>
      </PlanPage>
      <CardPlans
        v-if="ask === 'card'"
        :title="landed!.title"
        :plans="choices"
        :none="!inPlans.length"
        :can-edit="team.canEdit.value"
        :w="w"
        @close="ask = null"
        @pick="showIn"
        @make="begin(true)"
        @every="show(EVERY, landed!)"
      />
      <NewPlan
        v-else-if="ask === 'new'"
        :first="landed?.id"
        :cards="all"
        :plans="team.plans.value"
        :busy="busy"
        :refused="refused"
        :w="w"
        :locale="locale"
        @close="ask = null"
        @make="make"
      />
      <PlansSheet
        v-else-if="ask === 'plans'"
        :plans="team.plans.value"
        :here="here?.id ?? ''"
        :cards="all"
        :types="board.types"
        :now="now"
        :can-edit="team.canEdit.value"
        :w="w"
        :locale="locale"
        @close="ask = null"
        @open="
          (id) => {
            ask = null;
            open(id);
          }
        "
        @make="begin()"
      />
      <PlanAsk
        v-else-if="ask && here"
        :what="ask"
        :plan="here"
        :cards="all"
        :w="w"
        :locale="locale"
        @close="ask = null"
        @rename="(name) => done((p) => team.rename(p, name))"
        @pick="(picked) => done((p) => team.add(p.tag, picked))"
        @remove="remove"
      />
    </template>
    <office-toast ref="toast" />
  </main>
</template>
