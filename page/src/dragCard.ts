import { onBeforeUnmount, ref } from "vue";

const FAR = 5;
const EDGE = 60;
const STEP = 14;

/** A card dragged by a mouse or a pen onto a milestone. A finger scrolls: it
 * has the card's menu. */
export function useDragCard(o: {
  may: () => boolean;
  /** What scrolls when the card is held near its side. */
  scroller: () => HTMLElement | null;
  drop: (id: string, stone: string) => void;
}) {
  const held = ref<{ id: string; title: string; x: number; y: number }>();
  const over = ref<string>();
  let from: { id: string; title: string; x: number; y: number } | undefined;
  let moved = false;
  let frame = 0;

  function begin(e: PointerEvent, id: string, title: string) {
    moved = false;
    if (e.button !== 0 || e.pointerType === "touch" || !o.may()) return;
    from = { id, title, x: e.clientX, y: e.clientY };
    window.addEventListener("pointermove", move);
    window.addEventListener("pointerup", up);
    window.addEventListener("pointercancel", stop);
    window.addEventListener("keydown", escape, true);
  }

  function move(e: PointerEvent) {
    if (!from) return;
    if (!moved && Math.hypot(e.clientX - from.x, e.clientY - from.y) < FAR)
      return;
    if (!moved) frame = requestAnimationFrame(scroll);
    moved = true;
    held.value = { ...from, x: e.clientX, y: e.clientY };
    look();
  }

  function look() {
    if (!held.value) return;
    over.value = document
      .elementFromPoint(held.value.x, held.value.y)
      ?.closest<HTMLElement>("[data-stone]")?.dataset.stone;
  }

  function scroll() {
    const box = o.scroller();
    if (!held.value || !box) return;
    const { left, right } = box.getBoundingClientRect();
    const { x } = held.value;
    const by =
      x < left + EDGE ? -STEP : x > right - EDGE && x < right ? STEP : 0;
    if (by) {
      box.scrollLeft += by;
      look();
    }
    frame = requestAnimationFrame(scroll);
  }

  function up() {
    const id = held.value?.id;
    const on = over.value;
    stop();
    if (id && on) o.drop(id, on);
  }

  function escape(e: KeyboardEvent) {
    if (e.key !== "Escape") return;
    e.stopPropagation();
    stop();
  }

  function stop() {
    cancelAnimationFrame(frame);
    from = undefined;
    held.value = undefined;
    over.value = undefined;
    window.removeEventListener("pointermove", move);
    window.removeEventListener("pointerup", up);
    window.removeEventListener("pointercancel", stop);
    window.removeEventListener("keydown", escape, true);
  }
  onBeforeUnmount(stop);

  /** The click that ends a drag is not a click on the card. */
  const dragged = () => moved;
  return { held, over, begin, dragged };
}
