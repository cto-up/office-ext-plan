import AxeBuilder from "@axe-core/playwright";
import {
  expect,
  test,
  type FrameLocator,
  type Locator,
  type Page,
} from "@playwright/test";
import { board, card, task } from "../board";
import { day, openOffice } from "./office";

const ana = { ownerId: "u-ana", ownerName: "Ana Lopez" };
const ben = { ownerId: "u-ben", ownerName: "Ben Okafor" };
const cards = () => ({
  pages: task("Write the product pages", day(-3), day(15), {
    ...ben,
    status: "IN_PROGRESS",
    columnId: "doing",
    fields: { ctoup_plan_start: day(-3), stream: "web" },
  }),
  site: task("Set up the new site", day(-8), day(-2), {
    ...ana,
    status: "IN_PROGRESS",
    columnId: "doing",
  }),
  approved: card({
    title: "Design approved",
    dueOn: day(22),
    type: "ctoup_plan_milestone",
    ...ana,
  }),
  bug: card({ title: "Links break", dueOn: day(8), type: "bug", ...ben }),
  texts: card({ title: "Newsletter text", dueOn: day(20) }),
  risk: card({
    title: "Old links may break",
    dueOn: day(30),
    type: "ctoup_plan_risk",
    ...ben,
  }),
  talks: task("Interview five customers", day(-9), day(-4), {
    ...ana,
    status: "DONE",
    columnId: "done",
  }),
  wrong: task("Dates to check", day(12), day(5)),
  cookie: card({ title: "Cookie notice" }),
});
const hit = (f: FrameLocator, title: string) =>
  f.locator(`.hit[aria-label*="${title}"]`);

async function dragBy(
  page: Page,
  on: Locator,
  days: number,
  from: "middle" | "left" | "right" = "middle",
) {
  await on.scrollIntoViewIfNeeded();
  const r = (await on.boundingBox())!;
  const px = await dayWidth(on);
  const x =
    from === "middle"
      ? r.x + r.width / 2
      : from === "left"
        ? r.x - 2
        : r.x + r.width + 2;
  const y = r.y + r.height / 2;
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x + (days * px) / 2, y);
  await page.mouse.move(x + days * px, y);
  await page.mouse.up();
}
const dayWidth = (on: Locator) =>
  on.evaluate((e) => (e.closest(".timeline")!.clientWidth - 124) / 70);
const held = (page: Page, id: string) =>
  page.evaluate((id) => {
    const c = window.office.cards.get(id)!;
    return [c.fields.ctoup_plan_start ?? null, c.dueOn, c.type];
  }, id);

test.use({ viewport: { width: 1200, height: 1500 } });

test("two people see a bar move, one moves the end, and Undo gives it back", async ({
  page,
}) => {
  const c = cards();
  const { ana: a, ben: b } = await openOffice(page, board(Object.values(c)), [
    { id: "ana" },
    { id: "ben" },
  ]);
  await expect(hit(a!, "product pages")).toBeVisible();
  await expect(hit(b!, "product pages")).toBeVisible();

  await dragBy(page, hit(a!, "product pages"), 2);
  await expect
    .poll(() => held(page, c.pages.id))
    .toEqual([day(-1), day(17), "ctoup_plan_task"]);
  const label = await hit(a!, "product pages").getAttribute("aria-label");
  await expect(hit(b!, "product pages")).toHaveAttribute("aria-label", label!);

  await dragBy(page, hit(b!, "product pages"), 3, "right");
  await expect
    .poll(() => held(page, c.pages.id))
    .toEqual([day(-1), day(20), "ctoup_plan_task"]);
  await b!.getByRole("button", { name: "Undo" }).click();
  await expect
    .poll(() => held(page, c.pages.id))
    .toEqual([day(-1), day(17), "ctoup_plan_task"]);
  await expect(a!.locator(".selected")).toHaveCount(0);
});

test("who drags a bar that somebody else just moved is told, and overwrites nothing", async ({
  page,
}) => {
  const c = cards();
  const { ana: a } = await openOffice(page, board(Object.values(c)), [
    { id: "ana" },
    { id: "ben" },
  ]);
  await expect(hit(a!, "product pages")).toBeVisible();
  // Ben's change is on its way to Ana.
  await page.evaluate(
    ([id, due]) => {
      window.office.quiet = true;
      window.office.change(id!, { dueOn: due });
    },
    [c.pages.id, day(25)],
  );
  await dragBy(page, hit(a!, "product pages"), 2);
  await expect(
    a!.getByRole("status").filter({ hasText: "Somebody changed" }),
  ).toBeVisible();
  expect(await held(page, c.pages.id)).toEqual([
    day(-3),
    day(25),
    "ctoup_plan_task",
  ]);
  await expect(a!.getByRole("button", { name: "Undo" })).toHaveCount(0);
});

test("a card without a type stretched to the left becomes a Task, with Undo; a Bug has no end", async ({
  page,
}) => {
  const c = cards();
  const { ana: a } = await openOffice(page, board(Object.values(c)), [
    { id: "ana" },
  ]);
  const mark = hit(a!, "Newsletter text");
  await mark.scrollIntoViewIfNeeded();
  await expect(hit(a!, "Links break").locator(".end")).toHaveCount(0);
  await expect(hit(a!, "Design approved").locator(".end")).toHaveCount(0);
  await dragBy(page, mark, -4, "left");
  await expect
    .poll(() => held(page, c.texts.id))
    .toEqual([day(16), day(20), "ctoup_plan_task"]);
  await expect(
    a!.getByRole("status").filter({ hasText: "Now a Task" }),
  ).toBeVisible();
  await a!.getByRole("button", { name: "Undo" }).click();
  await expect
    .poll(() => held(page, c.texts.id))
    .toEqual([null, day(20), null]);
});

test("a card without a date goes on the day it is dropped on, or typed", async ({
  page,
}) => {
  const c = cards();
  const { ana: a } = await openOffice(page, board([c.cookie]), [{ id: "ana" }]);
  await expect(a!.getByText("No card has a due date yet.")).toBeVisible();
  const chip = a!.getByRole("button", { name: "Cookie notice" });
  const from = (await chip.boundingBox())!;
  const today = (await a!.locator(".lines .today").boundingBox())!;
  const sheet = (await a!.locator(".timeline").boundingBox())!;
  const px = await dayWidth(a!.locator(".sheet"));
  await page.mouse.move(from.x + 20, from.y + 20);
  await page.mouse.down();
  await page.mouse.move(from.x + 60, from.y - 10);
  await page.mouse.move(today.x + 1 + 6 * px, sheet.y + sheet.height - 20);
  await expect(a!.locator(".now.drop")).toBeVisible();
  await page.mouse.up();
  await expect
    .poll(() => held(page, c.cookie.id))
    .toEqual([null, day(6), null]);
  await expect(a!.locator(".selected")).toHaveCount(0);

  await hit(a!, "Cookie notice").click();
  await a!.locator(".selected").getByLabel("Due").fill(day(9));
  await expect
    .poll(() => held(page, c.cookie.id))
    .toEqual([null, day(9), null]);
  // The start may not go past it.
  await a!.locator(".selected").getByLabel("Start").fill(day(12));
  await expect(a!.getByRole("alert")).toHaveText(/The start would be after/);
  await expect(a!.locator(".selected").getByLabel("Start")).toHaveValue("");
  expect(await held(page, c.cookie.id)).toEqual([null, day(9), null]);
  await a!.getByRole("button", { name: "Open the card" }).click();
  await expect
    .poll(() => page.evaluate(() => window.office.calls.at(-1)))
    .toMatchObject({ method: "openCard", params: { id: c.cookie.id } });
  await expect(a!.locator(".selected")).toHaveCount(0);
});

test("the keyboard alone moves a bar, and its dates are said", async ({
  page,
}) => {
  const c = cards();
  const { ana: a } = await openOffice(page, board(Object.values(c)), [
    { id: "ana" },
  ]);
  const pages = hit(a!, "product pages");
  await pages.focus();
  for (const k of ["ArrowRight", "ArrowRight", "Shift+ArrowRight"])
    await page.keyboard.press(k);
  await expect(a!.locator("[aria-live=polite].sr")).toHaveText(/ to /);
  await expect
    .poll(() => held(page, c.pages.id))
    .toEqual([day(-1), day(18), "ctoup_plan_task"]);
  expect(
    await page.evaluate(
      () =>
        window.office.calls.filter((x) => x.method === "changeCards").length,
    ),
  ).toBe(1);
  await expect(pages).toBeFocused();
  await expect(pages).toHaveAttribute(
    "aria-label",
    /^Task, Write the product pages, Ben Okafor, .+ to .+, In progress$/,
  );

  await page.keyboard.press("Enter");
  await expect(a!.locator(".selected")).toBeFocused();
  await page.keyboard.press("Escape");
  await expect(pages).toBeFocused();
  await page.keyboard.press("ArrowDown");
  await expect(pages).not.toBeFocused();
  await expect(a!.locator(".hit:focus")).toHaveCount(1);
  await expect(a!.locator('.hit[tabindex="0"]')).toHaveCount(1);
});

test("groups by a field of the board, in the address; late cards are counted and said", async ({
  page,
}) => {
  const c = cards();
  const { ana: a } = await openOffice(page, board(Object.values(c)), [
    { id: "ana" },
  ]);
  await expect(a!.locator(".group h2")).toHaveText([
    "Ana Lopez",
    "Ben Okafor",
    "Nobody yet",
  ]);
  await expect(a!.getByRole("button", { name: "1 late" })).toBeVisible();
  await expect(a!.getByText("2 days late")).toBeVisible();
  await expect(
    a!.getByText(/Next: Design approved on .+, in 22 days/),
  ).toBeVisible();
  await expect(a!.getByText("Starts after it is due")).toBeVisible();
  await a!.getByLabel("Group by").selectOption("Workstream");
  await expect(a!.locator(".group h2")).toHaveText(["Web", "Not said"]);
  await expect
    .poll(() => page.evaluate(() => window.office.paths.ana))
    .toBe("by=field.stream");
});

test("whoever only reads moves nothing, and still sees the dates", async ({
  page,
}) => {
  const c = cards();
  const { ana: a } = await openOffice(
    page,
    board(Object.values(c), { canChange: false }),
    [{ id: "ana" }],
  );
  await expect(
    a!.getByText("You can look at this plan, not change it."),
  ).toBeVisible();
  await dragBy(page, hit(a!, "product pages"), 3);
  await expect(a!.locator(".selected").getByLabel("Due")).toBeDisabled();
  await expect(a!.getByRole("button", { name: "Add a card" })).toHaveCount(0);
  expect(await held(page, c.pages.id)).toEqual([
    day(-3),
    day(15),
    "ctoup_plan_task",
  ]);
});

for (const dark of [false, true])
  test(`has no fault for a screen reader, ${dark ? "dark" : "light"}`, async ({
    page,
  }, info) => {
    await page.setViewportSize({ width: 1200, height: 760 });
    const c = cards();
    const { ana: a } = await openOffice(
      page,
      board(Object.values(c)),
      [{ id: "ana", locale: dark ? "fr-FR" : "en-GB" }],
      { dark },
    );
    await hit(a!, "product pages").click();
    await expect(a!.locator(".selected")).toBeVisible();
    const found = await new AxeBuilder({ page: page as never }).analyze();
    expect(
      found.violations.filter((v) => v.nodes.some((n) => n.target.length > 1)),
    ).toEqual([]);
    await page.screenshot({ path: info.outputPath("plan.png") });
  });

test("draws 500 cards in less than a second", async ({ page }) => {
  const many = Array.from({ length: 500 }, (_, i) =>
    task(
      `Card number ${i}`,
      day((i % 60) - 10),
      day((i % 60) + (i % 9)),
      i % 2 ? ana : ben,
    ),
  );
  const { ana: a } = await openOffice(page, board(many), [{ id: "ana" }]);
  // Since the frame opened: its code, the board and the drawing.
  const drew = await a!.locator("body").evaluate(async () => {
    while (document.querySelectorAll(".hit").length < 500)
      await new Promise(requestAnimationFrame);
    await new Promise(requestAnimationFrame);
    return performance.now();
  });
  console.log(`500 cards: ${Math.round(drew)} ms`);
  expect(drew).toBeLessThan(1000);
});
