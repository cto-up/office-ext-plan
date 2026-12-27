import AxeBuilder from "@axe-core/playwright";
import {
  expect,
  test,
  type FrameLocator,
  type Locator,
  type Page,
} from "@playwright/test";
import type { AppCard } from "office-ext-sdk";
import { board, card, task } from "../board";
import { day, openOffice } from "./office";

const ana = { ownerId: "u-ana", ownerName: "Ana Lopez" };
const ben = { ownerId: "u-ben", ownerName: "Ben Okafor" };
const web = { tags: ["web"] };
const on = (...cards: AppCard[]) => ({
  waitsOn: cards.map(({ id }) => ({ id })) as AppCard["waitsOn"],
});
const stone = (title: string, dueOn: string | null, waits: AppCard[]) =>
  card({
    title,
    dueOn,
    type: "ctoup_plan_milestone",
    ...web,
    ...ana,
    ...on(...waits),
  });
function cards() {
  const site = task("Set up the new site", day(-10), day(-2), {
    ...ben,
    ...web,
  });
  const pages = card({
    title: "Write the pages",
    dueOn: day(15),
    ...ana,
    ...web,
  });
  const talks = card({
    title: "Interview customers",
    dueOn: day(-3),
    status: "DONE",
    columnId: "done",
    ...web,
  });
  const cookie = card({ title: "Cookie notice", ...web });
  const keys = {
    ...card({ title: "Keys of the server", dueOn: day(3) }),
    team: "Platform",
  };
  return {
    site,
    pages,
    talks,
    cookie,
    keys,
    approved: stone("Design approved", day(22), [site, pages, talks, keys]),
    live: stone("Site live", day(54), [talks]),
    party: stone("Party", null, []),
  };
}
const elements = {
  p1: { type: "plan", name: "Website relaunch", tag: "web" },
};
const start = (
  page: Page,
  c: ReturnType<typeof cards>,
  people: { id: string; locale?: string }[],
  o: { hidden?: Record<string, string[]>; dark?: boolean } = {},
) => {
  const { keys, ...mine } = c;
  return openOffice(
    page,
    board(Object.values(mine)),
    people.map((p) => ({ path: "p1/milestones", ...p })),
    { elements, elsewhere: [keys], ...o },
  );
};
const column = (f: FrameLocator, name: string) =>
  f.getByRole("region", { name, exact: true });
const titles = (at: Locator) => at.locator("li strong").allInnerTexts();
const said = (f: FrameLocator, text: string | RegExp) =>
  f.getByRole("status").filter({ hasText: text });

test.describe("on a wide screen", () => {
  test.use({ viewport: { width: 1280, height: 1500 } });

  test("each milestone says what it waits on, by date, to two people at once", async ({
    page,
  }) => {
    const c = cards();
    const { ana: a, ben: b } = await start(
      page,
      c,
      [{ id: "ana" }, { id: "ben" }],
      { hidden: { ben: [c.keys.id] } },
    );
    await expect(a!.locator(".column h2")).toHaveText([
      "Design approved",
      "Site live",
      "Party",
    ]);
    const approved = column(a!, "Design approved");
    await expect(approved).toContainText("1 of 4 done");
    await expect(approved).toContainText("At risk: 1 card is late");
    expect((await titles(approved)).map((t) => t.trim())).toEqual([
      "Set up the new site",
      "Keys of the server",
      "Write the pages",
      "Interview customers",
    ]);
    await expect(approved).toContainText("Platform");
    await expect(column(b!, "Design approved")).toContainText(
      "A card you cannot see",
    );
    await expect(column(b!, "Design approved")).toContainText("1 of 4 done");
    await expect(b!.getByText("Keys of the server")).toHaveCount(0);
    await expect(column(a!, "Party")).toContainText("No date yet");
    await expect(column(a!, "Site live")).toContainText("Ready");
    expect(await titles(column(a!, "In no milestone yet"))).toEqual([
      "Cookie notice",
    ]);

    // Moved on the board, by somebody else.
    await page.evaluate(
      ([id, due]) => window.office.change(id!, { dueOn: due }),
      [c.pages.id, day(25)],
    );
    for (const f of [a!, b!])
      await expect(column(f, "Design approved")).toContainText(
        "At risk: 1 card is due after it, 1 card is late",
      );
  });

  test("a card dragged to a milestone is under it, for both, with Undo", async ({
    page,
  }) => {
    const c = cards();
    const { ana: a, ben: b } = await start(page, c, [
      { id: "ana" },
      { id: "ben" },
    ]);
    const live = column(a!, "Site live");
    const drag = async (title: string, to: Locator) => {
      const from = (await a!
        .getByRole("button", { name: title })
        .first()
        .boundingBox())!;
      const at = (await to.boundingBox())!;
      await page.mouse.move(from.x + 20, from.y + 10);
      await page.mouse.down();
      await page.mouse.move(from.x + 60, from.y + 30);
      await page.mouse.move(at.x + at.width / 2, at.y + 80);
      await expect(to).toHaveClass(/target/);
      await page.mouse.up();
    };
    await drag("Cookie notice", live);
    await expect(
      said(a!, "Site live now waits on Cookie notice"),
    ).toBeVisible();
    await expect(column(b!, "Site live")).toContainText("Cookie notice");
    await expect(column(b!, "In no milestone yet")).toHaveCount(0);
    await a!.getByRole("button", { name: "Undo" }).click();
    await expect(column(b!, "In no milestone yet")).toContainText("Cookie");

    // From one milestone to another: it is under both, and no date moved.
    await drag("Write the pages", live);
    await expect(live).toContainText("Write the pages");
    await expect(column(a!, "Design approved")).toContainText(
      "Write the pages",
    );
    expect(
      await page.evaluate(
        (id) => window.office.cards.get(id)!.dueOn,
        c.pages.id,
      ),
    ).toBe(day(15));
    await expect(a!.locator(".ghost")).toHaveCount(0);
    expect(
      await page.evaluate(
        () => window.office.calls.filter((x) => x.method === "openCard").length,
      ),
    ).toBe(0);
  });

  test("the keyboard alone does all of it", async ({ page }) => {
    const c = cards();
    const { ana: a } = await start(page, c, [{ id: "ana" }]);
    const menu = a!.getByRole("button", {
      name: "Milestones that wait on Cookie notice",
    });
    await menu.focus();
    await page.keyboard.press("Enter");
    const sheet = a!.getByRole("dialog", { name: "Cookie notice" });
    const pick = sheet.getByRole("button", { name: /Site live/ });
    await expect(pick).toHaveAttribute("aria-pressed", "false");
    await pick.focus();
    await page.keyboard.press("Enter");
    await expect(sheet).toHaveCount(0);
    const live = column(a!, "Site live");
    await expect(live).toContainText("1 of 2 done");

    await live
      .getByRole("button", { name: "Milestones that wait on Cookie notice" })
      .focus();
    await page.keyboard.press("Enter");
    await expect(pick).toHaveAttribute("aria-pressed", "true");
    await pick.focus();
    await page.keyboard.press("Enter");
    await expect(live).toContainText("1 of 1 done");

    // Done in one place is done in both; the milestone is a person's to close.
    const tick = column(a!, "Design approved").getByRole("checkbox", {
      name: "Done: Interview customers",
    });
    await tick.focus();
    await page.keyboard.press("Space");
    await expect(live).toContainText("0 of 1 done");
    await tick.press("Space");
    await live.getByRole("button", { name: "Mark it done" }).press("Enter");
    await expect(said(a!, "Site live is done")).toBeVisible();
    await live.locator("summary").press("Enter");
    await expect(live.getByText("Interview customers")).toBeVisible();
    await a!.getByRole("button", { name: /^Write the pages/ }).press("Enter");
    await expect
      .poll(() => page.evaluate(() => window.office.calls.at(-1)))
      .toMatchObject({ method: "openCard", params: { id: c.pages.id } });
  });

  test("a new card before a milestone is one it waits on", async ({ page }) => {
    const c = cards();
    const { ana: a } = await start(page, c, [{ id: "ana" }]);
    await a!
      .getByRole("button", { name: "Add a card before Site live" })
      .click();
    await expect(said(a!, "Site live now waits on New card")).toBeVisible();
    await expect(column(a!, "Site live")).toContainText("1 of 2 done");
    expect(
      await page.evaluate(
        () =>
          window.office.calls.find((x) => x.method === "action")!.params.args,
      ),
    ).toEqual({
      cards: [{ title: "New card", dueOn: day(54), tags: ["web"] }],
    });
  });

  test("a plan without a milestone says what one is; the view is in the address", async ({
    page,
  }) => {
    const { ana: a } = await openOffice(
      page,
      board([card({ title: "Cookie notice", ...web })]),
      [{ id: "ana", path: "p1" }],
      { elements },
    );
    await a!.getByRole("button", { name: "Milestones", exact: true }).click();
    await expect(
      a!.getByText("A milestone is a day that counts"),
    ).toBeVisible();
    expect(await page.evaluate(() => window.office.paths.ana)).toBe(
      "p1/milestones",
    );
    await a!.getByRole("button", { name: "Add a milestone" }).click();
    await expect(column(a!, "New milestone")).toContainText(
      "Waits on no card yet",
    );
  });

  test("draws 500 cards and 20 milestones in less than a second", async ({
    page,
  }) => {
    const many = Array.from({ length: 500 }, (_, i) =>
      card({
        title: `Card number ${i}`,
        dueOn: day((i % 60) - 10),
        ...(i % 2 ? ana : ben),
        ...web,
      }),
    );
    const stones = Array.from({ length: 20 }, (_, i) =>
      stone(`Milestone ${i}`, day(i * 5), many.slice(i * 20, i * 20 + 20)),
    );
    const { ana: a } = await openOffice(
      page,
      board([...stones, ...many]),
      [{ id: "ana", path: "p1/milestones" }],
      { elements },
    );
    const drew = await a!.locator("body").evaluate(async () => {
      while (document.querySelectorAll(".stone-card").length < 500)
        await new Promise(requestAnimationFrame);
      await new Promise(requestAnimationFrame);
      return performance.now();
    });
    console.log(`500 cards, 20 milestones: ${Math.round(drew)} ms`);
    expect(drew).toBeLessThan(1000);
  });
});

for (const [width, dark] of [
  [1280, false],
  [1280, true],
  [390, false],
  [390, true],
] as const)
  test(`has no fault for a screen reader, ${width} ${dark ? "dark" : "light"}`, async ({
    page,
  }, info) => {
    await page.setViewportSize({ width, height: 844 });
    const c = cards();
    const { ana: a } = await start(
      page,
      c,
      [{ id: "ana", locale: dark ? "fr-FR" : "en-GB" }],
      { dark, hidden: { ana: [c.keys.id] } },
    );
    await expect(a!.locator(".stone-card").first()).toBeVisible();
    const found = await new AxeBuilder({ page: page as never }).analyze();
    expect(
      found.violations.filter((v) => v.nodes.some((n) => n.target.length > 1)),
    ).toEqual([]);
    expect(
      await a!.locator("html").evaluate((e) => e.scrollWidth - e.clientWidth),
    ).toBe(0);
    await page.screenshot({ path: info.outputPath("milestones.png") });
    if (width > 400) return;
    await a!.locator("main").evaluate((m) => m.scrollIntoView(false));
    await page.screenshot({ path: info.outputPath("end.png") });
    await a!.locator(".outside .icon").click();
    await page.screenshot({ path: info.outputPath("sheet.png") });
  });

test.describe("on a phone", () => {
  test.use({ viewport: { width: 390, height: 844 }, hasTouch: true });
  test("a card goes under a milestone, and out, without dragging", async ({
    page,
  }) => {
    const c = cards();
    const { ben: f } = await start(page, c, [{ id: "ben" }]);
    await f!
      .getByRole("button", { name: "Milestones that wait on Cookie notice" })
      .tap();
    await f!
      .getByRole("dialog")
      .getByRole("button", { name: /Design approved/ })
      .tap();
    const approved = column(f!, "Design approved");
    await expect(approved).toContainText("1 of 5 done");
    await f!.getByRole("button", { name: "Undo" }).tap();
    await expect(approved).toContainText("1 of 4 done");
  });
});
