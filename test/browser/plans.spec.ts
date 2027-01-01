import AxeBuilder from "@axe-core/playwright";
import { expect, test, type FrameLocator } from "@playwright/test";
import { board, card, task } from "../board";
import { day, openOffice } from "./office";

const ana = { ownerId: "u-ana", ownerName: "Ana Lopez" };
const ben = { ownerId: "u-ben", ownerName: "Ben Okafor" };
const web = { tags: ["website-relaunch"] };
const fair = { tags: ["trade-fair"] };
const cards = () => [
  task("Set up the new site", day(-10), day(-2), { ...ana, ...web }),
  card({
    title: "Design approved",
    dueOn: day(22),
    type: "ctoup_plan_milestone",
    ...ana,
    ...web,
  }),
  card({
    title: "Site live",
    dueOn: day(50),
    type: "ctoup_plan_milestone",
    ...ben,
    ...web,
  }),
  task("Print the banners", day(3), day(12), {
    ...ben,
    tags: ["trade-fair", "website-relaunch"],
  }),
  card({
    title: "Stand booked",
    dueOn: day(8),
    type: "ctoup_plan_milestone",
    ...ben,
    ...fair,
  }),
  card({ title: "Order badges" }),
  card({ title: "Invite our clients in Lyon", dueOn: day(30), ...ana }),
  card({
    title: "Too many tags",
    tags: Array.from({ length: 20 }, (_, i) => `t${i}`),
  }),
];
const plan = (name: string, tag: string, more = {}) => ({
  type: "plan",
  name,
  tag,
  ...more,
});
const elements = () => ({
  p1: plan("Website relaunch", "website-relaunch"),
  p2: plan("Trade fair in Lyon", "trade-fair"),
  p3: plan("Last year", "last-year", { finishedAt: "2026-02-01" }),
});

test.use({ viewport: { width: 1200, height: 1400 } });

test("two people see the plans, one opens a plan, changes to another, and Back works", async ({
  page,
}) => {
  const { ana: a, ben: b } = await openOffice(
    page,
    board(cards()),
    [{ id: "ana" }, { id: "ben" }],
    { elements: elements() },
  );
  const row = a!.locator(".plans li").filter({ hasText: "Website relaunch" });
  await expect(row).toContainText("4 cards · 0 done");
  await expect(row).toContainText("1 late");
  await expect(row).toContainText(/Design approved, .+, in 22 days/);
  await expect(a!.locator(".plans li")).toHaveCount(2);
  await expect(a!.getByText("1 finished plan")).toBeVisible();

  await a!
    .getByRole("button", { name: "Website relaunch", exact: true })
    .click();
  await expect(a!.locator(".hit")).toHaveCount(4);
  await expect
    .poll(() => page.evaluate(() => window.office.paths.ana))
    .toBe("p1");
  await a!.getByRole("heading", { level: 1 }).getByRole("button").click();
  await a!.getByRole("menuitem", { name: "Trade fair in Lyon" }).click();
  await expect(a!.getByRole("heading", { level: 1 })).toContainText(
    "Trade fair in Lyon",
  );
  await expect(a!.locator(".hit")).toHaveCount(2);
  await page.evaluate(() => window.office.goTo("ana", "p1"));
  await expect(a!.locator(".hit")).toHaveCount(4);

  // What Ben does shows to Ana, and the plan he deletes is no longer hers.
  await b!
    .getByRole("button", { name: "Website relaunch", exact: true })
    .click();
  await b!.getByRole("button", { name: "More for this plan" }).click();
  await b!.getByRole("menuitem", { name: "Delete the plan" }).click();
  await expect(b!.getByText("Its 4 cards stay on the board.")).toBeVisible();
  await b!
    .getByRole("dialog")
    .getByRole("button", { name: "Delete the plan" })
    .click();
  await expect(a!.getByText("This plan is no longer there.")).toBeVisible();
  await b!.getByRole("button", { name: "Undo" }).click();
  await expect(a!.locator(".hit")).toHaveCount(4);
  expect(await page.evaluate(() => window.office.cards.size)).toBe(8);
});

test("a new plan, by keyboard alone: its tag is said, its cards get it, one that cannot is named", async ({
  page,
}) => {
  const { ana: a } = await openOffice(page, board(cards()), [{ id: "ana" }], {
    elements: elements(),
  });
  await a!.getByRole("button", { name: "New plan" }).focus();
  await page.keyboard.press("Enter");
  await expect(a!.getByRole("dialog", { name: "New plan" })).toBeVisible();
  await expect(a!.getByLabel("Name", { exact: true })).toBeFocused();
  await page.keyboard.press("Enter");
  await expect(a!.getByRole("alert")).toHaveText("Give the plan a name.");
  await page.keyboard.type("Spring news");
  await expect(a!.getByText("with the tag spring-news.")).toBeVisible();
  await a!.getByLabel("Find by word, tag or person").fill("order");
  await a!.getByLabel(/Order badges/).press("Space");
  await a!.getByLabel("Find by word, tag or person").fill("too many");
  await a!.getByLabel(/Too many tags/).press("Space");
  await a!.getByLabel("Name", { exact: true }).press("Enter");
  await expect(a!.getByRole("heading", { level: 1 })).toContainText(
    "Spring news",
  );
  await expect(
    a!.getByRole("status").filter({
      hasText: "Not added: “Too many tags” (it has 20 tags already)",
    }),
  ).toBeVisible();
  await expect(a!.locator(".loose button")).toHaveText(["Order badges"]);
  await expect
    .poll(() => page.evaluate(() => window.office.paths.ana))
    .toMatch(/^p[a-z0-9]+-[a-z0-9]{6}$/);
  // Escape leaves a dialog.
  await a!.getByRole("button", { name: "More for this plan" }).click();
  await a!.getByRole("menuitem", { name: "Rename" }).click();
  await page.keyboard.press("Escape");
  await expect(a!.getByRole("dialog")).toHaveCount(0);
});

test("a tag that cards have already: take them in, or use another", async ({
  page,
}) => {
  const { ana: a } = await openOffice(page, board(cards()), [{ id: "ana" }], {
    elements: {},
  });
  // No plan yet: the cards of the team are there at once.
  await expect(a!.locator(".hit")).toHaveCount(6);
  await a!.getByRole("button", { name: "New plan" }).click();
  await a!.getByLabel("Name", { exact: true }).fill("Trade fair");
  await expect(
    a!.getByText("2 cards already have the tag trade-fair."),
  ).toBeVisible();
  await expect(a!.getByText("with the tag trade-fair-2.")).toBeVisible();
  await a!.getByLabel("Take these 2 in").check();
  await a!.getByRole("button", { name: "Create with 2 cards" }).click();
  await expect(a!.locator(".hit")).toHaveCount(2);
  expect(
    await page.evaluate(() => Object.values(window.office.elements)),
  ).toMatchObject([{ name: "Trade fair", tag: "trade-fair" }]);
});

for (const [width, dark] of [
  [390, false],
  [390, true],
  [1200, false],
  [1200, true],
] as const)
  test(`has no fault for a screen reader, and nothing scrolls sideways, at ${width}px, ${dark ? "dark" : "light"}`, async ({
    page,
  }, info) => {
    await page.setViewportSize({ width, height: 800 });
    const { ana: a } = await openOffice(
      page,
      board(cards()),
      [{ id: "ana", locale: dark ? "fr-FR" : "en-GB" }],
      { dark, elements: elements() },
    );
    const check = async (name: string) => {
      expect(
        await a!.locator("html").evaluate((e) => e.scrollWidth - e.clientWidth),
      ).toBeLessThanOrEqual(0);
      await page.screenshot({ path: info.outputPath(`${name}.png`) });
      const found = await new AxeBuilder({ page: page as never }).analyze();
      expect(
        found.violations.filter((v) =>
          v.nodes.some((n) => n.target.length > 2),
        ),
      ).toEqual([]);
    };
    await expect(a!.locator(".plans li")).toHaveCount(2);
    await check("home");
    await a!.getByRole("button", { name: /New plan|Nouveau plan/ }).click();
    await a!
      .getByRole("dialog")
      .getByRole("textbox")
      .first()
      .fill("Trade fair");
    await check("new");
  });

/** What shows one card: the panel beside the timeline, or the sheet of a phone. */
const shown = (f: FrameLocator, title: string) =>
  f.locator("aside.selected, dialog").getByRole("heading", { name: title, exact: true });

for (const width of [1200, 390])
  test(`a card in one plan opens it, with that card, ${width}`, async ({
    page,
  }) => {
    await page.setViewportSize({ width, height: 844 });
    const all = cards();
    const site = all.find((c) => c.title === "Site live")!;
    const { ana } = await openOffice(
      page,
      board(all),
      [{ id: "ana", card: site }],
      { elements: elements() },
    );
    await expect(shown(ana!, "Site live")).toBeVisible();
    await expect(ana!.getByText("Website relaunch").first()).toBeVisible();
    await expect
      .poll(() => page.evaluate(() => window.office.calls.at(-1)))
      .toMatchObject({ method: "navigate", params: { replace: true } });
  });

for (const width of [1200, 390])
  test(`a card in two plans: one chooses; in none: one adds it, by the keyboard, ${width}`, async ({
    page,
  }) => {
    await page.setViewportSize({ width, height: 844 });
    const all = cards();
    const [banners, badges] = ["Print the banners", "Order badges"].map((t) =>
      all.find((c) => c.title === t)!,
    );
    const { ana } = await openOffice(
      page,
      board(all),
      [{ id: "ana", card: banners }],
      { elements: elements() },
    );
    const two = ana!.getByRole("dialog", {
      name: "“Print the banners” is in several plans",
    });
    await expect(two.getByRole("listitem")).toHaveText([
      "Trade fair in Lyon",
      "Website relaunch",
    ]);
    await two.getByRole("button", { name: "Trade fair in Lyon" }).focus();
    await page.keyboard.press("Enter");
    await expect(two).toHaveCount(0);
    await expect
      .poll(() => page.evaluate(() => window.office.paths.ana))
      .toBe("p2");

    await page.evaluate(
      ({ id, title }) => window.office.goTo("ana", "", { id, title }),
      badges!,
    );
    const none = ana!.getByRole("dialog", {
      name: "“Order badges” is in no plan",
    });
    await expect(none.getByRole("listitem")).toHaveCount(2);
    expect(
      (await new AxeBuilder({ page: page as never }).analyze()).violations.filter((v) =>
        v.nodes.some((n) => n.target.length > 2),
      ),
    ).toEqual([]);
    await none.getByRole("button", { name: "Trade fair in Lyon" }).focus();
    await page.keyboard.press("Enter");
    await expect
      .poll(() =>
        page.evaluate((id) => window.office.cards.get(id)!.tags, badges!.id),
      )
      .toEqual(["trade-fair"]);
    await expect(
      shown(ana!, "Order badges"),
    ).toBeVisible();
  });

test("who may only read is told that a card is in no plan, and is offered no change", async ({
  page,
}) => {
  const all = cards();
  const badges = all.find((c) => c.title === "Order badges")!;
  const { ana } = await openOffice(
    page,
    board(all, { canChange: false }),
    [{ id: "ana", card: badges }],
    { elements: elements() },
  );
  const none = ana!.getByRole("dialog", { name: /is in no plan/ });
  await expect(none.getByRole("listitem")).toHaveCount(0);
  await expect(none.getByRole("button", { name: "New plan" })).toHaveCount(0);
  await none.getByRole("button", { name: "Show it among every card" }).click();
  await expect(
    shown(ana!, "Order badges"),
  ).toBeVisible();
});
