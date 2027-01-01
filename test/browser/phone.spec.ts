import AxeBuilder from "@axe-core/playwright";
import { expect, test } from "@playwright/test";
import { board, card, task } from "../board";
import { day, openOffice } from "./office";

// On a Monday, the day in a week is offered once, as Monday.
const IN_A_WEEK = /^(In a week|Monday|Dans une semaine|Lundi),/;

const eli = { ownerId: "u-eli", ownerName: "Eli King" };
const web = { tags: ["web"] };
const cards = () => ({
  late: task("Set up the new site", day(-10), day(-2), { ...eli, ...web }),
  next: task("Build the page templates", day(1), day(40), { ...eli, ...web }),
  approved: card({
    title: "Design approved",
    dueOn: day(22),
    type: "ctoup_plan_milestone",
    ...web,
  }),
  live: card({
    title: "Site live",
    dueOn: day(80),
    type: "ctoup_plan_milestone",
    ...web,
  }),
  bug: card({ title: "Links break", type: "bug", ...web }),
  fair: card({
    title: "Stand booked",
    dueOn: day(-4),
    type: "ctoup_plan_milestone",
    tags: ["fair"],
  }),
});
const elements = {
  p1: { type: "plan", name: "Website relaunch", tag: "web" },
  p2: { type: "plan", name: "Trade fair in Lyon", tag: "fair" },
};

test.use({ viewport: { width: 390, height: 844 }, hasTouch: true });

test("a late card goes to a new day in two taps, with what it runs into, and Undo", async ({
  page,
}) => {
  const c = cards();
  const { ben: f } = await openOffice(
    page,
    board(Object.values(c)),
    [{ id: "ben", path: "p1" }],
    { elements },
  );
  await expect(f!.locator(".when h2").first()).toHaveText("Late");
  await expect(f!.locator(".when h2").last()).toHaveText("No date yet");
  await f!.getByRole("button", { name: /Set up the new site/ }).tap();
  const sheet = f!.getByRole("dialog", { name: "Set up the new site" });
  await expect(sheet).toContainText("2 days late");
  await expect(
    sheet.getByRole("button", { name: "Choose a day" }),
  ).toBeDisabled();
  await sheet.getByRole("button", { name: IN_A_WEEK }).last().tap();
  await expect(sheet.getByRole("status")).toContainText(
    "Eli King starts “Build the page templates” on",
  );
  await sheet.getByRole("button", { name: /^Move to/ }).tap();
  const due = () =>
    page.evaluate((id) => window.office.cards.get(id)!.dueOn, c.late.id);
  await expect.poll(due).toBe(day(7));
  await expect(f!.getByRole("dialog")).toHaveCount(0);
  await f!.getByRole("button", { name: "Undo" }).tap();
  await expect.poll(due).toBe(day(-2));
});

test("the plan's name opens the plans, each with what is late in it", async ({
  page,
}) => {
  const { ben: f } = await openOffice(
    page,
    board(Object.values(cards())),
    [{ id: "ben", path: "p1" }],
    { elements },
  );
  await f!.getByRole("button", { name: "Website relaunch" }).tap();
  const sheet = f!.getByRole("dialog", { name: "Plans" });
  await expect(
    sheet.getByRole("button", { name: /Trade fair in Lyon.*1 late/ }),
  ).toBeVisible();
  await sheet.getByRole("button", { name: /Trade fair/ }).tap();
  await expect(f!.getByRole("heading", { level: 1 })).toContainText(
    "Trade fair in Lyon",
  );
  await expect(f!.locator(".when li")).toHaveCount(1);
});

test("whoever may not change the board sees the card, without days to pick", async ({
  page,
}) => {
  const c = cards();
  const { ben: f } = await openOffice(
    page,
    board(Object.values(c), { canChange: false }),
    [{ id: "ben", path: "p1" }],
    { elements },
  );
  await f!.getByRole("button", { name: /Set up the new site/ }).tap();
  const sheet = f!.getByRole("dialog");
  await expect(sheet.getByRole("button")).toHaveText(["", "Open the card"]);
  await sheet.getByRole("button", { name: "Open the card" }).tap();
  await expect
    .poll(() => page.evaluate(() => window.office.calls.at(-1)))
    .toMatchObject({ method: "openCard", params: { id: c.late.id } });
});

for (const dark of [false, true])
  test(`every target is 44 px, nothing scrolls sideways, and the keyboard closes a sheet, ${dark ? "dark" : "light"}`, async ({
    page,
  }, info) => {
    const { ben: f } = await openOffice(
      page,
      board(Object.values(cards())),
      [{ id: "ben", path: "p1", locale: dark ? "fr-FR" : "en-GB" }],
      { dark, elements },
    );
    const check = async (name: string) => {
      await page.screenshot({ path: info.outputPath(`${name}.png`) });
      const small = await f!.locator("body").evaluate(() => {
        const root = document.querySelector("dialog") ?? document;
        return [
          ...root.querySelectorAll<HTMLElement>(
            "button, select, input, office-button, office-menu",
          ),
        ]
          .filter((e) => e.offsetParent !== null || e.closest("dialog"))
          .map((e) => ({ e, r: e.getBoundingClientRect() }))
          .filter(({ r }) => r.width > 0 && (r.width < 43.5 || r.height < 43.5))
          .map(
            ({ e, r }) => `${e.outerHTML.slice(0, 80)} ${r.width}x${r.height}`,
          );
      });
      expect(small).toEqual([]);
      expect(
        await f!.locator("html").evaluate((e) => e.scrollWidth - e.clientWidth),
      ).toBeLessThanOrEqual(0);
      const found = await new AxeBuilder({ page: page as never }).analyze();
      expect(
        found.violations.filter((v) =>
          v.nodes.some((n) => n.target.length > 2),
        ),
      ).toEqual([]);
    };
    const late = f!.getByRole("button", { name: /Set up the new site/ });
    await expect(late).toBeVisible();
    await check("list");
    await late.focus();
    await page.keyboard.press("Enter");
    await f!
      .getByRole("dialog")
      .getByRole("button", { name: IN_A_WEEK })
      .last()
      .press("Enter");
    await check("sheet");
    await page.keyboard.press("Escape");
    await expect(f!.getByRole("dialog")).toHaveCount(0);
    await expect(late).toBeFocused();
    await f!.getByRole("button", { name: "Website relaunch" }).press("Enter");
    await check("plans");
  });
