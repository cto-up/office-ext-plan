# Plan

An extension of Office: a team's cards on a timeline, moved by hand or by keyboard, and its milestones with the cards each waits on. A page and three types of card; no service, no database. The cards stay on the board, and Plan reads and changes them as the person who looks.

| File | Holds |
| --- | --- |
| `extension.json` | What the extension is: its page, the types *Task*, *Milestone* and *Risk*, the fields *Start* and *Impact* |
| `page/src/plan.ts` | What a card is on the timeline, and what a move changes. Plain functions |
| `page/src/cards.ts` | The cards, live, and how a change is saved and given back |
| `page/src/plans.ts`, `usePlans.ts` | Several plans: each a name and a tag, kept in the page's state |
| `page/src/milestones.ts`, `MileStones.vue` | What each milestone waits on, and whether it is at risk. Office keeps the links |
| `page/src/phone.ts` | The list a phone shows in place of the timeline |
| `page/src/*.vue` | The page, in Vue, on [`office-app-sdk`](https://www.npmjs.com/package/office-app-sdk) |
| `apps/ctoup_plan_timeline/` | The page as Office takes it: `manifest.json`, and `index.html`, which `npm run build` writes |
| `test/browser/` | Two people on one board, in Chromium and WebKit, with a page that stands for Office |

## Work on it

1. Run `npm install`, then `npm test`.
   Check: the tests pass, and `apps/ctoup_plan_timeline/index.html` is written.
2. Run `npm run test:browser`.
   Check: it says `passed` for both browsers.
3. Run `npm run dev`, give the address of a test organization, and select **Allow** in the browser.
   Check: **Plan** is in the menu. Ctrl+C removes it.

> Note: Office's frame lets no `<form>` send, and Chrome says nothing: use buttons.

> Note: it needs versions of `office-app-sdk` and `office-ext` after 0.1.0, for cards in a page. Until they are out, `package.json` takes both from a checkout of Office beside this folder, and GitHub runs the tests only when asked.

## Release a version

1. Raise `version` in `extension.json`, `apps/ctoup_plan_timeline/manifest.json` and `package.json`.
2. Push, then run **test** under **Actions**. Check: it is green.
3. Run `npm run submit`, with the provider's key in `OFFICE_PROVIDER_KEY`.
   Check: it prints `Submitted:`.

## License

AGPLv3: see [LICENSE](LICENSE). Copyright (C) 2026 CTO UP.
