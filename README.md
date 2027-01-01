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
| `page/src/*.vue` | The page, in Vue, on [`office-ext-sdk`](https://www.npmjs.com/package/office-ext-sdk) |
| `apps/ctoup_plan_timeline/index.html` | The page as Office takes it, which `npm run build` writes |
| `test/browser/` | Two people on one board, in Chromium and WebKit, with a page that stands for Office |

## Go to the plan from a card

1. On a card of the team, select **Show in the plan**.
   Check: Plan opens on the plan of the card, with the card open. Back returns to it.
2. It is in several plans? Choose one. In none? Choose the plan to add it to, or make a new one.

## Work on it

1. Run `make install`, then `make test`. `make` alone lists every command.
   Check: the tests pass, and `apps/ctoup_plan_timeline/index.html` is written.
2. Run `make test-browser`.
   Check: it says `passed` for both browsers.
3. Run `make dev OFFICE=<address>`, with the address of a test organization, and select **Allow** in the browser.
   Check: **Plan** is in the menu. Ctrl+C removes it.

> Note: Office's frame lets no `<form>` send, and Chrome says nothing: use buttons.

> Note: it needs `office-ext` 0.1.2 or later, for a page in `extension.json`.

> Note: to give the address once for all: `git config office.address <address>`. Without `make`, as on Windows, `package.json` has the same commands: `npm run dev`.

## Release a version

1. Raise `version` in `extension.json` and `package.json`.
2. Push. Check: **test** is green under **Actions**.
3. Run `make submit OFFICE=<address of your Office>`, and paste the provider's key, or have it in `OFFICE_PROVIDER_KEY`.
   Check: it prints `Submitted:`.

## License

AGPLv3: see [LICENSE](LICENSE). Copyright (C) 2026 CTO UP.
