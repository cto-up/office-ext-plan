import type { AppBoard, AppCard } from "office-app-sdk";

const uuid = (n: number) =>
  `00000000-0000-4000-8000-${String(n).padStart(12, "0")}`;

let count = 0;
export function card(over: Partial<AppCard> & { id?: string } = {}): AppCard {
  return {
    id: uuid(++count),
    title: `Card ${count}`,
    ownerId: null,
    ownerName: null,
    status: "TODO",
    columnId: "todo",
    dueOn: null,
    tags: [],
    type: null,
    fields: {},
    version: 1,
    doneAt: null,
    waitsOn: [],
    neededBy: [],
    ...over,
  };
}

export const board = (
  cards: AppCard[],
  over: Partial<AppBoard> = {},
): AppBoard => ({
  columns: [
    { id: "todo", name: "To do", kind: "TODO", position: 1 },
    { id: "doing", name: "In progress", kind: "IN_PROGRESS", position: 2 },
    { id: "done", name: "Done", kind: "DONE", position: 3 },
  ],
  people: [],
  types: [
    { key: "bug", label: "Bug", icon: "x", fields: [] },
    {
      key: "ctoup_plan_task",
      label: "Task",
      icon: "list-checks",
      fields: ["ctoup_plan_start"],
    },
    {
      key: "ctoup_plan_milestone",
      label: "Milestone",
      icon: "star",
      fields: [],
    },
    {
      key: "ctoup_plan_risk",
      label: "Risk",
      icon: "scale",
      fields: ["ctoup_plan_impact"],
    },
  ],
  fields: [
    { key: "ctoup_plan_start", label: "Start", kind: "date", choices: [] },
    {
      key: "ctoup_plan_impact",
      label: "Impact",
      kind: "choice",
      choices: [{ key: "low", label: "Low" }],
    },
    {
      key: "stream",
      label: "Workstream",
      kind: "choice",
      choices: [
        { key: "web", label: "Web" },
        { key: "ads", label: "Ads" },
      ],
    },
  ],
  cards,
  canChange: true,
  truncated: false,
  ...over,
});

export const task = (
  title: string,
  start: string,
  dueOn: string,
  over: Partial<AppCard> = {},
) =>
  card({
    title,
    dueOn,
    type: "ctoup_plan_task",
    fields: { ctoup_plan_start: start },
    ...over,
  });
