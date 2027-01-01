/** The page's words, in the reader's language (English otherwise). */
const en = {
  cards: (n: number) => (n === 1 ? "1 card" : `${n} cards`),
  done: (n: number) => `${n} done`,
  late: (n: number) => `${n} late`,
  daysLate: (n: number) => (n === 1 ? "1 day late" : `${n} days late`),
  next: "Next:",
  on: "on",
  noMilestone: "No milestone to come",
  by: "Group by",
  person: "Person",
  tag: "Tag",
  type: "Type",
  show: "Show",
  weeks: "10 weeks",
  months: "5 months",
  today: "Today",
  toToday: "Go to today",
  add: "Add a card",
  newCard: "New card",
  none: {
    person: "Nobody yet",
    tag: "No tag",
    type: "No type",
    value: "Not said",
  },
  timeline: "Timeline",
  noDate: (n: number) => `No due date yet: ${n}`,
  noDateHint: "Drag one onto a day, or select it and type a date.",
  empty:
    "No card has a due date yet. Drag one from below onto a day, or select it and type a date.",
  noCard:
    "This team's board has no card yet. Add one, and it is on the board too.",
  readOnly: "You can look at this plan, not change it.",
  truncated:
    "This board has more than 5,000 cards. You see the 5,000 changed last.",
  loading: "Loading the cards…",
  failed: "The cards could not be read.",
  retry: "Try again",
  looks: { todo: "To do", doing: "In progress", done: "Done", late: "Late" },
  key: "What the colors say",
  card: "Card",
  start: "Start",
  due: "Due",
  open: "Open the card",
  close: "Close",
  selected: "Selected card",
  to: "to",
  startsAfter: (start: string, due: string) =>
    `It is drawn on its due date (${due}), because its start (${start}) is after it.`,
  backwards: "Starts after it is due",
  startTooLate: "The start would be after the due date. Nothing was changed.",
  becomes: "With a start, this card becomes a Task.",
  hint: "Left and Right move it by a day, with Shift only its due date. Up and Down go to the next card. Enter opens its dates.",
  hintRead: "Up and Down go to the next card. Enter opens its dates.",
  hintLoose: "Drag it onto a day, or press Enter to type a date.",
  moved: (title: string, dates: string) => `${title}: ${dates}`,
  nowTask: (title: string, dates: string) => `Now a Task. ${title}: ${dates}`,
  noDueDate: "no due date",
  undone: (title: string) => `${title} is as it was`,
  meanwhile: (title: string, dates: string) =>
    `Somebody changed “${title}” meanwhile: it is now ${dates}. Your change was not saved.`,
  when: { late: "Late", now: "Now", next: "Next", later: "Later" },
  wasDue: (day: string, late: string) => `Was due ${day}, ${late}`,
  dueOn: (day: string) => `Due ${day}`,
  until: (day: string) => `Until ${day}`,
  newDue: "New due date",
  quick: {
    tomorrow: (day: string) => `Tomorrow, ${day}`,
    monday: (day: string) => `Monday, ${day}`,
    week: (day: string) => `In a week, ${day}`,
  },
  otherDay: "Another day",
  chooseDay: "Choose a day",
  moveTo: (day: string) => `Move to ${day}`,
  clash: (who: string, title: string, day: string) =>
    `${who} starts “${title}” on ${day}, before this date.`,
  plans: "Plans",
  allPlans: "All plans",
  everyCard: "Every card",
  underWay: (n: number) =>
    n === 1 ? "1 plan under way" : `${n} plans under way`,
  finishedPlans: (n: number) =>
    n === 1 ? "1 finished plan" : `${n} finished plans`,
  newPlan: "New plan",
  otherPlan: "Choose another plan",
  morePlan: "More for this plan",
  noPlan:
    "Working on several projects? A plan is some of these cards, with a name.",
  planGone: "This plan is no longer there. Here are the others.",
  planEmpty: "This plan has no card yet. Add one, or pick some from the board.",
  cardInNone: (card: string) => `“${card}” is in no plan`,
  cardInSome: (card: string) => `“${card}” is in several plans`,
  toOne: "Add it to one of these:",
  whichPlan: "Which one do you want to see?",
  amongEvery: "Show it among every card",
  cardNotHere: (card: string) =>
    `“${card}” is not among the cards of this page. Open it from the board of its team.`,
  noDateYet: "No date yet",
  starts: (day: string) => `starts ${day}`,
  oneLate: "1 card is late",
  someLate: (n: number) => `${n} cards are late`,
  inPlan: (title: string, late: string, plan: string) =>
    `${title}, ${late}, in ${plan}`,
  name: "Name",
  startWith: "Start with",
  fromBoard: "Cards from our board",
  fromBoardHint: "Pick those that belong",
  fromNothing: "An empty plan",
  fromNothingHint: "Add cards as you go",
  find: "Find by word, tag or person",
  noneFound: "No card has these words.",
  noDue: "No date",
  moreCards: (n: number) => `${n} more: type a word to find them.`,
  tagSays: (tag: string) =>
    `The cards stay on your board, with the tag ${tag}. A card can be in several plans.`,
  tagUsed: (n: number, tag: string) =>
    n === 1
      ? `1 card already has the tag ${tag}.`
      : `${n} cards already have the tag ${tag}.`,
  takeIn: (n: number) => (n === 1 ? "Take it in" : `Take these ${n} in`),
  useOther: (tag: string) => `Use the tag ${tag}`,
  create: "Create an empty plan",
  createWith: (n: number) =>
    n === 1 ? "Create with 1 card" : `Create with ${n} cards`,
  cancel: "Cancel",
  nameNeeded: "Give the plan a name.",
  nameTooLong: (n: number, max: number) =>
    `The name has ${n} characters; the limit is ${max}. Shorten it.`,
  tooManyPlans: (max: number) =>
    `Your team has ${max} plans, the most it can have, finished ones included. Delete one first.`,
  tagTaken: (name: string, tag: string, first: string) =>
    `“${name}” was not kept: “${first}” was made a moment before, with the same tag, ${tag}. Use that one, or choose another name.`,
  notAdded: (cards: { title: string; why: string }[]) =>
    `Not added: ${cards.map((c) => `“${c.title}” (${c.why})`).join(", ")}`,
  tagKept: (cards: { title: string; why: string }[]) =>
    `The tag is still on ${cards.map((c) => `“${c.title}” (${c.why})`).join(", ")}`,
  tagsFull: (max: number) => `it has ${max} tags already`,
  pick: "Add cards from the board",
  addSome: (n: number) => (n === 1 ? "Add 1 card" : `Add ${n} cards`),
  rename: "Rename",
  renameHint: (tag: string) => `Its cards keep the tag ${tag}.`,
  save: "Save",
  finish: "Mark as finished",
  reopen: "Open again",
  finished: (name: string) => `${name} is finished`,
  reopened: (name: string) => `${name} is open again`,
  remove: "Delete the plan",
  removeAsk: (name: string) => `Delete “${name}”?`,
  removeSays: (n: number) =>
    n === 1
      ? "Its card stays on the board."
      : `Its ${n} cards stay on the board.`,
  removeTag: (tag: string) => `Take the tag ${tag} off them too`,
  deleted: (name: string) => `“${name}” is deleted.`,
  gone: "This card is no longer on the board.",
  view: "View",
  milestones: "Milestones",
  newStone: "New milestone",
  addStone: "Add a milestone",
  whatStone:
    "This plan has no milestone yet. A milestone is a day that counts, such as “Site live”, and the cards that must be done before it.",
  addBefore: (title: string) => `Add a card before ${title}`,
  doneOf: (n: number, all: number) => `${n} of ${all} done`,
  waitsOnNone: "Waits on no card yet",
  ready: "Ready: all it waits on is done.",
  markDone: "Mark it done",
  atRisk: (after: number, late: number) =>
    `At risk: ${[
      after && `${after} ${after === 1 ? "card is" : "cards are"} due after it`,
      late && `${late} ${late === 1 ? "card is" : "cards are"} late`,
    ]
      .filter(Boolean)
      .join(", ")}`,
  dueAfter: (day: string) => `Due ${day}, after the milestone`,
  inNone: "In no milestone yet",
  inNoneHint:
    "Drag one to a milestone, which then waits on it. No date changes.",
  inNoneTap:
    "Select ⋯ on a card to put it under a milestone, which then waits on it. No date changes.",
  unseen: "A card you cannot see",
  yourBoard: "Your private board",
  notDone: "Not done",
  tick: (title: string) => `Done: ${title}`,
  stonesOfCard: (title: string) => `Milestones that wait on ${title}`,
  whichWait: "Which milestones wait on it?",
  datesStay: "The dates of the card and of the milestone stay as they are.",
  waits: (stone: string, title: string) => `${stone} now waits on ${title}`,
  waitsNoMore: (stone: string, title: string) =>
    `${stone} no longer waits on ${title}`,
  waitsAlready: (stone: string, title: string) =>
    `${stone} already waits on ${title}`,
  isDone: (title: string) => `${title} is done`,
  toDoAgain: (title: string) => `${title} is to do again`,
};
const fr: typeof en = {
  cards: (n) => (n < 2 ? `${n} carte` : `${n} cartes`),
  done: (n) => (n < 2 ? `${n} terminée` : `${n} terminées`),
  late: (n) => `${n} en retard`,
  daysLate: (n) => (n === 1 ? "1 jour de retard" : `${n} jours de retard`),
  next: "À venir :",
  on: "le",
  noMilestone: "Aucun jalon à venir",
  by: "Grouper par",
  person: "Personne",
  tag: "Étiquette",
  type: "Type",
  show: "Afficher",
  weeks: "10 semaines",
  months: "5 mois",
  today: "Aujourd'hui",
  toToday: "Aller à aujourd'hui",
  add: "Ajouter une carte",
  newCard: "Nouvelle carte",
  none: {
    person: "Personne encore",
    tag: "Sans étiquette",
    type: "Sans type",
    value: "Non précisé",
  },
  timeline: "Frise",
  noDate: (n) => `Sans échéance : ${n}`,
  noDateHint:
    "Glissez-en une sur un jour, ou sélectionnez-la et saisissez une date.",
  empty:
    "Aucune carte n'a encore d'échéance. Glissez-en une sur un jour, ou sélectionnez-la et saisissez une date.",
  noCard:
    "Le tableau de cette équipe n'a pas encore de carte. Ajoutez-en une : elle sera aussi sur le tableau.",
  readOnly: "Vous pouvez voir ce plan, pas le modifier.",
  truncated:
    "Ce tableau a plus de 5 000 cartes. Vous voyez les 5 000 modifiées en dernier.",
  loading: "Chargement des cartes…",
  failed: "Les cartes n'ont pas pu être lues.",
  retry: "Réessayer",
  looks: {
    todo: "À faire",
    doing: "En cours",
    done: "Terminé",
    late: "En retard",
  },
  key: "Ce que disent les couleurs",
  card: "Carte",
  start: "Début",
  due: "Échéance",
  open: "Ouvrir la carte",
  close: "Fermer",
  selected: "Carte sélectionnée",
  to: "au",
  startsAfter: (start, due) =>
    `Elle est placée à son échéance (${due}), car son début (${start}) est après.`,
  backwards: "Début après l'échéance",
  startTooLate: "Le début serait après l'échéance. Rien n'a été modifié.",
  becomes: "Avec un début, cette carte devient une Tâche.",
  hint: "Gauche et Droite la déplacent d'un jour, avec Maj seulement son échéance. Haut et Bas vont à une autre carte. Entrée ouvre ses dates.",
  hintRead: "Haut et Bas vont à une autre carte. Entrée ouvre ses dates.",
  hintLoose:
    "Glissez-la sur un jour, ou appuyez sur Entrée pour saisir une date.",
  moved: (title, dates) => `${title} : ${dates}`,
  nowTask: (title, dates) => `C'est maintenant une Tâche. ${title} : ${dates}`,
  noDueDate: "sans échéance",
  undone: (title) => `${title} est comme avant`,
  meanwhile: (title, dates) =>
    `Quelqu'un a modifié « ${title} » entre-temps : ${dates} maintenant. Votre modification n'a pas été enregistrée.`,
  when: {
    late: "En retard",
    now: "Maintenant",
    next: "Ensuite",
    later: "Plus tard",
  },
  wasDue: (day, late) => `Échéance le ${day}, ${late}`,
  dueOn: (day) => `Échéance le ${day}`,
  until: (day) => `Jusqu'au ${day}`,
  newDue: "Nouvelle échéance",
  quick: {
    tomorrow: (day) => `Demain, ${day}`,
    monday: (day) => `Lundi, ${day}`,
    week: (day) => `Dans une semaine, ${day}`,
  },
  otherDay: "Un autre jour",
  chooseDay: "Choisissez un jour",
  moveTo: (day) => `Déplacer au ${day}`,
  clash: (who, title, day) =>
    `${who} commence « ${title} » le ${day}, avant cette date.`,
  plans: "Plans",
  allPlans: "Tous les plans",
  everyCard: "Toutes les cartes",
  underWay: (n) => (n < 2 ? `${n} plan en cours` : `${n} plans en cours`),
  finishedPlans: (n) => (n < 2 ? `${n} plan terminé` : `${n} plans terminés`),
  newPlan: "Nouveau plan",
  otherPlan: "Choisir un autre plan",
  morePlan: "Plus d'actions pour ce plan",
  noPlan:
    "Plusieurs projets en cours ? Un plan est une partie de ces cartes, avec un nom.",
  planGone: "Ce plan n'existe plus. Voici les autres.",
  planEmpty:
    "Ce plan n'a pas encore de carte. Ajoutez-en une, ou choisissez-en sur le tableau.",
  cardInNone: (card) => `« ${card} » n'est dans aucun plan`,
  cardInSome: (card) => `« ${card} » est dans plusieurs plans`,
  toOne: "Ajoutez-la à l'un d'eux :",
  whichPlan: "Lequel voulez-vous voir ?",
  amongEvery: "La voir parmi toutes les cartes",
  cardNotHere: (card) =>
    `« ${card} » n'est pas parmi les cartes de cette page. Ouvrez-la depuis le tableau de son équipe.`,
  noDateYet: "Pas encore de date",
  starts: (day) => `commence le ${day}`,
  oneLate: "1 carte est en retard",
  someLate: (n) => `${n} cartes sont en retard`,
  inPlan: (title, late, plan) => `${title}, ${late}, dans ${plan}`,
  name: "Nom",
  startWith: "Commencer avec",
  fromBoard: "Des cartes de notre tableau",
  fromBoardHint: "Choisissez celles qui en font partie",
  fromNothing: "Un plan vide",
  fromNothingHint: "Ajoutez des cartes au fur et à mesure",
  find: "Chercher par mot, étiquette ou personne",
  noneFound: "Aucune carte ne contient ces mots.",
  noDue: "Sans date",
  moreCards: (n) => `${n} de plus : saisissez un mot pour les trouver.`,
  tagSays: (tag) =>
    `Les cartes restent sur votre tableau, avec l'étiquette ${tag}. Une carte peut être dans plusieurs plans.`,
  tagUsed: (n, tag) =>
    n === 1
      ? `1 carte a déjà l'étiquette ${tag}.`
      : `${n} cartes ont déjà l'étiquette ${tag}.`,
  takeIn: (n) =>
    n === 1
      ? "La prendre dans le plan"
      : `Prendre ces ${n} cartes dans le plan`,
  useOther: (tag) => `Utiliser l'étiquette ${tag}`,
  create: "Créer un plan vide",
  createWith: (n) =>
    n === 1 ? "Créer avec 1 carte" : `Créer avec ${n} cartes`,
  cancel: "Annuler",
  nameNeeded: "Donnez un nom au plan.",
  nameTooLong: (n, max) =>
    `Le nom a ${n} caractères ; la limite est de ${max}. Raccourcissez-le.`,
  tooManyPlans: (max) =>
    `Votre équipe a ${max} plans, le maximum, plans terminés compris. Supprimez-en un d'abord.`,
  tagTaken: (name, tag, first) =>
    `« ${name} » n'a pas été gardé : « ${first} » a été créé juste avant, avec la même étiquette, ${tag}. Utilisez celui-ci, ou choisissez un autre nom.`,
  notAdded: (cards) =>
    `Pas ajouté : ${cards.map((c) => `« ${c.title} » (${c.why})`).join(", ")}`,
  tagKept: (cards) =>
    `L'étiquette est encore sur ${cards.map((c) => `« ${c.title} » (${c.why})`).join(", ")}`,
  tagsFull: (max) => `elle a déjà ${max} étiquettes`,
  pick: "Ajouter des cartes du tableau",
  addSome: (n) => (n === 1 ? "Ajouter 1 carte" : `Ajouter ${n} cartes`),
  rename: "Renommer",
  renameHint: (tag) => `Ses cartes gardent l'étiquette ${tag}.`,
  save: "Enregistrer",
  finish: "Marquer comme terminé",
  reopen: "Rouvrir",
  finished: (name) => `${name} est terminé`,
  reopened: (name) => `${name} est rouvert`,
  remove: "Supprimer le plan",
  removeAsk: (name) => `Supprimer « ${name} » ?`,
  removeSays: (n) =>
    n === 1
      ? "Sa carte reste sur le tableau."
      : `Ses ${n} cartes restent sur le tableau.`,
  removeTag: (tag) => `Retirer aussi l'étiquette ${tag} de ces cartes`,
  deleted: (name) => `« ${name} » est supprimé.`,
  gone: "Cette carte n'est plus sur le tableau.",
  view: "Vue",
  milestones: "Jalons",
  newStone: "Nouveau jalon",
  addStone: "Ajouter un jalon",
  whatStone:
    "Ce plan n'a pas encore de jalon. Un jalon est un jour qui compte, comme « Site en ligne », et les cartes à terminer avant.",
  addBefore: (title) => `Ajouter une carte avant ${title}`,
  doneOf: (n, all) => `${n} sur ${all} ${n < 2 ? "terminée" : "terminées"}`,
  waitsOnNone: "N'attend encore aucune carte",
  ready: "Prêt : tout ce qu'il attend est terminé.",
  markDone: "Le marquer comme terminé",
  atRisk: (after, late) =>
    `À risque : ${[
      after &&
        `${after} ${after === 1 ? "carte a une échéance" : "cartes ont une échéance"} après lui`,
      late && `${late} ${late === 1 ? "carte est" : "cartes sont"} en retard`,
    ]
      .filter(Boolean)
      .join(", ")}`,
  dueAfter: (day) => `Échéance le ${day}, après le jalon`,
  inNone: "Dans aucun jalon",
  inNoneHint:
    "Glissez-en une sur un jalon : il l'attend alors. Aucune date ne change.",
  inNoneTap:
    "Sélectionnez ⋯ sur une carte pour la mettre sous un jalon, qui l'attend alors. Aucune date ne change.",
  unseen: "Une carte que vous ne pouvez pas voir",
  yourBoard: "Votre tableau privé",
  notDone: "Pas terminée",
  tick: (title) => `Terminée : ${title}`,
  stonesOfCard: (title) => `Jalons qui attendent ${title}`,
  whichWait: "Quels jalons l'attendent ?",
  datesStay: "Les dates de la carte et du jalon ne changent pas.",
  waits: (stone, title) => `${stone} attend maintenant ${title}`,
  waitsNoMore: (stone, title) => `${stone} n'attend plus ${title}`,
  waitsAlready: (stone, title) => `${stone} attend déjà ${title}`,
  isDone: (title) => `${title} : terminée`,
  toDoAgain: (title) => `${title} : de nouveau à faire`,
};

export type Words = typeof en;
export const wordsFor = (locale: string): Words =>
  locale.toLowerCase().startsWith("fr") ? fr : en;
