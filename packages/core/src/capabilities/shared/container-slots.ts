import type { ContainerSlotDeclaration } from "#/kernel/container-slots.ts";

const background = ["background", "style.background"] as const;
export const backgroundSlots = {
  declaration: "slide-background",
  containerSlots: {
    master: background,
    layout: background,
    slide: background,
  },
} as const satisfies ContainerSlotDeclaration;

const transition = ["transition", "advanceAfter"] as const;
export const transitionSlots = {
  declaration: "transition",
  containerSlots: {
    master: transition,
    layout: transition,
    slide: transition,
  },
} as const satisfies ContainerSlotDeclaration;

const motion = ["motion"] as const;
export const motionSlots = {
  declaration: "motion",
  containerSlots: {
    master: motion,
    layout: motion,
    slide: motion,
  },
} as const satisfies ContainerSlotDeclaration;

const headerFooter = ["headerFooter"] as const;
export const mastersSlots = {
  declaration: "slide-masters",
  selectionName: "masters",
  containerSlots: {
    master: headerFooter,
    layout: headerFooter,
  },
} as const satisfies ContainerSlotDeclaration;

const footer = ["footerPlaceholders"] as const;
export const footerSlots = {
  declaration: "footer-placeholder",
  containerSlots: {
    deck: ["notesHeaderFooter", "handoutHeaderFooter"],
    master: footer,
    layout: footer,
    slide: ["footer", "dateTime", "slideNumber"],
  },
} as const satisfies ContainerSlotDeclaration;

export const officialContainerSlots = [
  backgroundSlots,
  transitionSlots,
  motionSlots,
  mastersSlots,
  footerSlots,
] as const;
