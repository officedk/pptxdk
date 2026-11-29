import type { ContainerSlots } from "#/kernel/container-slots.ts";

const background = ["background", "style.background"] as const;
export const backgroundSlots = {
  master: background,
  layout: background,
  slide: background,
} as const satisfies ContainerSlots;

const transition = ["transition", "advanceAfter"] as const;
export const transitionSlots = {
  master: transition,
  layout: transition,
  slide: transition,
} as const satisfies ContainerSlots;

const motion = ["motion"] as const;
export const motionSlots = {
  master: motion,
  layout: motion,
  slide: motion,
} as const satisfies ContainerSlots;

const headerFooter = ["headerFooter"] as const;
export const mastersSlots = {
  master: headerFooter,
  layout: headerFooter,
} as const satisfies ContainerSlots;

const footer = ["footerPlaceholders"] as const;
export const footerSlots = {
  master: footer,
  layout: footer,
  slide: ["footer", "dateTime", "slideNumber"],
} as const satisfies ContainerSlots;

export const officialContainerSlots = [
  backgroundSlots,
  transitionSlots,
  motionSlots,
  mastersSlots,
  footerSlots,
] as const;
