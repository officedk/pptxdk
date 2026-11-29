import { audioCapability } from "#/capabilities/audio/entry.ts";
import { boxCapability } from "#/capabilities/box/box.ts";
import { chartCapability } from "#/capabilities/chart/chart.ts";
import { commentCapability } from "#/capabilities/comment/entry.ts";
import { footerPlaceholderCapability } from "#/capabilities/footer-placeholder/footer-placeholder.ts";
import { groupCapability } from "#/capabilities/group/group.ts";
import { imageCapability } from "#/capabilities/image/image.ts";
import { lineCapability } from "#/capabilities/line/line.ts";
import { mastersCapability } from "#/capabilities/masters/masters.ts";
import { motionCapability } from "#/capabilities/motion/motion.ts";
import { notesCapability } from "#/capabilities/notes/notes.ts";
import { placeholderCapability } from "#/capabilities/placeholder/placeholder.ts";
import { shapeCapability } from "#/capabilities/shape/shape.ts";
import { slideBackgroundCapability } from "#/capabilities/slide-background/slide-background.ts";
import { tableCapability } from "#/capabilities/table/table.ts";
import { textCapability } from "#/capabilities/text/text.ts";
import { transitionCapability } from "#/capabilities/transition/transition.ts";
import { videoCapability } from "#/capabilities/video/entry.ts";
import type { CapabilityModule } from "#/kernel/capability.ts";

const baselineCapabilities = [
  audioCapability,
  boxCapability,
  chartCapability,
  commentCapability,
  footerPlaceholderCapability,
  groupCapability,
  imageCapability,
  lineCapability,
  mastersCapability,
  motionCapability,
  notesCapability,
  placeholderCapability,
  shapeCapability,
  slideBackgroundCapability,
  tableCapability,
  textCapability,
  transitionCapability,
  videoCapability,
] as const satisfies readonly CapabilityModule[];

/** Baseline capabilities enabled by the public document build; factories never register capabilities. */
export const documentCapabilities: readonly [
  typeof audioCapability,
  typeof boxCapability,
  typeof chartCapability,
  typeof commentCapability,
  typeof footerPlaceholderCapability,
  typeof groupCapability,
  typeof imageCapability,
  typeof lineCapability,
  typeof mastersCapability,
  typeof motionCapability,
  typeof notesCapability,
  typeof placeholderCapability,
  typeof shapeCapability,
  typeof slideBackgroundCapability,
  typeof tableCapability,
  typeof textCapability,
  typeof transitionCapability,
  typeof videoCapability,
] = Object.freeze(baselineCapabilities);
