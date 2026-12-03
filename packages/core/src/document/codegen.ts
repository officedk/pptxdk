import { audioCodegen } from "#/capabilities/audio/audio-codegen.ts";
import { boxCodegen } from "#/capabilities/box/box-codegen.ts";
import { chartCodegen } from "#/capabilities/chart/chart-codegen.ts";
import { commentCodegen } from "#/capabilities/comment/comment-codegen.ts";
import { footerPlaceholderCodegen } from "#/capabilities/footer-placeholder/footer-placeholder-codegen.ts";
import { groupCodegen } from "#/capabilities/group/group-codegen.ts";
import { imageCodegen } from "#/capabilities/image/image-codegen.ts";
import { lineCodegen } from "#/capabilities/line/line-codegen.ts";
import { mastersCodegen } from "#/capabilities/masters/masters-codegen.ts";
import { motionCodegen } from "#/capabilities/motion/motion-codegen.ts";
import { notesCodegen } from "#/capabilities/notes/notes-codegen.ts";
import { placeholderCodegen } from "#/capabilities/placeholder/placeholder-codegen.ts";
import { shapeCodegen } from "#/capabilities/shape/shape-codegen.ts";
import {
  footerSlots,
  mastersSlots,
  motionSlots,
  backgroundSlots,
  transitionSlots,
} from "#/capabilities/shared/container-slots.ts";
import { slideBackgroundCodegen } from "#/capabilities/slide-background/slide-background-codegen.ts";
import { tableCodegen } from "#/capabilities/table/table-codegen.ts";
import { textCodegen } from "#/capabilities/text/text-codegen.ts";
import { transitionCodegen } from "#/capabilities/transition/transition-codegen.ts";
import { videoCodegen } from "#/capabilities/video/video-codegen.ts";
import { createCodegenFromModules } from "#/codegen/codegen.ts";
import type { CodegenContribution } from "#/kernel/codegen.ts";
import type { ContainerSlots } from "#/kernel/container-slots.ts";

import type { officialCapabilityNames } from "./stages.ts";

/** The synchronous default generator never needs resolver, importer, or rasterizer implementations. */
const officialCodegen = {
  audio: { codegen: audioCodegen },
  box: { codegen: boxCodegen },
  chart: { codegen: chartCodegen },
  comment: { codegen: commentCodegen },
  "footer-placeholder": { ...footerSlots, codegen: footerPlaceholderCodegen },
  group: { codegen: groupCodegen },
  image: { codegen: imageCodegen },
  line: { codegen: lineCodegen },
  masters: { ...mastersSlots, codegen: mastersCodegen },
  motion: { ...motionSlots, codegen: motionCodegen },
  notes: { codegen: notesCodegen },
  placeholder: { codegen: placeholderCodegen },
  shape: { codegen: shapeCodegen },
  "slide-background": { ...backgroundSlots, codegen: slideBackgroundCodegen },
  table: { codegen: tableCodegen },
  text: { codegen: textCodegen },
  transition: { ...transitionSlots, codegen: transitionCodegen },
  video: { codegen: videoCodegen },
} satisfies Record<
  (typeof officialCapabilityNames)[number],
  {
    readonly codegen: CodegenContribution;
    readonly containerSlots?: ContainerSlots;
  }
>;
/**
 * Synchronously generate a self-contained vanilla TypeScript or React TSX source project from an
 * in-memory editable document (`DeckContainer`). When embedded binary assets exist, emits raw asset
 * bytes alongside a sidecar `assets.ts` manifest whose loaders target `runtime` (`"node"` by default,
 * or `"web"` for top-level `await fetch`).
 */
export const codegen = createCodegenFromModules(Object.values(officialCodegen));
