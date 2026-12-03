export * from "./document.ts";
export type {
  FontProvider,
  FontProviderResult,
} from "#/kernel/font-environment.ts";
export { documentCapabilities } from "./all.ts";
export { codegen, emit, importPptx, resolve } from "./default.ts";

export { createMorphScope } from "#/kernel/morph.ts";
export { arrowTypes } from "#/capabilities/shared/visual.ts";
export { boxCapability } from "#/capabilities/box/entry.ts";
export { chartCapability } from "#/capabilities/chart/entry.ts";
export { footerPlaceholderCapability } from "#/capabilities/footer-placeholder/entry.ts";
export { groupCapability } from "#/capabilities/group/entry.ts";
export { imageCapability } from "#/capabilities/image/entry.ts";
export { lineCapability } from "#/capabilities/line/entry.ts";
export { mastersCapability } from "#/capabilities/masters/entry.ts";
export { motionCapability } from "#/capabilities/motion/entry.ts";
export { commentCapability } from "#/capabilities/comment/entry.ts";
export { notesCapability } from "#/capabilities/notes/entry.ts";
export { placeholderCapability } from "#/capabilities/placeholder/entry.ts";
export { shapeCapability } from "#/capabilities/shape/entry.ts";
export { slideBackgroundCapability } from "#/capabilities/slide-background/entry.ts";
export { tableCapability } from "#/capabilities/table/entry.ts";
export { textCapability } from "#/capabilities/text/entry.ts";
export { transitionCapability } from "#/capabilities/transition/entry.ts";

export { videoCapability } from "#/capabilities/video/entry.ts";
export { audioCapability } from "#/capabilities/audio/entry.ts";
