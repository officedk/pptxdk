import { documentCapabilities } from "./all.ts";
import { createCodegen, createImporter, createResolver } from "./stages.ts";

export const resolve = createResolver(documentCapabilities);
export const importPptx = createImporter(documentCapabilities);
export const codegen = createCodegen(documentCapabilities);
export { emit } from "#/emit/emit.ts";
