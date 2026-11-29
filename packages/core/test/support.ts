import { fileURLToPath } from "node:url";

export { setupAcceptanceAdapters, type SlideProps } from "./adapters.ts";
export { lightTestFiles } from "./test-files.ts";
export const coreTestRoot = fileURLToPath(new URL("../", import.meta.url));
