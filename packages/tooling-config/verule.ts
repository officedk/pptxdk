import { defineConfig } from "@boringparts/verule";

import { coreBoundaries } from "./rules/core-boundaries.ts";
import { packageFsBoundary } from "./rules/package-fs-boundary.ts";

export default defineConfig({
  projects: [
    "tsconfig.json",
    "examples/aether-link/tsconfig.json",
    "examples/deepseek-systems/tsconfig.json",
    "packages/core/tsconfig.json",
    "packages/pptxdk/tsconfig.json",
    "packages/preview/tsconfig.json",
    "packages/react/tsconfig.json",
    "packages/tooling-config/tsconfig.json",
    "packages/validation/tsconfig.json",
  ],
  rules: [coreBoundaries, packageFsBoundary],
});
