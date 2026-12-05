import { defineConfig } from "@boringparts/verule";

import { capabilityEncapsulation } from "./rules/capability-encapsulation.ts";
import { coreBoundaries } from "./rules/core-boundaries.ts";
import { packageFsBoundary } from "./rules/package-fs-boundary.ts";
import { publicApiExports } from "./rules/public-api-exports.ts";
import { schemaShapeKeys } from "./rules/schema-shape-keys.ts";
import { testOutputExemptions } from "./rules/test-output-exemptions.ts";
import { createTestOutputExitRule } from "./rules/test-output-exit.ts";
import { testSeamExemptions } from "./rules/test-seam-exemptions.ts";
import { createTestSeamRule } from "./rules/test-seam.ts";

const testOutputExit = createTestOutputExitRule(testOutputExemptions);
const testSeam = createTestSeamRule(testSeamExemptions);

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
  rules: [
    capabilityEncapsulation,
    coreBoundaries,
    packageFsBoundary,
    publicApiExports,
    schemaShapeKeys,
    testOutputExit,
    testSeam,
  ],
});
