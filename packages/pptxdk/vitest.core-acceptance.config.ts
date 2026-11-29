import { fileURLToPath } from "node:url";

import { coreTestRoot, lightTestFiles } from "@pptxdk/core/test/acceptance";
import shared from "@pptxdk/tooling-config/vitest";
import { defineConfig } from "vitest/config";

const conditions = ["source", "pptxdk-acceptance"];

export default defineConfig({
  ...shared,
  root: coreTestRoot,
  resolve: { conditions },
  ssr: { resolve: { conditions, externalConditions: conditions } },
  test: {
    ...shared.test,
    include: ["src/**/test/**/*.test.{ts,tsx}", "test/**/*.test.{ts,tsx}"],
    exclude: ["**/node_modules/**", "**/dist/**", ...lightTestFiles],
    setupFiles: [
      fileURLToPath(
        new URL("./test/core-acceptance-setup.ts", import.meta.url),
      ),
    ],
    maxWorkers: 4,
    testTimeout: 15_000,
  },
});
