import shared from "@pptxdk/tooling-config/vitest";
import { defineConfig } from "vitest/config";

import { lightTestFiles } from "./test/test-files.ts";

export default defineConfig({
  ...shared,
  test: {
    ...shared.test,
    include: [...lightTestFiles],
    maxWorkers: 4,
  },
});
