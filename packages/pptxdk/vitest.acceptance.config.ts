import shared from "@pptxdk/tooling-config/vitest";
import { defineConfig } from "vitest/config";

export default defineConfig({
  ...shared,
  test: {
    ...shared.test,
    include: ["test/acceptance/**/*.test.{ts,tsx}"],
    maxWorkers: 4,
    testTimeout: 15_000,
  },
});
