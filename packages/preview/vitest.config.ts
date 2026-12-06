import shared from "@pptxdk/tooling-config/vitest";
import { defineConfig } from "vitest/config";

export default defineConfig({
  ...shared,
  // The PNG codec unit resolves package-internal `#/*` modules and needs no build output.
  resolve: { conditions: ["source"] },
  ssr: { resolve: { conditions: ["source"] } },
});
