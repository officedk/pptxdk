import { execSync } from "node:child_process";
import { resolve } from "node:path";

import {
  emitHandbookTextArtifacts,
  prepareHandbook,
} from "./prepare-handbook.ts";

const packageRoot = resolve(import.meta.dirname, "..");
const distDir = resolve(packageRoot, "handbook/.build/dist");

const prepared = await prepareHandbook({
  clean: true,
  workspaceRoot: resolve(packageRoot, "../.."),
});
execSync("pnpm exec vitepress build handbook", {
  cwd: packageRoot,
  stdio: "inherit",
});
await emitHandbookTextArtifacts({ prepared, distDir });
