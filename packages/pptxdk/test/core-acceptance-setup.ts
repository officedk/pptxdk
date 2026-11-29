import { spawnSync } from "node:child_process";
import { mkdir, symlink } from "node:fs/promises";
import { createRequire } from "node:module";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

import * as author from "@officedk/pptxdk/react";
import {
  setupAcceptanceAdapters,
  type SlideProps,
} from "@pptxdk/core/test/acceptance";
import { paint, validatePaintOptions } from "@pptxdk/preview";
import { paintSync } from "@pptxdk/preview/test/sync-stage";
import type { ReactNode } from "react";

const sdkRoot = fileURLToPath(new URL("../", import.meta.url));
const require = createRequire(import.meta.url);

async function prepareConsumerNodeModules(
  nodeModulesDir: string,
): Promise<void> {
  const prepare = async (name: string, path: string) => {
    const target = join(nodeModulesDir, name);
    await mkdir(dirname(target), { recursive: true });
    await symlink(path, target, "dir");
  };
  await prepare("@officedk/pptxdk", sdkRoot);
  for (const name of ["react", "@types/react", "@types/node"]) {
    await prepare(name, dirname(require.resolve(name + "/package.json")));
  }
}

setupAcceptanceAdapters({
  ...author,
  // Core fixtures deliberately supply invalid bindings in runtime rejection cases.
  Slide: author.Slide as (
    props: SlideProps & { readonly children?: ReactNode },
  ) => ReactNode,
  paint,
  paintSync,
  validatePaintOptions,
  prepareConsumerNodeModules,
  runSdkNode: (args) =>
    spawnSync(process.execPath, args, { cwd: sdkRoot, encoding: "utf8" }),
});
