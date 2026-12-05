import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdir, mkdtemp, rm, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

import type { CodegenResult, CodegenRuntime } from "@officedk/pptxdk";

const packageRoot = fileURLToPath(new URL("../../", import.meta.url));
const tscBin = join(packageRoot, "node_modules/.bin/tsc");

export type GeneratedSourceTypecheckCase = {
  readonly label: string;
  readonly result: CodegenResult;
};

/** Writes all relative-path entries of a `CodegenResult` into `targetDir`. */
export async function writeCodegenFiles(
  targetDir: string,
  files: CodegenResult["files"],
): Promise<void> {
  for (const [relPath, content] of Object.entries(files)) {
    const absPath = join(targetDir, relPath);
    await mkdir(dirname(absPath), { recursive: true });
    await writeFile(absPath, content);
  }
}

async function linkConsumerNodeModules(
  nodeModulesDir: string,
  options: {
    readonly includeTypes: boolean;
    readonly includeNodeTypes: boolean;
  },
): Promise<void> {
  await mkdir(join(nodeModulesDir, "@officedk"), { recursive: true });
  await symlink(packageRoot, join(nodeModulesDir, "@officedk/pptxdk"), "dir");
  await symlink(
    join(packageRoot, "node_modules/react"),
    join(nodeModulesDir, "react"),
    "dir",
  );
  if (options.includeTypes) {
    await mkdir(join(nodeModulesDir, "@types"), { recursive: true });
    await symlink(
      join(packageRoot, "node_modules/@types/react"),
      join(nodeModulesDir, "@types/react"),
      "dir",
    );
    if (options.includeNodeTypes) {
      await symlink(
        join(packageRoot, "node_modules/@types/node"),
        join(nodeModulesDir, "@types/node"),
        "dir",
      );
    }
  }
}

function createConsumerTsconfig(runtime: CodegenRuntime): string {
  const runtimeOptions =
    runtime === "web"
      ? {
          lib: ["es2024", "dom"],
          types: [] as string[],
          module: "esnext",
          moduleResolution: "bundler",
        }
      : {
          module: "nodenext",
          moduleResolution: "nodenext",
          types: ["node"],
        };
  return JSON.stringify({
    compilerOptions: {
      target: "es2024",
      ...runtimeOptions,
      allowImportingTsExtensions: true,
      jsx: "react-jsx",
      jsxImportSource: "react",
      strict: true,
      noEmit: true,
      skipLibCheck: false,
    },
    include: ["cases/**/*.ts", "cases/**/*.tsx"],
  });
}

/**
 * Batch-checks generated `vanilla` (`deck.ts`) and `react` (`deck.tsx`) outputs in a single
 * isolated consumer directory against published SDK types with strict `tsc --noEmit`.
 */
export async function verifyGeneratedSourcesTypecheck(
  cases: readonly GeneratedSourceTypecheckCase[],
  options: { readonly runtime?: CodegenRuntime | undefined } = {},
): Promise<void> {
  if (cases.length === 0) return;

  const runtime = options.runtime ?? "node";
  const dir = await mkdtemp(join(tmpdir(), "pptxdk-codegen-tsc-"));
  try {
    await writeFile(
      join(dir, "package.json"),
      JSON.stringify({ type: "module" }),
    );
    await linkConsumerNodeModules(join(dir, "node_modules"), {
      includeTypes: true,
      includeNodeTypes: runtime === "node",
    });
    const caseManifest: string[] = [];

    for (const [index, item] of cases.entries()) {
      const caseDir = join(dir, "cases", `case-${index}`);
      await writeCodegenFiles(caseDir, item.result.files);
      caseManifest.push(`case-${index}: ${item.label} (${item.result.entry})`);
    }

    await writeFile(
      join(dir, "tsconfig.json"),
      createConsumerTsconfig(runtime),
    );

    const tscResult = spawnSync(
      tscBin,
      ["-p", "tsconfig.json", "--pretty", "false"],
      {
        cwd: dir,
        encoding: "utf8",
      },
    );

    assert.equal(
      tscResult.status,
      0,
      `Consumer strict tsc (${runtime}) failed for:\n${caseManifest.join("\n")}\n\n${tscResult.stdout}\n${tscResult.stderr}`,
    );
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}
