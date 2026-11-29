import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import {
  mkdir,
  readFile,
  mkdtemp,
  rename,
  rm,
  symlink,
  writeFile,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

import type { CodegenResult } from "@pptxdk/core/stages";
import { validatePptx } from "@pptxdk/validation";

import { prepareConsumerNodeModules } from "./adapters.ts";

const packageRoot = fileURLToPath(new URL("../../", import.meta.url));
const tscBin = join(packageRoot, "node_modules/.bin/tsc");

export type BatchCodegenCase = {
  readonly scenarioId: string;
  readonly originLabel: "direct" | "roundtrip-imported";
  readonly result: CodegenResult;
};

async function writeCodegenFiles(
  targetDir: string,
  files: CodegenResult["files"],
): Promise<void> {
  for (const [relPath, content] of Object.entries(files)) {
    const absPath = join(targetDir, relPath);
    await mkdir(dirname(absPath), { recursive: true });
    await writeFile(absPath, content);
  }
}

/**
 * Batch-typechecks all generated `vanilla` and `react` sources in one temporary isolated project
 * via a single strict `tsc --noEmit` invocation, and verifies representative relocated rebuilds.
 */
export async function verifyBatchGeneratedSourcesAndRelocatedRebuilds(
  cases: readonly BatchCodegenCase[],
  representativeRelocateScenarioIds: readonly string[],
  relocateOriginLabel: BatchCodegenCase["originLabel"] = "direct",
): Promise<{
  readonly typecheckedCaseCount: number;
  readonly relocatedRebuildCount: number;
}> {
  assert.ok(cases.length > 0, "Expected at least one generated case");

  const tempRoot = await mkdtemp(join(tmpdir(), "pptxdk-cap-codegen-batch-"));
  try {
    await writeFile(
      join(tempRoot, "package.json"),
      JSON.stringify({ type: "module" }),
    );
    await prepareConsumerNodeModules(join(tempRoot, "node_modules"));

    const manifest: string[] = [];
    const writtenDirs: {
      readonly item: BatchCodegenCase;
      readonly caseDir: string;
    }[] = [];

    for (const [index, item] of cases.entries()) {
      const caseDir = join(tempRoot, "cases", `case-${index}`);
      await writeCodegenFiles(caseDir, item.result.files);
      manifest.push(
        `case-${index}: ${item.scenarioId} (${item.originLabel}:${item.result.target})`,
      );
      writtenDirs.push({ item, caseDir });
    }

    await writeFile(
      join(tempRoot, "tsconfig.json"),
      JSON.stringify({
        compilerOptions: {
          target: "es2024",
          module: "nodenext",
          moduleResolution: "nodenext",
          jsx: "react-jsx",
          jsxImportSource: "react",
          strict: true,
          exactOptionalPropertyTypes: true,
          noUncheckedIndexedAccess: true,
          verbatimModuleSyntax: true,
          noEmit: true,
          skipLibCheck: false,
          types: ["node"],
        },
        include: ["cases/**/*.ts", "cases/**/*.tsx"],
      }),
    );

    const tscResult = spawnSync(
      tscBin,
      ["-p", "tsconfig.json", "--pretty", "false"],
      { cwd: tempRoot, encoding: "utf8" },
    );
    assert.equal(
      tscResult.status,
      0,
      `Batch strict tsc failed across ${cases.length} generated cases:\n${manifest.join("\n")}\n\n${tscResult.stdout}\n${tscResult.stderr}`,
    );

    const representativeIds = new Set(representativeRelocateScenarioIds);
    const relocateRoot = join(tempRoot, "relocated-consumer");
    await mkdir(relocateRoot, { recursive: true });
    await writeFile(
      join(relocateRoot, "package.json"),
      JSON.stringify({ type: "module" }),
    );
    await symlink(
      join(tempRoot, "node_modules"),
      join(relocateRoot, "node_modules"),
      "dir",
    );

    const selectedRelocate = writtenDirs.filter(
      ({ item }) =>
        item.originLabel === relocateOriginLabel &&
        representativeIds.has(item.scenarioId),
    );
    for (const id of representativeIds) {
      assert.ok(
        selectedRelocate.some(({ item }) => item.scenarioId === id),
        `Representative relocate scenario ${id} was not found in batch`,
      );
    }

    const relocatedTargets: {
      readonly item: BatchCodegenCase;
      readonly dir: string;
    }[] = [];
    const reactIncludePaths: string[] = [];

    for (const [idx, entry] of selectedRelocate.entries()) {
      const relocatedDir = join(relocateRoot, "nested", `proj-${idx}`);
      await mkdir(dirname(relocatedDir), { recursive: true });
      await rename(entry.caseDir, relocatedDir);
      relocatedTargets.push({ item: entry.item, dir: relocatedDir });
      if (entry.item.result.target === "react") {
        reactIncludePaths.push(`nested/proj-${idx}/${entry.item.result.entry}`);
      }
    }

    // Emit JS modules for relocated React TSX entries so Node imports them from their relocated directories.
    if (reactIncludePaths.length > 0) {
      await writeFile(
        join(relocateRoot, "tsconfig.emit.json"),
        JSON.stringify({
          compilerOptions: {
            target: "es2024",
            module: "nodenext",
            moduleResolution: "nodenext",
            jsx: "react-jsx",
            jsxImportSource: "react",
            strict: true,
            skipLibCheck: true,
            types: ["node"],
          },
          include: reactIncludePaths,
        }),
      );
      const emitResult = spawnSync(
        tscBin,
        ["-p", "tsconfig.emit.json", "--pretty", "false"],
        { cwd: relocateRoot, encoding: "utf8" },
      );
      assert.equal(
        emitResult.status,
        0,
        `Relocated React tsc emit failed:\n${emitResult.stdout}\n${emitResult.stderr}`,
      );
    }

    const manifestEntries = relocatedTargets.map(({ item, dir }) => ({
      scenarioId: item.scenarioId,
      target: item.result.target,
      output: join(dir, "rebuilt.pptx"),
      entryUrl: pathToFileURL(
        join(
          dir,
          item.result.target === "react"
            ? item.result.entry.replace(/\.tsx$/u, ".js")
            : item.result.entry,
        ),
      ).href,
    }));

    const runnerScript = `import { writeFile } from "node:fs/promises";
import { createElement } from "react";
import { build } from "@officedk/pptxdk";
import { CommonNode } from "@officedk/pptxdk/vanilla";

const targets = ${JSON.stringify(manifestEntries)};

for (const entry of targets) {
  const mod = await import(entry.entryUrl);
  const exported = mod.default;
  const emitted = await build(exported instanceof CommonNode ? exported : createElement(exported));
  await writeFile(entry.output, emitted.pptx);
}
`;
    const runnerPath = join(relocateRoot, "run-relocated.mjs");
    await writeFile(runnerPath, runnerScript);
    const rebuildResult = spawnSync(process.execPath, [runnerPath], {
      cwd: relocateRoot,
      env: { ...process.env, NODE_OPTIONS: "" },
      encoding: "utf8",
    });
    assert.equal(
      rebuildResult.status,
      0,
      `Relocated rebuild failed:\n${rebuildResult.stdout}\n${rebuildResult.stderr}`,
    );

    for (const entry of manifestEntries) {
      const validated = await validatePptx(await readFile(entry.output));
      assert.deepEqual(
        validated.errors,
        [],
        `Relocated rebuild validation errors for ${entry.scenarioId} (${entry.target})`,
      );
    }

    return {
      typecheckedCaseCount: cases.length,
      relocatedRebuildCount: relocatedTargets.length,
    };
  } finally {
    await rm(tempRoot, { recursive: true, force: true });
  }
}
