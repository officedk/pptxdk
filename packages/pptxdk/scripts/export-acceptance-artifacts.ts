import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { mkdir, readdir, writeFile } from "node:fs/promises";
import { registerHooks } from "node:module";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

import { transformSync } from "esbuild";

type AuthorValueScenarios =
  (typeof import("../test/schema-value-coverage/author-value-scenarios.ts"))["authorValueScenarios"];
type AcceptanceRunner =
  typeof import("../test/acceptance/acceptance-runner.ts");
type ExternalFixtures =
  (typeof import("../test/acceptance/external-fixtures.ts"))["externalFixtureScenarios"];

const usage = `Usage: node scripts/export-acceptance-artifacts.ts [--out-dir <directory>] [directory]

Exports every capability scenario's dual-author decks, previews, and rebuilt external fixtures to
an empty or missing directory. The directory may also be provided through
PPTXDK_ACCEPTANCE_ARTIFACT_DIR.
`;

function outputDirectoryFrom(argv: readonly string[]): string {
  let requested: string | undefined;
  for (let index = 0; index < argv.length; index += 1) {
    const argument = argv[index]!;
    if (argument === "--help" || argument === "-h") {
      process.stdout.write(usage);
      process.exit(0);
    }
    let value: string | undefined;
    if (argument === "--out-dir") {
      value = argv[index + 1];
      index += 1;
      if (value === undefined) {
        throw new Error(`--out-dir requires a directory.\n${usage}`);
      }
    } else if (argument.startsWith("--out-dir=")) {
      value = argument.slice("--out-dir=".length);
    } else if (argument.startsWith("-")) {
      throw new Error(`Unknown option ${JSON.stringify(argument)}.\n${usage}`);
    } else {
      value = argument;
    }
    if (value === undefined || value.trim() === "") {
      throw new Error(`Expected a non-empty output directory.\n${usage}`);
    }
    if (requested !== undefined && resolve(requested) !== resolve(value)) {
      throw new Error(
        `Conflicting output directories: ${requested} and ${value}.`,
      );
    }
    requested = value;
  }
  const directory = requested ?? process.env["PPTXDK_ACCEPTANCE_ARTIFACT_DIR"];
  if (directory === undefined || directory.trim() === "") {
    throw new Error(
      `Set PPTXDK_ACCEPTANCE_ARTIFACT_DIR or pass an output directory.\n${usage}`,
    );
  }
  return resolve(directory);
}

async function prepareOutputDirectory(outputRoot: string): Promise<void> {
  const existing = await readdir(outputRoot).catch(
    (error: NodeJS.ErrnoException) => {
      if (error.code === "ENOENT") return [];
      throw error;
    },
  );
  if (existing.length > 0) {
    throw new Error(
      `Acceptance artifact output directory must be empty or missing: ${outputRoot}`,
    );
  }
  await mkdir(outputRoot, { recursive: true });
}

/**
 * Loads workspace TypeScript and TSX through esbuild while Node keeps a single module graph. The
 * source export condition is required because scenario modules still mix public and private
 * workspace packages, and branded handles such as createMorphScope().handle(name) must keep their
 * identity across every module.
 */
function installSourceLoader(): void {
  registerHooks({
    resolve(specifier, context, nextResolve) {
      const needsSource =
        specifier.startsWith("#") ||
        specifier.startsWith("@pptxdk/") ||
        specifier.startsWith("@officedk/pptxdk");
      if (needsSource && !context.conditions.includes("source")) {
        return nextResolve(specifier, {
          ...context,
          conditions: ["source", ...context.conditions],
        });
      }
      return nextResolve(specifier, context);
    },
    load(url, context, nextLoad) {
      if (
        url.startsWith("file:") &&
        /\.(?:ts|tsx)$/u.test(new URL(url).pathname)
      ) {
        const filename = fileURLToPath(url);
        const { code } = transformSync(readFileSync(filename, "utf8"), {
          loader: filename.endsWith(".tsx") ? "tsx" : "ts",
          format: "esm",
          target: "node24",
          jsx: "automatic",
          jsxImportSource: "react",
          sourcefile: filename,
          sourcemap: "inline",
        });
        return { format: "module", source: code, shortCircuit: true };
      }
      return nextLoad(url, context);
    },
  });
}

async function main(): Promise<void> {
  const outputRoot = outputDirectoryFrom(process.argv.slice(2));
  await prepareOutputDirectory(outputRoot);
  installSourceLoader();

  const { authorValueScenarios } =
    (await import("../test/schema-value-coverage/author-value-scenarios.ts")) as {
      readonly authorValueScenarios: AuthorValueScenarios;
    };
  const { runCapabilityScenario, runExternalFixtureScenarios } =
    (await import("../test/acceptance/acceptance-runner.ts")) as AcceptanceRunner;
  const { externalFixtureScenarios } =
    (await import("../test/acceptance/external-fixtures.ts")) as {
      readonly externalFixtureScenarios: ExternalFixtures;
    };

  const capabilityOutput = join(outputRoot, "capabilities");
  const scenarioIds = new Set<string>();
  let capabilityScenarioCount = 0;
  for (const scenarios of Object.values(authorValueScenarios)) {
    for (const scenario of scenarios) {
      assert.ok(
        !scenarioIds.has(scenario.id),
        `Duplicate capability scenario id: ${scenario.id}`,
      );
      scenarioIds.add(scenario.id);
      await runCapabilityScenario(scenario, {
        outputDir: capabilityOutput,
      });
      capabilityScenarioCount += 1;
      process.stdout.write(`Exported capability scenario ${scenario.id}\n`);
    }
  }

  const fixtures = await runExternalFixtureScenarios(externalFixtureScenarios);
  assert.equal(fixtures.results.length, externalFixtureScenarios.length);
  let externalFixtureCount = 0;
  for (const result of fixtures.results) {
    if (result.kind !== "importable" || result.rebuilt === undefined) continue;
    const directory = join(outputRoot, "external-fixtures", result.scenarioId);
    await mkdir(directory, { recursive: true });
    await writeFile(join(directory, "rebuilt.pptx"), result.rebuilt.pptx);
    externalFixtureCount += 1;
  }
  assert.equal(externalFixtureCount, fixtures.importableFixtureCount);

  await writeFile(
    join(outputRoot, "manifest.json"),
    `${JSON.stringify(
      {
        capabilityScenarioCount,
        capabilityDeckCount: capabilityScenarioCount * 2,
        externalFixtureCount,
      },
      null,
      2,
    )}\n`,
  );
  process.stdout.write(
    `Exported ${capabilityScenarioCount} capability scenarios and ${externalFixtureCount} external fixtures to ${outputRoot}\n`,
  );
}

await main();
