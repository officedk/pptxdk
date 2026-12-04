import { spawn, spawnSync } from "node:child_process";
import { existsSync } from "node:fs";
import {
  mkdir,
  mkdtemp,
  readdir,
  readFile,
  rename,
  rm,
  symlink,
  writeFile,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";

import { build, codegen } from "@officedk/pptxdk";
import { buildFromSource, importPptxFile } from "@officedk/pptxdk/node";
import { previewPageNumberSchema } from "@officedk/pptxdk/preview";
import {
  deck,
  font as vanillaFont,
  image,
  slide,
  text,
} from "@officedk/pptxdk/vanilla";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";

import { runCli } from "../../src/cli-commands.ts";

const fixture = (name: string) => join(import.meta.dirname, "fixtures", name);
const cli = join(import.meta.dirname, "../../dist/cli.js");
const jostFontUrl = new URL(
  "../assets/fonts/Jost-400-Book.ttf",
  import.meta.url,
).href;

async function linkWorkspacePackages(directory: string) {
  const packageRoot = join(import.meta.dirname, "../..");
  await mkdir(join(directory, "node_modules/@officedk"), { recursive: true });
  await symlink(
    packageRoot,
    join(directory, "node_modules/@officedk/pptxdk"),
    "dir",
  );
  await symlink(
    join(packageRoot, "node_modules/react"),
    join(directory, "node_modules/react"),
    "dir",
  );
}
const waitForClose = (child: ReturnType<typeof spawn>) =>
  new Promise<number>((resolve, reject) => {
    child.once("error", reject);
    child.once("close", (code) => resolve(code ?? 1));
  });

function runNode(args: readonly string[], cwd: string) {
  const result = spawnSync(process.execPath, [...args], {
    cwd,
    encoding: "utf8",
  });
  if (result.error !== undefined) throw result.error;
  return {
    code: result.status ?? 1,
    stdout: result.stdout,
    stderr: result.stderr,
  };
}

async function runInMemory(
  args: readonly string[],
  cwd: string,
  signal?: AbortSignal,
) {
  let stdout = "";
  let stderr = "";
  const code = await runCli({
    argv: ["node", "pptxdk", ...args],
    cwd,
    ...(signal !== undefined && { signal }),
    write: ({ destination, chunk }) => {
      if (destination === "stdout") stdout += chunk;
      else stderr += chunk;
    },
  });
  return { code, stdout, stderr };
}

describe("pptxdk CLI build", () => {
  it("exposes help, version, and schema contract discovery on pptxdk and build", async () => {
    const rootHelp = await runInMemory(["--help"], import.meta.dirname);
    expect(rootHelp.code).toBe(0);
    expect(rootHelp.stderr).toBe("");
    expect(rootHelp.stdout).toContain("Usage");
    expect(rootHelp.stdout).toContain("pptxdk <command>");
    expect(rootHelp.stdout).toContain("build");
    expect(rootHelp.stdout).toContain("--version");
    expect(rootHelp.stdout).toContain("--schema");

    const buildHelp = await runInMemory(["build", "-h"], import.meta.dirname);
    expect(buildHelp.code).toBe(0);
    expect(buildHelp.stderr).toBe("");
    expect(buildHelp.stdout).toContain(
      "pptxdk build [--output <mode>] <entry>",
    );
    expect(buildHelp.stdout).toContain("--out");
    expect(buildHelp.stdout).toContain("--export");
    expect(buildHelp.stdout).toContain("--target");
    expect(buildHelp.stdout).toContain("--embed-fonts");
    expect(buildHelp.stdout).toContain("--output");
    expect(buildHelp.stdout).toContain(
      '--output <mode> (choices: "text", "structured", default: "text")',
    );
    expect(buildHelp.stdout).toContain('(choices: "full", "subset")');

    const pkg = JSON.parse(
      await readFile(join(import.meta.dirname, "../../package.json"), "utf8"),
    ) as { readonly version: string };

    const versionLong = await runInMemory(["--version"], import.meta.dirname);
    expect(versionLong.code).toBe(0);
    expect(versionLong.stderr).toBe("");
    expect(versionLong.stdout).toBe(`${pkg.version}\n`);

    const versionShort = await runInMemory(["-V"], import.meta.dirname);
    expect(versionShort.code).toBe(0);
    expect(versionShort.stdout).toBe(`${pkg.version}\n`);

    const rootSchema = await runInMemory(["--schema"], import.meta.dirname);
    expect(rootSchema.code).toBe(0);
    expect(JSON.parse(rootSchema.stdout)).toMatchObject({
      kind: "directory",
      schemaVersion: "6",
      command: "pptxdk",
      children: [
        { command: "build" },
        { command: "preview" },
        { command: "codegen" },
      ],
    });

    const buildSchema = await runInMemory(
      ["build", "--schema"],
      import.meta.dirname,
    );
    expect(buildSchema.code).toBe(0);
    expect(JSON.parse(buildSchema.stdout)).toMatchObject({
      kind: "summary",
      schemaVersion: "6",
      command: "build",
    });

    const buildInputSchema = await runInMemory(
      ["build", "--schema=input"],
      import.meta.dirname,
    );
    expect(buildInputSchema.code).toBe(0);
    expect(JSON.parse(buildInputSchema.stdout)).toMatchObject({
      kind: "input",
      schemaVersion: "6",
      command: "build",
    });

    const [
      buildSuccessText,
      buildSuccessStructured,
      buildFailuresText,
      buildFailuresStructured,
    ] = await Promise.all([
      runInMemory(["build", "--schema=success:text"], import.meta.dirname),
      runInMemory(
        ["build", "--schema=success:structured"],
        import.meta.dirname,
      ),
      runInMemory(["build", "--schema=failures:text"], import.meta.dirname),
      runInMemory(
        ["build", "--schema=failures:structured"],
        import.meta.dirname,
      ),
    ]);
    for (const response of [
      buildSuccessText,
      buildSuccessStructured,
      buildFailuresText,
      buildFailuresStructured,
    ]) {
      expect(response.code).toBe(0);
    }
    const parsedBuildSuccessText = JSON.parse(buildSuccessText.stdout) as {
      readonly success: unknown;
    };
    const parsedBuildSuccessStructured = JSON.parse(
      buildSuccessStructured.stdout,
    ) as {
      readonly success: unknown;
    };
    expect(parsedBuildSuccessText).toMatchObject({
      kind: "success",
      schemaVersion: "6",
      command: "build",
      mode: "text",
      success: {
        kind: "data",
        variants: {
          built: {
            exitCode: 0,
            outputSchema: {
              required: ["output", "slides"],
            },
          },
        },
      },
    });
    expect(parsedBuildSuccessText.success).toEqual(
      parsedBuildSuccessStructured.success,
    );
    const parsedBuildFailuresText = JSON.parse(buildFailuresText.stdout) as {
      readonly failures: Record<string, unknown>;
    };
    const parsedBuildFailuresStructured = JSON.parse(
      buildFailuresStructured.stdout,
    ) as {
      readonly failures: Record<string, unknown>;
    };
    expect(Object.keys(parsedBuildFailuresStructured.failures)).toEqual([
      "invalidOutput",
      "sourceLoadFailed",
      "buildFailed",
      "writeFailed",
      "cancelled",
    ]);
    expect(parsedBuildFailuresText.failures).toEqual(
      parsedBuildFailuresStructured.failures,
    );
  });

  it("builds default and named exports across working directories with delivery options and validates PPTX", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk cli "));
    try {
      const source = fixture("source deck.tsx");
      const defaultOutput = join(directory, "source deck.pptx");

      // Default output writes <stem>.pptx into current working directory when run outside source dir.
      const defaultResult = runNode([cli, "build", source], directory);
      expect(defaultResult.code).toBe(0);
      expect(defaultResult.stderr).toBe("");
      expect(defaultResult.stdout).toContain(`Built deck: ${defaultOutput}`);
      expect(defaultResult.stdout).toContain("Slides: 1");

      const defaultBytes = new Uint8Array(await readFile(defaultOutput));
      const defaultFile = await validatePptx(defaultBytes);
      expect(defaultFile.errors).toEqual([]);
      expect(defaultFile.slides).toHaveLength(1);
      expect(defaultFile.slides[0]?.objects[0]).toMatchObject({
        name: "From source dependency",
        text: { text: "From source dependency" },
      });

      const namedStructuredOut = join(directory, "nested", "overflow.pptx");
      const namedStructured = await runInMemory(
        [
          "build",
          source,
          "-e",
          "OverflowDeck",
          "-o",
          namedStructuredOut,
          "--embed-fonts",
          "subset",
          "--output",
          "structured",
        ],
        directory,
      );
      expect(namedStructured.code).toBe(0);
      expect(namedStructured.stderr).toBe("");
      expect(JSON.parse(namedStructured.stdout)).toEqual({
        schemaVersion: "3",
        command: "build",
        outputMode: "structured",
        kind: "data",
        variant: "built",
        data: {
          output: namedStructuredOut,
          slides: 1,
        },
      });

      const overflowFile = await validatePptx(
        new Uint8Array(await readFile(namedStructuredOut)),
      );
      expect(overflowFile.errors).toEqual([]);
      expect(overflowFile.slides).toHaveLength(1);
      expect(overflowFile.slides[0]?.objects).toHaveLength(1);

      const textOverflow = await runInMemory(
        [
          "build",
          source,
          "--export",
          "OverflowDeck",
          "--out",
          join(directory, "overflow-text.pptx"),
          "--embed-fonts",
          "full",
        ],
        directory,
      );
      expect(textOverflow.code).toBe(0);
      expect(textOverflow.stdout).not.toContain("Warning");
      expect(textOverflow.stdout).toContain("Built deck:");
      expect(textOverflow.stdout).toContain("Slides: 1");

      const baselineOut = join(directory, "baseline.pptx");
      const baseline = runNode(
        [
          cli,
          "build",
          source,
          "--target",
          "baseline-only",
          "--out",
          baselineOut,
        ],
        directory,
      );
      expect(baseline.code).toBe(0);
      const baselineFile = await validatePptx(
        new Uint8Array(await readFile(baselineOut)),
      );
      expect(baselineFile.errors).toEqual([]);
      expect(baselineFile.extensions).toEqual([]);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  }, 45_000);

  it("returns usage status 2 for missing subcommand or invalid arguments and rejects overwriting source", async () => {
    const missingSubcommand = await runInMemory(
      ["talk.tsx"],
      import.meta.dirname,
    );
    expect(missingSubcommand.code).toBe(2);
    expect(JSON.parse(missingSubcommand.stderr)).toMatchObject({
      schemaVersion: "3",
      command: "pptxdk",
      kind: "usageFailure",
      usage: "pptxdk <command>",
      helpArgv: ["pptxdk", "--help"],
      issues: [{ code: "unknownCommand", command: "talk.tsx", position: 0 }],
    });

    const missingEntry = await runInMemory(["build"], import.meta.dirname);
    expect(missingEntry.code).toBe(2);
    expect(JSON.parse(missingEntry.stderr)).toMatchObject({
      schemaVersion: "3",
      command: "build",
      kind: "usageFailure",
      helpArgv: ["pptxdk", "build", "--help"],
      issues: [{ code: "missingRequiredField", field: "entry" }],
    });

    const unknownOption = await runInMemory(
      ["build", "--unknown"],
      import.meta.dirname,
    );
    expect(unknownOption.code).toBe(2);
    expect(JSON.parse(unknownOption.stderr)).toMatchObject({
      schemaVersion: "3",
      command: "build",
      kind: "usageFailure",
      issues: [{ code: "unknownOption", option: "--unknown", position: 1 }],
    });

    const missingValue = await runInMemory(
      ["build", "--embed-fonts"],
      import.meta.dirname,
    );
    expect(missingValue.code).toBe(2);
    expect(JSON.parse(missingValue.stderr)).toMatchObject({
      schemaVersion: "3",
      command: "build",
      kind: "usageFailure",
      issues: [
        {
          code: "missingOptionValue",
          field: "embedFonts",
          option: "--embed-fonts",
          position: 1,
        },
      ],
    });

    const invalidChoice = await runInMemory(
      ["build", fixture("source deck.tsx"), "--embed-fonts", "invalid"],
      import.meta.dirname,
    );
    expect(invalidChoice.code).toBe(2);
    expect(JSON.parse(invalidChoice.stderr)).toMatchObject({
      schemaVersion: "3",
      command: "build",
      kind: "usageFailure",
      issues: [
        {
          code: "invalidFieldChoice",
          field: "embedFonts",
          value: "invalid",
          choices: ["full", "subset"],
        },
      ],
    });

    const invalidTarget = await runInMemory(
      ["build", fixture("source deck.tsx"), "--target", "invalid"],
      import.meta.dirname,
    );
    expect(invalidTarget.code).toBe(2);
    expect(JSON.parse(invalidTarget.stderr)).toMatchObject({
      schemaVersion: "3",
      command: "build",
      kind: "usageFailure",
      issues: [
        {
          code: "invalidFieldChoice",
          field: "target",
          value: "invalid",
          choices: ["transitional", "baseline-only"],
        },
      ],
    });

    const invalidOutputMode = await runInMemory(
      ["build", fixture("source deck.tsx"), "--output", "xml"],
      import.meta.dirname,
    );
    expect(invalidOutputMode.code).toBe(2);
    expect(JSON.parse(invalidOutputMode.stderr)).toMatchObject({
      schemaVersion: "3",
      command: "build",
      kind: "usageFailure",
      issues: [{ code: "invalidOutputMode", option: "--output" }],
    });

    const invalidSchemaQuery = await runInMemory(
      ["build", "--schema=unknown"],
      import.meta.dirname,
    );
    expect(invalidSchemaQuery.code).toBe(2);
    expect(JSON.parse(invalidSchemaQuery.stderr)).toMatchObject({
      schemaVersion: "3",
      command: "build",
      kind: "usageFailure",
      issues: [{ code: "invalidSchemaQuery" }],
    });

    const directory = await mkdtemp(join(tmpdir(), "pptxdk cli "));
    try {
      const copiedSource = join(directory, "deck.tsx");
      const sourceContent = await readFile(fixture("source deck.tsx"), "utf8");
      await writeFile(copiedSource, sourceContent);
      const linkedSource = join(directory, "deck-link.tsx");
      await symlink(copiedSource, linkedSource);

      const textOverwrite = await runInMemory(
        ["build", copiedSource, "--out", copiedSource],
        directory,
      );
      expect(textOverwrite.code).toBe(2);
      expect(textOverwrite.stdout).toBe("");
      expect(textOverwrite.stderr).toBe(
        "Output path cannot overwrite deck source\n",
      );
      expect(await readFile(copiedSource, "utf8")).toBe(sourceContent);

      const structuredOverwrite = await runInMemory(
        [
          "build",
          copiedSource,
          "--out",
          linkedSource,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(structuredOverwrite.code).toBe(2);
      expect(structuredOverwrite.stdout).toBe("");
      expect(JSON.parse(structuredOverwrite.stderr)).toEqual({
        schemaVersion: "3",
        command: "build",
        outputMode: "structured",
        kind: "failure",
        variant: "invalidOutput",
        data: {
          entry: copiedSource,
          output: linkedSource,
        },
      });
      expect(await readFile(copiedSource, "utf8")).toBe(sourceContent);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("reports sourceLoadFailed, buildFailed, writeFailed, and cancelled across text and structured outputs without stale artifacts", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk cli "));
    try {
      const missingOut = join(directory, "missing.pptx");
      const missingEntry = join(directory, "does-not-exist.tsx");
      const textSourceFailure = await runInMemory(
        ["build", missingEntry, "--out", missingOut],
        directory,
      );
      expect(textSourceFailure.code).toBe(1);
      expect(textSourceFailure.stdout).toBe("");
      expect(textSourceFailure.stderr).toContain("Failed to load deck source:");
      expect(existsSync(missingOut)).toBe(false);

      const envLoadFailure = spawnSync(
        process.execPath,
        [cli, "build", fixture("load failure.tsx"), "--out", missingOut],
        {
          cwd: directory,
          encoding: "utf8",
          env: { ...process.env, PPTXDK_TEST_LOAD_FAILURE: "1" },
        },
      );
      expect(envLoadFailure.status).toBe(1);
      expect(envLoadFailure.stdout).toBe("");
      expect(envLoadFailure.stderr).toContain("Failed to load deck source:");
      expect(envLoadFailure.stderr).toContain(
        "Failed to load author source module",
      );
      expect(existsSync(missingOut)).toBe(false);

      const structuredSourceFailure = await runInMemory(
        [
          "build",
          fixture("source deck.tsx"),
          "--export",
          "MissingExport",
          "--out",
          missingOut,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(structuredSourceFailure.code).toBe(1);
      expect(structuredSourceFailure.stdout).toBe("");
      expect(JSON.parse(structuredSourceFailure.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "build",
        outputMode: "structured",
        kind: "failure",
        variant: "sourceLoadFailed",
        data: {
          message: expect.stringContaining("MissingExport"),
        },
      });
      expect(existsSync(missingOut)).toBe(false);

      const brokenOut = join(directory, "never.pptx");
      const textBuildFailure = runNode(
        [cli, "build", fixture("broken deck.tsx"), "--out", brokenOut],
        directory,
      );
      expect(textBuildFailure.code).toBe(1);
      expect(textBuildFailure.stdout).toBe("");
      expect(textBuildFailure.stderr).toContain("Build failed:");
      expect(textBuildFailure.stderr).toContain(
        "deck/slide[broken]/shape[broken-shape] (style.width) [invalid-style]:",
      );
      expect(existsSync(brokenOut)).toBe(false);

      const structuredBuildFailure = await runInMemory(
        [
          "build",
          fixture("broken deck.tsx"),
          "--out",
          brokenOut,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(structuredBuildFailure.code).toBe(1);
      expect(structuredBuildFailure.stdout).toBe("");
      expect(JSON.parse(structuredBuildFailure.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "build",
        outputMode: "structured",
        kind: "failure",
        variant: "buildFailed",
        data: {
          diagnostics: [
            {
              path: "deck/slide[broken]/shape[broken-shape]",
              field: "style.width",
              code: "invalid-style",
              message: expect.any(String),
            },
          ],
        },
      });
      expect(existsSync(brokenOut)).toBe(false);

      // Pre-create --out as a directory so rename fails with EISDIR even when running as root.
      const dirAsOutput = join(directory, "occupied-as-dir.pptx");
      await mkdir(dirAsOutput);

      const textWriteFailure = await runInMemory(
        ["build", fixture("source deck.tsx"), "--out", dirAsOutput],
        directory,
      );
      expect(textWriteFailure.code).toBe(1);
      expect(textWriteFailure.stdout).toBe("");
      expect(textWriteFailure.stderr).toContain(
        `Failed to write PPTX output to ${dirAsOutput}:`,
      );
      expect(await readdir(directory)).not.toEqual(
        expect.arrayContaining([expect.stringMatching(/\.tmp$/u)]),
      );

      const structuredWriteFailure = await runInMemory(
        [
          "build",
          fixture("source deck.tsx"),
          "--out",
          dirAsOutput,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(structuredWriteFailure.code).toBe(1);
      expect(structuredWriteFailure.stdout).toBe("");
      expect(JSON.parse(structuredWriteFailure.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "build",
        outputMode: "structured",
        kind: "failure",
        variant: "writeFailed",
        data: {
          output: dirAsOutput,
          message: expect.any(String),
        },
      });

      const preAborted = new AbortController();
      preAborted.abort(new Error("aborted before run"));
      const cancelledOut = join(directory, "cancelled.pptx");
      const structuredCancelled = await runInMemory(
        [
          "build",
          fixture("source deck.tsx"),
          "--out",
          cancelledOut,
          "--output",
          "structured",
        ],
        directory,
        preAborted.signal,
      );
      expect(structuredCancelled.code).toBe(130);
      expect(structuredCancelled.stdout).toBe("");
      expect(JSON.parse(structuredCancelled.stderr)).toEqual({
        schemaVersion: "3",
        command: "build",
        outputMode: "structured",
        kind: "failure",
        variant: "cancelled",
        data: {},
      });
      expect(existsSync(cancelledOut)).toBe(false);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("prints font identity and missing characters in default text mode for build font failures", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk-cli-build-font-"));
    try {
      const missingWeight = await runInMemory(
        [
          "build",
          fixture("font-failure-deck.tsx"),
          "--export",
          "MissingFontWeightDeck",
          "--out",
          join(directory, "weight.pptx"),
        ],
        directory,
      );
      expect(missingWeight.code).toBe(1);
      expect(missingWeight.stdout).toBe("");
      expect(missingWeight.stderr).toContain("Build failed:");
      expect(missingWeight.stderr).toContain(
        "deck/slide[missing-weight]/text[headline] [font-unavailable]:",
      );
      expect(missingWeight.stderr).toContain("Jost 600 normal");

      const missingGlyph = await runInMemory(
        [
          "build",
          fixture("font-failure-deck.tsx"),
          "--export",
          "MissingGlyphDeck",
          "--out",
          join(directory, "glyph.pptx"),
        ],
        directory,
      );
      expect(missingGlyph.code).toBe(1);
      expect(missingGlyph.stdout).toBe("");
      expect(missingGlyph.stderr).toContain("Build failed:");
      expect(missingGlyph.stderr).toContain(
        "deck/slide[missing-glyph]/text[glyph-text] [font-unavailable]:",
      );
      expect(missingGlyph.stderr).toContain("Jost 400 normal");
      expect(missingGlyph.stderr).toContain("汉");
      expect(missingGlyph.stderr).toContain("字");
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("connects SIGINT during build and source import to cancelled exit status 130", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk cli "));
    try {
      const renderOutput = join(directory, "cancelled-render.pptx");
      const renderChild = spawn(
        process.execPath,
        [cli, "build", fixture("cancelled deck.tsx"), "--out", renderOutput],
        {
          cwd: directory,
          stdio: ["ignore", "pipe", "pipe"],
        },
      );
      let renderStdout = "";
      let renderStderr = "";
      let renderInterrupted = false;
      renderChild.stdout.setEncoding("utf8");
      renderChild.stderr.setEncoding("utf8");
      renderChild.stdout.on("data", (chunk: string) => {
        renderStdout += chunk;
        if (
          !renderInterrupted &&
          renderStdout.includes("__pptxdk_cancel_ready__")
        ) {
          renderInterrupted = true;
          renderChild.kill("SIGINT");
        }
      });
      renderChild.stderr.on("data", (chunk: string) => {
        renderStderr += chunk;
      });
      const renderCode = await waitForClose(renderChild);

      expect(renderCode).toBe(130);
      expect(renderStderr).toBe("Deck build cancelled\n");
      expect(existsSync(renderOutput)).toBe(false);

      const loadOutput = join(directory, "cancelled-source-load.pptx");
      const loadChild = spawn(
        process.execPath,
        [
          cli,
          "build",
          fixture("source-load-cli-cancelled.tsx"),
          "--out",
          loadOutput,
        ],
        {
          cwd: directory,
          stdio: ["ignore", "pipe", "pipe"],
        },
      );
      let loadStdout = "";
      let loadStderr = "";
      let loadInterrupted = false;
      loadChild.stdout.setEncoding("utf8");
      loadChild.stderr.setEncoding("utf8");
      loadChild.stdout.on("data", (chunk: string) => {
        loadStdout += chunk;
        if (
          !loadInterrupted &&
          loadStdout.includes("__pptxdk_source_load_cancel_ready__")
        ) {
          loadInterrupted = true;
          loadChild.kill("SIGINT");
        }
      });
      loadChild.stderr.on("data", (chunk: string) => {
        loadStderr += chunk;
      });
      const loadCode = await waitForClose(loadChild);

      expect(loadCode).toBe(130);
      expect(loadStderr).toBe("Deck build cancelled\n");
      expect(loadStderr).not.toContain("Failed to load deck source");
      expect(existsSync(loadOutput)).toBe(false);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("handles EPIPE on stdout and unexpected stream write failures", async () => {
    const brokenPipeCode = await runCli({
      argv: ["node", "pptxdk", "--help"],
      cwd: import.meta.dirname,
      write: async () => {
        throw Object.assign(new Error("broken pipe"), { code: "EPIPE" });
      },
    });
    expect(brokenPipeCode).toBe(0);

    let diagnosticStderr = "";
    const writeFailureCode = await runCli({
      argv: ["node", "pptxdk", "--help"],
      cwd: import.meta.dirname,
      write: async ({ destination, chunk }) => {
        if (destination === "stdout") {
          throw new Error("disk full");
        }
        diagnosticStderr += chunk;
      },
    });
    expect(writeFailureCode).toBe(70);
    expect(diagnosticStderr).toContain("Command execution failed");
  });

  it("keeps CLI build output identical to buildFromSource and releases source hooks across outcomes", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk cli "));
    try {
      const source = fixture("source deck.tsx");
      const programmaticOut = join(directory, "programmatic.pptx");
      const cliOut = join(directory, "cli.pptx");
      const programmaticScript = [
        'import { pathToFileURL } from "node:url";',
        'import { writeFile } from "node:fs/promises";',
        'import { buildFromSource } from "@officedk/pptxdk/node";',
        `const result = await buildFromSource(${JSON.stringify(source)}, { exportName: "SourceDeck" });`,
        `await writeFile(${JSON.stringify(programmaticOut)}, result.pptx);`,
        'async function expectHookReleased(path) { const error = await import(pathToFileURL(path).href).then(() => undefined, failure => failure); if (error?.code !== "ERR_UNKNOWN_FILE_EXTENSION") throw new Error(JSON.stringify({ path, error })); }',
        `await expectHookReleased(${JSON.stringify(fixture("unloaded after success.tsx"))});`,
        'process.env.PPTXDK_TEST_LOAD_FAILURE = "1";',
        `const loadFailure = await buildFromSource(${JSON.stringify(fixture("load failure.tsx"))}).then(() => undefined, error => error);`,
        'if (loadFailure?.name !== "SourceLoadError") throw new Error("Source load error was not preserved");',
        "delete process.env.PPTXDK_TEST_LOAD_FAILURE;",
        `await expectHookReleased(${JSON.stringify(fixture("unloaded after load failure.tsx"))});`,
        `const buildFailure = await buildFromSource(${JSON.stringify(fixture("broken deck.tsx"))}).then(() => undefined, error => error);`,
        'if (buildFailure?.name !== "BuildError") throw new Error("Build error was not preserved");',
        `await expectHookReleased(${JSON.stringify(fixture("unloaded after build failure.tsx"))});`,
        "const controller = new AbortController();",
        'const reason = new Error("Programmatic source build cancelled");',
        "globalThis.__pptxdkCancellation = { controller, reason };",
        `const cancellation = await buildFromSource(${JSON.stringify(fixture("cancelled deck.tsx"))}, { signal: controller.signal }).then(() => undefined, error => error);`,
        'if (cancellation !== reason) throw new Error("Cancellation reason was not propagated from public build");',
        "delete globalThis.__pptxdkCancellation;",
        `await expectHookReleased(${JSON.stringify(fixture("unloaded after cancellation.tsx"))});`,
        `const independent = await buildFromSource(${JSON.stringify(fixture("independent deck.tsx"))});`,
        "process.stdout.write(JSON.stringify({ sourceSlide: result.report.slides[0]?.id, independentSlide: independent.report.slides[0]?.id }));",
      ].join("\n");
      const programmatic = runNode(
        ["--input-type=module", "-e", programmaticScript],
        import.meta.dirname,
      );
      expect(programmatic.code).toBe(0);
      expect(programmatic.stdout).toContain('"sourceSlide":"source"');
      expect(programmatic.stdout).toContain('"independentSlide":"independent"');

      const cliResult = runNode(
        [cli, "build", source, "--export", "SourceDeck", "--out", cliOut],
        directory,
      );
      expect(cliResult.code).toBe(0);
      expect(await readFile(cliOut)).toEqual(await readFile(programmaticOut));
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("cancellation during source import terminates the call immediately and isolates concurrent loading", () => {
    const programmaticScript = [
      'import { buildFromSource } from "@officedk/pptxdk/node";',
      'import { pathToFileURL } from "node:url";',
      `const pendingEntry = ${JSON.stringify(fixture("source-load-pending.tsx"))};`,
      `const concurrentEntry = ${JSON.stringify(fixture("source-load-after-cancel.tsx"))};`,
      `const unloadedEntry = ${JSON.stringify(fixture("unloaded after cancellation.tsx"))};`,
      `const independentEntry = ${JSON.stringify(fixture("independent deck.tsx"))};`,
      'async function expectHookReleased(path) { const error = await import(pathToFileURL(path).href).then(() => undefined, failure => failure); if (error?.code !== "ERR_UNKNOWN_FILE_EXTENSION") throw new Error(JSON.stringify({ path, error })); }',
      "const state = { controller: new AbortController(), started: false, concurrentStarted: false, rejectPending: undefined, allowConcurrentImport: undefined };",
      "globalThis.__pptxdkSourceLoadState = state;",
      "const preController = new AbortController();",
      'const preReason = new Error("Cancelled before source load");',
      "preController.abort(preReason);",
      "const preCancelled = await buildFromSource(pendingEntry, { signal: preController.signal }).then(() => undefined, error => error);",
      'if (preCancelled !== preReason || state.started) throw new Error("Pre-cancellation executed source entrypoint or lost cancellation reason");',
      'const reason = new Error("Cancelled during source import");',
      "const unhandled = [];",
      "const collectUnhandled = error => unhandled.push(error);",
      'process.on("unhandledRejection", collectUnhandled);',
      'const first = buildFromSource(pendingEntry, { signal: state.controller.signal }).then(value => ({ kind: "built", value }), error => ({ kind: "failed", error }));',
      "while (!state.started) await new Promise(setImmediate);",
      "const second = buildFromSource(concurrentEntry);",
      "while (!state.concurrentStarted) await new Promise(setImmediate);",
      "state.controller.abort(reason);",
      'const firstOutcome = await Promise.race([first, new Promise(resolve => setImmediate(() => resolve({ kind: "pending" })))]);',
      'if (firstOutcome.kind === "pending") { state.rejectPending(reason); await first; throw new Error("Source import cancellation did not terminate call in time"); }',
      'if (firstOutcome.kind !== "failed" || firstOutcome.error !== reason) throw new Error("Source import cancellation did not preserve original reason");',
      "state.rejectPending(reason);",
      'if (state.allowConcurrentImport === undefined) throw new Error("Concurrent entrypoint has not reached deferred import stage");',
      "state.allowConcurrentImport();",
      "const secondResult = await second;",
      'if (secondResult.report.slides[0]?.id !== "source-after-cancellation") throw new Error("Cancellation of A affected deferred TSX import of concurrent B");',
      "await new Promise(resolve => setTimeout(resolve, 0));",
      'process.removeListener("unhandledRejection", collectUnhandled);',
      "if (unhandled.length > 0) throw new Error(`Late module rejection was not handled: ${String(unhandled[0])}`);",
      "await expectHookReleased(unloadedEntry);",
      "const independent = await buildFromSource(independentEntry);",
      'if (independent.report.slides[0]?.id !== "independent") throw new Error("Subsequent source build failed after cancellation");',
    ].join("\n");
    const programmatic = runNode(
      ["--input-type=module", "-e", programmaticScript],
      import.meta.dirname,
    );

    expect(
      programmatic.code,
      `${programmatic.stderr}\n${programmatic.stdout}`,
    ).toBe(0);
  });

  it("builds NodeNext relative extension fallbacks and rejects extensionless imports via pptxdk build", async () => {
    const directory = await mkdtemp(
      join(tmpdir(), "pptxdk-cli-nodenext-build-"),
    );
    try {
      await linkWorkspacePackages(directory);

      await mkdir(join(directory, "src/shared"), { recursive: true });
      await mkdir(join(directory, "src/sub"), { recursive: true });
      await writeFile(
        join(directory, "src/shared/tokens.ts"),
        'export const accent = "#1D4ED8";\n',
      );
      await writeFile(
        join(directory, "src/sub/panel.tsx"),
        [
          'import { Shape } from "@officedk/pptxdk/react";',
          'import { accent } from "../shared/tokens.js";',
          "export function Panel({ title }: { title: string }) {",
          '  return <Shape id="panel" style={{ position: "absolute", left: 16, top: 16, width: 200, height: 44, background: accent }}>{title}</Shape>;',
          "}",
          "",
        ].join("\n"),
      );
      await writeFile(
        join(directory, "src/widget.tsx"),
        [
          'import { Shape } from "@officedk/pptxdk/react";',
          "export function Widget() {",
          '  return <Shape id="widget" style={{ position: "absolute", left: 16, top: 72, width: 200, height: 40 }}>Widget TSX via .jsx</Shape>;',
          "}",
          "",
        ].join("\n"),
      );
      await writeFile(
        join(directory, "src/lazy.mts"),
        'export const lazyText = "CLI NodeNext MTS";\n',
      );
      await writeFile(
        join(directory, "src/override.js"),
        'export const overrideText = "real-js-wins";\n',
      );
      await writeFile(
        join(directory, "src/override.ts"),
        'export const overrideText = "shadowed-ts";\n',
      );
      const entry = join(directory, "src/deck.tsx");
      await writeFile(
        entry,
        [
          'import { Deck, Shape, Slide } from "@officedk/pptxdk/react";',
          'import { Panel } from "./sub/panel.js";',
          'import { Widget } from "./widget.jsx";',
          'import { overrideText } from "./override.js";',
          'const { lazyText } = await import("./lazy.mjs");',
          "export default (",
          "  <Deck width={320} height={180}>",
          '    <Slide id="nodenext-cli">',
          "      <Panel title={`${lazyText}:${overrideText}`} />",
          "      <Widget />",
          "    </Slide>",
          "  </Deck>",
          ");",
          "",
        ].join("\n"),
      );

      const outPptx = join(directory, "nodenext.pptx");
      const buildResult = runNode(
        [cli, "build", entry, "--out", outPptx],
        directory,
      );
      expect(buildResult.code, buildResult.stderr).toBe(0);
      expect(buildResult.stderr).toBe("");

      const validated = await validatePptx(
        new Uint8Array(await readFile(outPptx)),
      );
      expect(validated.errors).toEqual([]);
      expect(validated.slides).toHaveLength(1);
      expect(validated.slides[0]?.objects[0]?.text?.text).toBe(
        "CLI NodeNext MTS:real-js-wins",
      );
      expect(validated.slides[0]?.objects[1]?.text?.text).toBe(
        "Widget TSX via .jsx",
      );

      const extensionlessEntry = join(directory, "src/bad-extensionless.tsx");
      await writeFile(
        extensionlessEntry,
        'import "./sub/panel";\nexport default {};\n',
      );
      const badOut = join(directory, "should-not-exist.pptx");
      const badResult = runNode(
        [
          cli,
          "build",
          extensionlessEntry,
          "--out",
          badOut,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(badResult.code).toBe(1);
      expect(badResult.stdout).toBe("");
      expect(JSON.parse(badResult.stderr)).toMatchObject({
        command: "build",
        kind: "failure",
        variant: "sourceLoadFailed",
      });
      expect(existsSync(badOut)).toBe(false);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  }, 30_000);
});

describe("pptxdk CLI preview", () => {
  it("writes the requested page at the requested --dpi", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk preview-dpi "));
    try {
      const source = fixture("multi-slide.ts");
      const result = await runInMemory(
        [
          "preview",
          source,
          "-e",
          "SixPageDeck",
          "--dpi",
          "150",
          "--pages",
          "2",
        ],
        directory,
      );
      expect(result.stderr).toBe("");
      expect(result.code).toBe(0);
      const output = join(directory, "multi-slide-preview");
      expect(await readdir(output)).toEqual(["page-02.png"]);
      const png = await readFile(join(output, "page-02.png"));
      expect([png.readUInt32BE(16), png.readUInt32BE(20)]).toEqual([188, 150]);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("rejects invalid --dpi values before loading source or creating output", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk invalid-dpi "));
    try {
      for (const dpi of [
        "",
        "0",
        "-150",
        "Infinity",
        "1e999",
        "150px",
        "0x96",
      ]) {
        const result = await runInMemory(
          ["preview", "missing.tsx", `--dpi=${dpi}`],
          directory,
        );
        expect(result.code).toBe(2);
        expect(result.stdout).toBe("");
        expect(JSON.parse(result.stderr)).toMatchObject({
          command: "preview",
          kind: "usageFailure",
        });
      }
      expect(await readdir(directory)).toEqual([]);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("exposes preview in CLI help and schema contract and writes all pages by default or to --out-dir", async () => {
    const rootHelp = await runInMemory(["--help"], import.meta.dirname);
    expect(rootHelp.code).toBe(0);
    expect(rootHelp.stdout).toContain("build");
    expect(rootHelp.stdout).toContain("preview");

    const rootSchema = await runInMemory(["--schema"], import.meta.dirname);
    expect(rootSchema.code).toBe(0);
    const parsedRootSchema = JSON.parse(rootSchema.stdout) as {
      readonly children: ReadonlyArray<{ readonly command: string }>;
    };
    expect(parsedRootSchema.children.map((child) => child.command)).toEqual([
      "build",
      "preview",
      "codegen",
    ]);

    const previewHelp = await runInMemory(
      ["preview", "-h"],
      import.meta.dirname,
    );
    expect(previewHelp.code).toBe(0);
    expect(previewHelp.stderr).toBe("");
    expect(previewHelp.stdout).toContain(
      "pptxdk preview [--output <mode>] <entry>",
    );
    expect(previewHelp.stdout).toContain("--out-dir");
    expect(previewHelp.stdout).toContain("--export");
    expect(previewHelp.stdout).toContain("--dpi");
    expect(previewHelp.stdout).toContain("--output");

    const previewSchema = await runInMemory(
      ["preview", "--schema"],
      import.meta.dirname,
    );
    expect(previewSchema.code).toBe(0);
    expect(JSON.parse(previewSchema.stdout)).toMatchObject({
      kind: "summary",
      schemaVersion: "6",
      command: "preview",
    });

    const previewSuccessText = await runInMemory(
      ["preview", "--schema=success:text"],
      import.meta.dirname,
    );
    expect(previewSuccessText.code).toBe(0);

    const previewOutputSchema = await runInMemory(
      ["preview", "--schema=success:structured"],
      import.meta.dirname,
    );
    expect(previewOutputSchema.code).toBe(0);
    const parsedPreviewSuccessText = JSON.parse(previewSuccessText.stdout) as {
      readonly success: unknown;
    };
    const parsedPreviewSuccessStructured = JSON.parse(
      previewOutputSchema.stdout,
    ) as {
      readonly success: unknown;
    };
    expect(parsedPreviewSuccessStructured).toMatchObject({
      kind: "success",
      schemaVersion: "6",
      command: "preview",
      mode: "structured",
      success: {
        kind: "data",
        variants: {
          previewed: {
            exitCode: 0,
            outputSchema: {
              required: ["outputDir", "pages", "placeholders"],
            },
          },
        },
      },
    });
    expect(parsedPreviewSuccessText.success).toEqual(
      parsedPreviewSuccessStructured.success,
    );

    const previewFailureText = await runInMemory(
      ["preview", "--schema=failures:text"],
      import.meta.dirname,
    );
    expect(previewFailureText.code).toBe(0);

    const previewFailureSchema = await runInMemory(
      ["preview", "--schema=failures:structured"],
      import.meta.dirname,
    );
    expect(previewFailureSchema.code).toBe(0);
    const parsedPreviewFailureText = JSON.parse(previewFailureText.stdout) as {
      readonly failures: Record<string, unknown>;
    };
    const parsedPreviewFailureStructured = JSON.parse(
      previewFailureSchema.stdout,
    ) as {
      readonly failures: Record<string, unknown>;
    };
    expect(Object.keys(parsedPreviewFailureStructured.failures)).toEqual([
      "invalidOutput",
      "pageOutOfRange",
      "sourceLoadFailed",
      "buildFailed",
      "previewFailed",
      "writeFailed",
      "cancelled",
    ]);
    expect(parsedPreviewFailureText.failures).toEqual(
      parsedPreviewFailureStructured.failures,
    );

    const directory = await mkdtemp(join(tmpdir(), "pptxdk preview "));
    try {
      const source = fixture("preview deck.tsx");
      const defaultOutDir = join(directory, "preview deck-preview");

      const defaultResult = runNode([cli, "preview", source], directory);
      expect(defaultResult.code).toBe(0);
      expect(defaultResult.stderr).toBe("");
      expect(defaultResult.stdout).toContain(
        `Previewed 1 page(s) in ${defaultOutDir}`,
      );
      expect(defaultResult.stdout).toContain(
        `Page 1 (preview): ${join(defaultOutDir, "page-01.png")}`,
      );

      const defaultFiles = await readdir(defaultOutDir);
      expect(defaultFiles).toEqual(["page-01.png"]);

      const { previewFromSource } = await import("@officedk/pptxdk/node");
      const formal = await previewFromSource(source);
      expect(formal.pages[0]?.png).toBeInstanceOf(Uint8Array);
      expect(await readFile(join(defaultOutDir, "page-01.png"))).toEqual(
        Buffer.from(formal.pages[0]!.png!),
      );

      const customOutDir = join(directory, "custom", "frames");
      const customResult = await runInMemory(
        ["preview", source, "-o", customOutDir, "--output", "structured"],
        directory,
      );
      expect(customResult.code).toBe(0);
      expect(customResult.stderr).toBe("");
      expect(JSON.parse(customResult.stdout)).toEqual({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "data",
        variant: "previewed",
        data: {
          outputDir: customOutDir,
          pages: [
            {
              page: 1,
              id: "preview",
              output: join(customOutDir, "page-01.png"),
            },
          ],
          placeholders: [],
        },
      });
      expect(await readdir(customOutDir)).toEqual(["page-01.png"]);
      expect(await readFile(join(customOutDir, "page-01.png"))).toEqual(
        Buffer.from(formal.pages[0]!.png!),
      );
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("builds and previews async vanilla decks, JSX elements, and React Hooks components via --export/-e", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk dual "));
    try {
      const source = fixture("preview deck.tsx");
      const { previewFromSource } = await import("@officedk/pptxdk/node");
      const cases = [
        {
          exportName: "AsyncVanillaDeck",
          slideId: "async-vanilla",
          shapeName: "Async Vanilla Shape",
          flag: "--export",
        },
        {
          exportName: "JsxElementDeck",
          slideId: "jsx-element",
          shapeName: "JSX Element Shape",
          flag: "-e",
        },
        {
          exportName: "HookComponent",
          slideId: "hook-component",
          shapeName: "Hook: committed",
          flag: "--export",
        },
      ] as const;

      for (const item of cases) {
        const pptxOut = join(directory, `${item.exportName}.pptx`);
        const buildResult = runNode(
          [cli, "build", source, item.flag, item.exportName, "--out", pptxOut],
          directory,
        );
        expect(buildResult.code).toBe(0);
        const validated = await validatePptx(
          new Uint8Array(await readFile(pptxOut)),
        );
        expect(validated.errors).toEqual([]);
        expect(validated.slides).toHaveLength(1);
        expect(validated.slides[0]?.objects[0]).toMatchObject({
          name: item.shapeName,
        });

        const previewDir = join(directory, `${item.exportName}-preview`);
        const previewResult = runNode(
          [
            cli,
            "preview",
            source,
            item.flag,
            item.exportName,
            "--out-dir",
            previewDir,
          ],
          directory,
        );
        expect(previewResult.code).toBe(0);
        expect(previewResult.stderr).toBe("");
        expect(previewResult.stdout).toContain(
          `Page 1 (${item.slideId}): ${join(previewDir, "page-01.png")}`,
        );

        const formal = await previewFromSource(source, {
          exportName: item.exportName,
        });
        expect(await readdir(previewDir)).toEqual(["page-01.png"]);
        expect(await readFile(join(previewDir, "page-01.png"))).toEqual(
          Buffer.from(formal.pages[0]!.png!),
        );
      }
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  }, 30_000);

  it("previews NodeNext relative extension fallbacks and reports sourceLoadFailed on missing target via pptxdk preview", async () => {
    const directory = await mkdtemp(
      join(tmpdir(), "pptxdk-cli-nodenext-preview-"),
    );
    try {
      await linkWorkspacePackages(directory);

      await mkdir(join(directory, "src/slides"), { recursive: true });
      await writeFile(
        join(directory, "src/copy.ts"),
        [
          'import { readFileSync } from "node:fs";',
          'import { defineTheme, font } from "@officedk/pptxdk";',
          'export const headline = "Preview NodeNext TS";',
          `const jost = font("Jost", [{ weight: 400, data: readFileSync(new URL(${JSON.stringify(jostFontUrl)})) }], { substitute: true });`,
          'export const previewTheme = defineTheme({ name: "PreviewNodeNext", fonts: { major: jost, minor: jost } });',
          "",
        ].join("\n"),
      );
      await writeFile(
        join(directory, "src/slides/cover.tsx"),
        [
          'import { Shape, Slide } from "@officedk/pptxdk/react";',
          'import { headline } from "../copy.js";',
          "export function CoverSlide() {",
          "  return (",
          '    <Slide id="cover">',
          '      <Shape id="cover-box" style={{ position: "absolute", left: 16, top: 16, width: 220, height: 48 }}>{headline}</Shape>',
          "    </Slide>",
          "  );",
          "}",
          "",
        ].join("\n"),
      );
      const entry = join(directory, "src/deck.tsx");
      await writeFile(
        entry,
        [
          'import { Deck } from "@officedk/pptxdk/react";',
          'import { previewTheme } from "./copy.js";',
          'import { CoverSlide } from "./slides/cover.js";',
          "export default (",
          "  <Deck width={320} height={180} theme={previewTheme}>",
          "    <CoverSlide />",
          "  </Deck>",
          ");",
          "",
        ].join("\n"),
      );

      const outDir = join(directory, "preview-out");
      const previewResult = runNode(
        [cli, "preview", entry, "--out-dir", outDir, "--output", "structured"],
        directory,
      );
      expect(previewResult.code, previewResult.stderr).toBe(0);
      expect(previewResult.stderr).toBe("");
      expect(JSON.parse(previewResult.stdout)).toMatchObject({
        command: "preview",
        kind: "data",
        variant: "previewed",
        data: {
          outputDir: outDir,
          pages: [
            { page: 1, id: "cover", output: join(outDir, "page-01.png") },
          ],
        },
      });
      const pngBytes = await readFile(join(outDir, "page-01.png"));
      expect(pngBytes.byteLength).toBeGreaterThan(0);

      const missingTargetEntry = join(directory, "src/missing-target.tsx");
      await writeFile(
        missingTargetEntry,
        'import "./does-not-exist.js";\nexport default {};\n',
      );
      const badOutDir = join(directory, "never-created-preview");
      const badResult = runNode(
        [
          cli,
          "preview",
          missingTargetEntry,
          "--out-dir",
          badOutDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(badResult.code).toBe(1);
      expect(badResult.stdout).toBe("");
      expect(JSON.parse(badResult.stderr)).toMatchObject({
        command: "preview",
        kind: "failure",
        variant: "sourceLoadFailed",
      });
      expect(existsSync(badOutDir)).toBe(false);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  }, 30_000);

  it("pads page filenames based on total slide count and preserves slide ids with spaces and slashes", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk paging "));
    try {
      const source = fixture("multi-slide.ts");

      const specialDir = join(directory, "special");
      const specialResult = await runInMemory(
        [
          "preview",
          source,
          "--export",
          "SpecialIdDeck",
          "--out-dir",
          specialDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(specialResult.code).toBe(0);
      expect(specialResult.stderr).toBe("");
      expect(JSON.parse(specialResult.stdout)).toEqual({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "data",
        variant: "previewed",
        data: {
          outputDir: specialDir,
          pages: [
            {
              page: 1,
              id: "sec 1/intro",
              output: join(specialDir, "page-01.png"),
            },
            {
              page: 2,
              id: "sec 2/summary",
              output: join(specialDir, "page-02.png"),
            },
          ],
          placeholders: [],
        },
      });
      expect((await readdir(specialDir)).toSorted()).toEqual([
        "page-01.png",
        "page-02.png",
      ]);

      const hundredDir = join(directory, "hundred");
      const hundredResult = await runInMemory(
        [
          "preview",
          source,
          "-e",
          "HundredPageDeck",
          "-o",
          hundredDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(hundredResult.code).toBe(0);
      const parsedHundred = JSON.parse(hundredResult.stdout) as {
        readonly data: {
          readonly pages: ReadonlyArray<{
            readonly page: number;
            readonly id: string;
            readonly output: string;
          }>;
        };
      };
      expect(parsedHundred.data.pages).toHaveLength(100);
      expect(parsedHundred.data.pages[0]).toEqual({
        page: 1,
        id: "slide-1",
        output: join(hundredDir, "page-001.png"),
      });
      expect(parsedHundred.data.pages[99]).toEqual({
        page: 100,
        id: "slide-100",
        output: join(hundredDir, "page-100.png"),
      });
      const files = (await readdir(hundredDir)).toSorted();
      expect(files).toHaveLength(100);
      expect(files[0]).toBe("page-001.png");
      expect(files[99]).toBe("page-100.png");
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("writes successful sibling pages atomically, preserves stale failed PNGs and unrelated files, and reports previewFailed", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk partial "));
    try {
      const source = fixture("partial-failure-preview.tsx");
      const outDir = join(directory, "preview-out");
      await mkdir(outDir, { recursive: true });
      await writeFile(join(outDir, "page-02.png"), "stale-png");
      await writeFile(join(outDir, "notes.txt"), "keep-me");

      const structured = await runInMemory(
        ["preview", source, "--out-dir", outDir, "--output", "structured"],
        directory,
      );
      expect(structured.code).toBe(1);
      expect(structured.stdout).toBe("");
      expect(JSON.parse(structured.stderr)).toEqual({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "failure",
        variant: "previewFailed",
        data: {
          outputDir: outDir,
          pages: [
            {
              page: 1,
              id: "warn-ok",
              output: join(outDir, "page-01.png"),
            },
            {
              page: 3,
              id: "good-sibling",
              output: join(outDir, "page-03.png"),
            },
          ],
          placeholders: [],
          errors: [
            {
              code: "preview-corrupt-image",
              page: 2,
              path: "deck/slide[bad-image]/image[corrupt-img]",
              field: "src",
              format: "png",
              message: expect.stringContaining("PNG"),
            },
          ],
        },
      });

      const { previewFromSource } = await import("@officedk/pptxdk/node");
      const formal = await previewFromSource(source);
      expect(await readFile(join(outDir, "page-01.png"))).toEqual(
        Buffer.from(formal.pages[0]!.png!),
      );
      expect(await readFile(join(outDir, "page-03.png"))).toEqual(
        Buffer.from(formal.pages[2]!.png!),
      );
      expect(await readFile(join(outDir, "page-02.png"), "utf8")).toBe(
        "stale-png",
      );
      expect(await readFile(join(outDir, "notes.txt"), "utf8")).toBe("keep-me");
      expect((await readdir(outDir)).toSorted()).toEqual([
        "notes.txt",
        "page-01.png",
        "page-02.png",
        "page-03.png",
      ]);

      const textResult = runNode(
        [cli, "preview", source, "--out-dir", outDir],
        directory,
      );
      expect(textResult.code).toBe(1);
      expect(textResult.stdout).toBe("");
      expect(textResult.stderr).not.toContain("Warning");
      expect(textResult.stderr).toContain("Preview failed:");
      expect(textResult.stderr).toContain(
        "Page 2 deck/slide[bad-image]/image[corrupt-img] (src) [preview-corrupt-image]:",
      );
      expect(textResult.stderr).toContain("Written pages:");
      expect(textResult.stderr).toContain(
        `Page 1 (warn-ok): ${join(outDir, "page-01.png")}`,
      );
      expect(textResult.stderr).toContain(
        `Page 3 (good-sibling): ${join(outDir, "page-03.png")}`,
      );
      expect(textResult.stderr).not.toContain("Page 2 (bad-image)");
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("rejects non-directory outDir with invalidOutput, avoids premature mkdir on failures, and reports writeFailed", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk preview errors "));
    try {
      const missingEntryCheck = await runInMemory(["preview"], directory);
      expect(missingEntryCheck.code).toBe(2);
      expect(JSON.parse(missingEntryCheck.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "preview",
        kind: "usageFailure",
        helpArgv: ["pptxdk", "preview", "--help"],
        issues: [{ code: "missingRequiredField", field: "entry" }],
      });

      const source = fixture("preview deck.tsx");
      const regularFile = join(directory, "existing-file.txt");
      await writeFile(regularFile, "not a directory");
      const danglingLink = join(directory, "dangling-link");
      await symlink(join(directory, "missing-target"), danglingLink);
      const loopLink = join(directory, "loop-dir");
      await symlink("loop-dir", loopLink);

      const fileOutDir = await runInMemory(
        ["preview", source, "--out-dir", regularFile],
        directory,
      );
      expect(fileOutDir.code).toBe(2);
      expect(fileOutDir.stdout).toBe("");
      expect(fileOutDir.stderr).toBe(
        `Output directory cannot be a non-directory path: ${regularFile}\n`,
      );
      expect(await readFile(regularFile, "utf8")).toBe("not a directory");

      const loopTextOutDir = await runInMemory(
        ["preview", source, "--out-dir", loopLink],
        directory,
      );
      expect(loopTextOutDir.code).toBe(2);
      expect(loopTextOutDir.stdout).toBe("");
      expect(loopTextOutDir.stderr).toBe(
        `Output directory cannot be a non-directory path: ${loopLink}\n`,
      );

      for (const invalidTarget of [
        danglingLink,
        loopLink,
        source,
        join(regularFile, "child"),
      ]) {
        const result = await runInMemory(
          [
            "preview",
            source,
            "--out-dir",
            invalidTarget,
            "--output",
            "structured",
          ],
          directory,
        );
        expect(result.code).toBe(2);
        expect(result.stdout).toBe("");
        expect(JSON.parse(result.stderr)).toEqual({
          schemaVersion: "3",
          command: "preview",
          outputMode: "structured",
          kind: "failure",
          variant: "invalidOutput",
          data: {
            entry: source,
            output: invalidTarget,
          },
        });
      }

      const tooLongOutDir = join(directory, "x".repeat(300));
      const tooLongResult = await runInMemory(
        [
          "preview",
          source,
          "--out-dir",
          tooLongOutDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(tooLongResult.code).toBe(1);
      expect(tooLongResult.stdout).toBe("");
      expect(JSON.parse(tooLongResult.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "failure",
        variant: "writeFailed",
        data: {
          output: tooLongOutDir,
        },
      });

      const missingSourceOutDir = join(directory, "no-dir-on-source-fail");
      const sourceFailure = await runInMemory(
        [
          "preview",
          source,
          "--export",
          "MissingExport",
          "--out-dir",
          missingSourceOutDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(sourceFailure.code).toBe(1);
      expect(sourceFailure.stdout).toBe("");
      expect(JSON.parse(sourceFailure.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "failure",
        variant: "sourceLoadFailed",
        data: { message: expect.stringContaining("MissingExport") },
      });
      expect(existsSync(missingSourceOutDir)).toBe(false);

      const brokenOutDir = join(directory, "no-dir-on-build-fail");
      const buildFailure = await runInMemory(
        [
          "preview",
          fixture("broken deck.tsx"),
          "--out-dir",
          brokenOutDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(buildFailure.code).toBe(1);
      expect(buildFailure.stdout).toBe("");
      expect(JSON.parse(buildFailure.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "failure",
        variant: "buildFailed",
        data: {
          diagnostics: [
            {
              path: "deck/slide[broken]/shape[broken-shape]",
              field: "style.width",
              code: "invalid-style",
              message: expect.any(String),
            },
          ],
        },
      });
      expect(existsSync(brokenOutDir)).toBe(false);

      // Pre-create page-01.png as a subdirectory inside a valid outDir so rename fails with EISDIR even as root.
      const writeFailOutDir = join(directory, "write-fail-out");
      const blockingPageDir = join(writeFailOutDir, "page-01.png");
      await mkdir(blockingPageDir, { recursive: true });

      const textWriteFailure = await runInMemory(
        ["preview", source, "--out-dir", writeFailOutDir],
        directory,
      );
      expect(textWriteFailure.code).toBe(1);
      expect(textWriteFailure.stdout).toBe("");
      expect(textWriteFailure.stderr).toContain(
        `Failed to write preview image to ${blockingPageDir}:`,
      );
      expect(await readdir(writeFailOutDir)).toEqual(["page-01.png"]);

      const structuredWriteFailure = await runInMemory(
        [
          "preview",
          source,
          "--out-dir",
          writeFailOutDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(structuredWriteFailure.code).toBe(1);
      expect(structuredWriteFailure.stdout).toBe("");
      expect(JSON.parse(structuredWriteFailure.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "failure",
        variant: "writeFailed",
        data: {
          output: blockingPageDir,
          message: expect.any(String),
        },
      });
      expect(await readdir(writeFailOutDir)).toEqual(["page-01.png"]);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("prints font identity and missing characters in default text mode for preview font failures", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk-cli-preview-font-"));
    try {
      const missingWeight = await runInMemory(
        [
          "preview",
          fixture("font-failure-deck.tsx"),
          "--export",
          "MissingFontWeightDeck",
          "--out-dir",
          join(directory, "weight-preview"),
        ],
        directory,
      );
      expect(missingWeight.code).toBe(1);
      expect(missingWeight.stdout).toBe("");
      expect(missingWeight.stderr).toContain("Build failed:");
      expect(missingWeight.stderr).toContain(
        "deck/slide[missing-weight]/text[headline] [font-unavailable]:",
      );
      expect(missingWeight.stderr).toContain("Jost 600 normal");

      const missingGlyph = await runInMemory(
        [
          "preview",
          fixture("font-failure-deck.tsx"),
          "--export",
          "MissingGlyphDeck",
          "--out-dir",
          join(directory, "glyph-preview"),
        ],
        directory,
      );
      expect(missingGlyph.code).toBe(1);
      expect(missingGlyph.stdout).toBe("");
      expect(missingGlyph.stderr).toContain("Build failed:");
      expect(missingGlyph.stderr).toContain(
        "deck/slide[missing-glyph]/text[glyph-text] [font-unavailable]:",
      );
      expect(missingGlyph.stderr).toContain("Jost 400 normal");
      expect(missingGlyph.stderr).toContain("汉");
      expect(missingGlyph.stderr).toContain("字");
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("connects pre-aborted signals and SIGINT during preview to cancelled exit status 130 without creating outDir", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk preview cancel "));
    try {
      const preAborted = new AbortController();
      preAborted.abort(new Error("aborted before preview"));
      const preAbortOutDir = join(directory, "pre-abort-preview");
      const structuredCancelled = await runInMemory(
        [
          "preview",
          fixture("preview deck.tsx"),
          "--out-dir",
          preAbortOutDir,
          "--output",
          "structured",
        ],
        directory,
        preAborted.signal,
      );
      expect(structuredCancelled.code).toBe(130);
      expect(structuredCancelled.stdout).toBe("");
      expect(JSON.parse(structuredCancelled.stderr)).toEqual({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "failure",
        variant: "cancelled",
        data: {},
      });
      expect(existsSync(preAbortOutDir)).toBe(false);

      const renderOutDir = join(directory, "cancelled-render-preview");
      const renderChild = spawn(
        process.execPath,
        [
          cli,
          "preview",
          fixture("cancelled deck.tsx"),
          "--out-dir",
          renderOutDir,
        ],
        {
          cwd: directory,
          stdio: ["ignore", "pipe", "pipe"],
        },
      );
      let renderStdout = "";
      let renderStderr = "";
      let renderInterrupted = false;
      renderChild.stdout.setEncoding("utf8");
      renderChild.stderr.setEncoding("utf8");
      renderChild.stdout.on("data", (chunk: string) => {
        renderStdout += chunk;
        if (
          !renderInterrupted &&
          renderStdout.includes("__pptxdk_cancel_ready__")
        ) {
          renderInterrupted = true;
          renderChild.kill("SIGINT");
        }
      });
      renderChild.stderr.on("data", (chunk: string) => {
        renderStderr += chunk;
      });
      const renderCode = await waitForClose(renderChild);
      expect(renderCode).toBe(130);
      expect(renderStderr).toBe("Deck preview cancelled\n");
      expect(existsSync(renderOutDir)).toBe(false);

      const loadOutDir = join(directory, "cancelled-load-preview");
      const loadChild = spawn(
        process.execPath,
        [
          cli,
          "preview",
          fixture("source-load-cli-cancelled.tsx"),
          "--out-dir",
          loadOutDir,
        ],
        {
          cwd: directory,
          stdio: ["ignore", "pipe", "pipe"],
        },
      );
      let loadStdout = "";
      let loadStderr = "";
      let loadInterrupted = false;
      loadChild.stdout.setEncoding("utf8");
      loadChild.stderr.setEncoding("utf8");
      loadChild.stdout.on("data", (chunk: string) => {
        loadStdout += chunk;
        if (
          !loadInterrupted &&
          loadStdout.includes("__pptxdk_source_load_cancel_ready__")
        ) {
          loadInterrupted = true;
          loadChild.kill("SIGINT");
        }
      });
      loadChild.stderr.on("data", (chunk: string) => {
        loadStderr += chunk;
      });
      const loadCode = await waitForClose(loadChild);
      expect(loadCode).toBe(130);
      expect(loadStderr).toBe("Deck preview cancelled\n");
      expect(loadStderr).not.toContain("Failed to load deck source");
      expect(existsSync(loadOutDir)).toBe(false);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("selects deduplicated ascending pages via --pages/-p and documents the option in help and contract schema", async () => {
    const previewHelp = await runInMemory(
      ["preview", "-h"],
      import.meta.dirname,
    );
    expect(previewHelp.code).toBe(0);
    expect(previewHelp.stdout).toContain("--pages");
    expect(previewHelp.stdout).toContain("-p");

    const previewInputSchema = await runInMemory(
      ["preview", "--schema=input"],
      import.meta.dirname,
    );
    expect(previewInputSchema.code).toBe(0);
    expect(JSON.parse(previewInputSchema.stdout)).toMatchObject({
      kind: "input",
      schemaVersion: "6",
      command: "preview",
      fields: expect.arrayContaining([
        expect.objectContaining({
          kind: "valueOption",
          longOption: "--pages",
          shortAlias: "-p",
          key: "pages",
          required: false,
        }),
      ]),
      input: {
        inputSchema: {
          properties: {
            pages: { type: "string", minLength: 1 },
          },
        },
        outputSchema: {
          properties: {
            pages: {
              type: "array",
              minItems: 1,
              items: { type: "integer", exclusiveMinimum: 0 },
            },
          },
        },
      },
    });

    const directory = await mkdtemp(join(tmpdir(), "pptxdk select-pages "));
    try {
      const source = fixture("multi-slide.ts");
      const outDir = join(directory, "selected");

      const result = await runInMemory(
        [
          "preview",
          source,
          "-e",
          "SixPageDeck",
          "-p",
          "5,3-5,1",
          "-o",
          outDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(result.code).toBe(0);
      expect(result.stderr).toBe("");
      expect(JSON.parse(result.stdout)).toEqual({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "data",
        variant: "previewed",
        data: {
          outputDir: outDir,
          pages: [
            { page: 1, id: "six-1", output: join(outDir, "page-01.png") },
            { page: 3, id: "six-3", output: join(outDir, "page-03.png") },
            { page: 4, id: "six-4", output: join(outDir, "page-04.png") },
            { page: 5, id: "six-5", output: join(outDir, "page-05.png") },
          ],
          placeholders: [],
        },
      });
      expect((await readdir(outDir)).toSorted()).toEqual([
        "page-01.png",
        "page-03.png",
        "page-04.png",
        "page-05.png",
      ]);

      const { previewFromSource } = await import("@officedk/pptxdk/node");
      const formal = await previewFromSource(source, {
        exportName: "SixPageDeck",
        pages: [1, 3, 4, 5],
      });
      for (const pageResult of formal.pages) {
        expect(
          await readFile(
            join(
              outDir,
              `page-${String(pageResult.page).padStart(2, "0")}.png`,
            ),
          ),
        ).toEqual(Buffer.from(pageResult.png!));
      }

      const cliOutDir = join(directory, "cli-selected");
      const cliResult = runNode(
        [
          cli,
          "preview",
          source,
          "--export",
          "SixPageDeck",
          "--pages",
          "5,3-5,1",
          "--out-dir",
          cliOutDir,
        ],
        directory,
      );
      expect(cliResult.code).toBe(0);
      expect(cliResult.stderr).toBe("");
      expect(cliResult.stdout).toContain(`Previewed 4 page(s) in ${cliOutDir}`);
      expect((await readdir(cliOutDir)).toSorted()).toEqual([
        "page-01.png",
        "page-03.png",
        "page-04.png",
        "page-05.png",
      ]);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("rejects invalid --pages syntax at validation time with exit code 2 without loading source or touching outDir", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk invalid-pages "));
    try {
      const brokenSyntaxEntry = join(directory, "broken-syntax.tsx");
      await writeFile(brokenSyntaxEntry, "export default <Deck << broken;");
      const missingEntry = join(directory, "does-not-exist.tsx");

      const preservedDir = join(directory, "preserved-out");
      await mkdir(preservedDir, { recursive: true });
      await writeFile(join(preservedDir, "page-01.png"), "existing-page-1");
      await writeFile(join(preservedDir, "manifest.json"), '{"keep":true}');

      const nonExistentOutDir = join(directory, "never-created-out");

      const invalidSpecs = [
        "",
        "0",
        "00",
        "5-3",
        "0-2",
        "abc",
        "1.5",
        "-1",
        "1,",
        ",1",
        "1,,2",
        "1, 2",
      ] as const;

      for (const spec of invalidSpecs) {
        const result = await runInMemory(
          ["preview", missingEntry, "-p", spec, "--out-dir", nonExistentOutDir],
          directory,
        );
        expect(result.code).toBe(2);
        expect(result.stdout).toBe("");
        expect(JSON.parse(result.stderr)).toMatchObject({
          schemaVersion: "3",
          command: "preview",
          kind: "usageFailure",
          helpArgv: ["pptxdk", "preview", "--help"],
        });
        expect(existsSync(nonExistentOutDir)).toBe(false);
      }

      const syntaxCases = [
        { entry: missingEntry, spec: "0" },
        { entry: brokenSyntaxEntry, spec: "5-3" },
      ] as const;

      for (const item of syntaxCases) {
        const cliResult = runNode(
          [cli, "preview", item.entry, "-p", item.spec, "-o", preservedDir],
          directory,
        );
        expect(cliResult.code).toBe(2);
        expect(cliResult.stdout).toBe("");
        expect(JSON.parse(cliResult.stderr)).toMatchObject({
          schemaVersion: "3",
          command: "preview",
          kind: "usageFailure",
          helpArgv: ["pptxdk", "preview", "--help"],
        });
      }

      expect((await readdir(preservedDir)).toSorted()).toEqual([
        "manifest.json",
        "page-01.png",
      ]);
      expect(await readFile(join(preservedDir, "page-01.png"), "utf8")).toBe(
        "existing-page-1",
      );
      expect(await readFile(join(preservedDir, "manifest.json"), "utf8")).toBe(
        '{"keep":true}',
      );
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("zero-pads selected page 3 of a 120-page deck to page-003.png and preserves unrelated and unselected files", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk 120-pages "));
    try {
      const source = fixture("multi-slide.ts");
      const outDir = join(directory, "preview-120");
      await mkdir(outDir, { recursive: true });

      const page1Bytes = Buffer.from([0x89, 0x50, 0x4e, 0x47, 1, 2, 3]);
      const page120Bytes = Buffer.from([0x89, 0x50, 0x4e, 0x47, 9, 8, 7]);
      const manifestBytes = Buffer.from('{"existing":true}\n', "utf8");
      await writeFile(join(outDir, "page-001.png"), page1Bytes);
      await writeFile(join(outDir, "page-120.png"), page120Bytes);
      await writeFile(join(outDir, "manifest.json"), manifestBytes);

      const result = runNode(
        [
          cli,
          "preview",
          source,
          "-e",
          "OneTwentyPageDeck",
          "-p",
          "3",
          "-o",
          outDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(result.code).toBe(0);
      expect(result.stderr).toBe("");
      expect(JSON.parse(result.stdout)).toEqual({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "data",
        variant: "previewed",
        data: {
          outputDir: outDir,
          pages: [
            {
              page: 3,
              id: "deck-120-slide-3",
              output: join(outDir, "page-003.png"),
            },
          ],
          placeholders: [],
        },
      });

      const { previewFromSource } = await import("@officedk/pptxdk/node");
      const formal = await previewFromSource(source, {
        exportName: "OneTwentyPageDeck",
        pages: [3],
      });
      expect(formal.pages).toHaveLength(1);
      expect(formal.pages[0]?.page).toBe(3);
      expect(formal.pages[0]?.id).toBe("deck-120-slide-3");
      expect(await readFile(join(outDir, "page-003.png"))).toEqual(
        Buffer.from(formal.pages[0]!.png!),
      );

      expect((await readdir(outDir)).toSorted()).toEqual([
        "manifest.json",
        "page-001.png",
        "page-003.png",
        "page-120.png",
      ]);
      expect(await readFile(join(outDir, "page-001.png"))).toEqual(page1Bytes);
      expect(await readFile(join(outDir, "page-120.png"))).toEqual(
        page120Bytes,
      );
      expect(await readFile(join(outDir, "manifest.json"))).toEqual(
        manifestBytes,
      );
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("reports pageOutOfRange with exit code 2 and zero writes when any requested page exceeds totalSlides", async () => {
    const failureSchema = await runInMemory(
      ["preview", "--schema=failures:structured"],
      import.meta.dirname,
    );
    expect(failureSchema.code).toBe(0);
    expect(JSON.parse(failureSchema.stdout)).toMatchObject({
      kind: "failures",
      command: "preview",
      failures: {
        pageOutOfRange: {
          exitCode: 2,
          outputSchema: {
            required: ["requestedPages", "totalSlides"],
          },
        },
      },
    });

    const directory = await mkdtemp(join(tmpdir(), "pptxdk out-of-range "));
    try {
      const source = fixture("multi-slide.ts");
      const missingOutDir = join(directory, "never-created-range");

      const structured = await runInMemory(
        [
          "preview",
          source,
          "-e",
          "SixPageDeck",
          "-p",
          "1,3,8",
          "-o",
          missingOutDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(structured.code).toBe(2);
      expect(structured.stdout).toBe("");
      expect(JSON.parse(structured.stderr)).toEqual({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "failure",
        variant: "pageOutOfRange",
        data: {
          requestedPages: [1, 3, 8],
          totalSlides: 6,
        },
      });
      expect(existsSync(missingOutDir)).toBe(false);

      const existingOutDir = join(directory, "existing-range-out");
      await mkdir(existingOutDir, { recursive: true });
      const oldPage1 = Buffer.from("old-page-1");
      const oldPage3 = Buffer.from("old-page-3");
      const keepFile = Buffer.from("keep-unrelated");
      await writeFile(join(existingOutDir, "page-01.png"), oldPage1);
      await writeFile(join(existingOutDir, "page-03.png"), oldPage3);
      await writeFile(join(existingOutDir, "keep.txt"), keepFile);

      const textResult = runNode(
        [
          cli,
          "preview",
          source,
          "-e",
          "SixPageDeck",
          "-p",
          "5,1,8,3",
          "-o",
          existingOutDir,
        ],
        directory,
      );
      expect(textResult.code).toBe(2);
      expect(textResult.stdout).toBe("");
      expect(textResult.stderr).toBe(
        "Requested pages (1, 3, 5, 8) exceed total slides (6)\n",
      );
      expect((await readdir(existingOutDir)).toSorted()).toEqual([
        "keep.txt",
        "page-01.png",
        "page-03.png",
      ]);
      expect(await readFile(join(existingOutDir, "page-01.png"))).toEqual(
        oldPage1,
      );
      expect(await readFile(join(existingOutDir, "page-03.png"))).toEqual(
        oldPage3,
      );
      expect(await readFile(join(existingOutDir, "keep.txt"))).toEqual(
        keepFile,
      );
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("runs full-deck solve before page selection so unselected build errors still return buildFailed without writing selected pages", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk solve-first "));
    try {
      const source = fixture("broken deck.tsx");
      const missingOutDir = join(directory, "uncreated-build-fail-out");

      const structured = await runInMemory(
        [
          "preview",
          source,
          "-e",
          "UnselectedPageBrokenDeck",
          "-p",
          "1",
          "-o",
          missingOutDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(structured.code).toBe(1);
      expect(structured.stdout).toBe("");
      expect(JSON.parse(structured.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "failure",
        variant: "buildFailed",
        data: {
          diagnostics: [
            {
              path: "deck/slide[broken-unselected]/shape[broken-unselected-shape]",
              field: "style.width",
              code: "invalid-style",
              message: expect.any(String),
            },
          ],
        },
      });
      expect(existsSync(missingOutDir)).toBe(false);

      const existingOutDir = join(directory, "existing-build-fail-out");
      await mkdir(existingOutDir, { recursive: true });
      const keepBytes = Buffer.from("keep-me");
      await writeFile(join(existingOutDir, "keep.txt"), keepBytes);

      const textResult = runNode(
        [
          cli,
          "preview",
          source,
          "-e",
          "UnselectedPageBrokenDeck",
          "--pages",
          "1",
          "--out-dir",
          existingOutDir,
        ],
        directory,
      );
      expect(textResult.code).toBe(1);
      expect(textResult.stdout).toBe("");
      expect(textResult.stderr).toContain("Build failed:");
      expect(textResult.stderr).toContain(
        "deck/slide[broken-unselected]/shape[broken-unselected-shape] (style.width) [invalid-style]:",
      );
      expect(await readdir(existingOutDir)).toEqual(["keep.txt"]);
      expect(await readFile(join(existingOutDir, "keep.txt"))).toEqual(
        keepBytes,
      );
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("shares embedFonts, target, and page-number domains with SDK schemas and never loads @resvg/resvg-js during build", async () => {
    const buildInputSchema = await runInMemory(
      ["build", "--schema=input"],
      import.meta.dirname,
    );
    expect(buildInputSchema.code).toBe(0);
    const parsedBuildInput = JSON.parse(buildInputSchema.stdout) as {
      readonly input: {
        readonly inputSchema: {
          readonly properties: {
            readonly target: { readonly enum: readonly string[] };
            readonly embedFonts: { readonly enum: readonly string[] };
          };
        };
      };
    };
    expect(parsedBuildInput.input.inputSchema.properties.target.enum).toEqual([
      "transitional",
      "baseline-only",
    ]);
    expect(
      parsedBuildInput.input.inputSchema.properties.embedFonts.enum,
    ).toEqual(["full", "subset"]);

    const previewInputSchema = await runInMemory(
      ["preview", "--schema=input"],
      import.meta.dirname,
    );
    expect(previewInputSchema.code).toBe(0);
    const parsedPreviewInput = JSON.parse(previewInputSchema.stdout) as {
      readonly input: {
        readonly outputSchema: {
          readonly properties: {
            readonly pages: {
              readonly items: Record<string, unknown>;
            };
          };
        };
      };
    };
    const expectedPageSchema = previewPageNumberSchema.toJSONSchema({
      target: "draft-2020-12",
    });
    expect(
      parsedPreviewInput.input.outputSchema.properties.pages.items,
    ).toMatchObject({
      type: expectedPageSchema.type,
      exclusiveMinimum: expectedPageSchema.exclusiveMinimum,
    });

    // Reject unsafe integer page numbers that fail SDK previewPageNumberSchema.
    const unsafePageResult = await runInMemory(
      ["preview", fixture("multi-slide.ts"), "-p", "9007199254740992"],
      import.meta.dirname,
    );
    expect(unsafePageResult.code).toBe(2);

    // Running CLI `build` must never load @resvg/resvg-js even though CLI imports the public preview schemas.
    const directory = await mkdtemp(join(tmpdir(), "pptxdk cli-isolation "));
    try {
      const cliRoot = join(import.meta.dirname, "../..");
      const outPath = join(directory, "isolated.pptx");
      const script = `
import { registerHooks } from "node:module";

registerHooks({
  resolve(specifier, context, nextResolve) {
    if (specifier.includes("@resvg/resvg-js")) {
      throw new Error("CLI build loaded forbidden @resvg/resvg-js: " + specifier);
    }
    return nextResolve(specifier, context);
  },
});

const { runCli } = await import("./src/cli-commands.ts");
const code = await runCli({
  argv: ["node", "pptxdk", "build", ${JSON.stringify(fixture("source deck.tsx"))}, "--out", ${JSON.stringify(outPath)}],
  cwd: ${JSON.stringify(directory)},
  write: () => {},
});
if (code !== 0) {
  throw new Error("CLI build exited with code " + code);
}
process.stdout.write("ok");
`;
      const child = runNode(
        ["--conditions=source", "--input-type=module", "--eval", script],
        cliRoot,
      );
      expect(child.code).toBe(0);
      expect(child.stdout).toBe("ok");
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("reports external image placeholders in previewed output and handles missing vs substitute font previews", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk preview-fonts "));
    try {
      const source = fixture("preview deck.tsx");
      const extOutDir = join(directory, "external-placeholders");
      const extStructured = await runInMemory(
        [
          "preview",
          source,
          "-e",
          "ExternalPlaceholderDeck",
          "-o",
          extOutDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(extStructured.code).toBe(0);
      expect(extStructured.stderr).toBe("");
      expect(JSON.parse(extStructured.stdout)).toEqual({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "data",
        variant: "previewed",
        data: {
          outputDir: extOutDir,
          pages: [
            {
              page: 1,
              id: "external-slide",
              output: join(extOutDir, "page-01.png"),
            },
          ],
          placeholders: [
            {
              id: "hero-external",
              path: "deck/slide[external-slide]/image[hero-external]",
              url: "https://cdn.example.com/cli-hero.png",
            },
          ],
        },
      });

      const extText = await runInMemory(
        [
          "preview",
          source,
          "-e",
          "ExternalPlaceholderDeck",
          "-o",
          join(directory, "external-text"),
        ],
        directory,
      );
      expect(extText.code).toBe(0);
      expect(extText.stdout).toContain(
        "Placeholder deck/slide[external-slide]/image[hero-external]: https://cdn.example.com/cli-hero.png",
      );

      // Fixed-region unembedded font builds PPTX cleanly, then fails preview on the text slide while rendering blank sibling.
      const builtUnembedded = join(directory, "unembedded.pptx");
      const buildUnembedded = await runInMemory(
        [
          "build",
          source,
          "-e",
          "UnembeddedFontPreviewDeck",
          "-o",
          builtUnembedded,
        ],
        directory,
      );
      expect(buildUnembedded.code).toBe(0);

      const missingFontOutDir = join(directory, "missing-font-preview");
      const missingFontStructured = await runInMemory(
        [
          "preview",
          source,
          "-e",
          "UnembeddedFontPreviewDeck",
          "-o",
          missingFontOutDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(missingFontStructured.code).toBe(1);
      expect(missingFontStructured.stdout).toBe("");
      expect(JSON.parse(missingFontStructured.stderr)).toEqual({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "failure",
        variant: "previewFailed",
        data: {
          outputDir: missingFontOutDir,
          pages: [
            {
              page: 2,
              id: "blank-sibling",
              output: join(missingFontOutDir, "page-02.png"),
            },
          ],
          placeholders: [],
          errors: [
            {
              code: "preview-missing-font",
              page: 1,
              path: "deck/slide[font-missing-page]/text[unbundled-label]",
              font: {
                family: "Unbundled Sans",
                weight: 400,
                style: "normal",
              },
              message: expect.any(String),
            },
          ],
        },
      });
      expect(await readdir(missingFontOutDir)).toEqual(["page-02.png"]);

      const missingFontText = await runInMemory(
        [
          "preview",
          source,
          "-e",
          "UnembeddedFontPreviewDeck",
          "-o",
          join(directory, "missing-font-text"),
        ],
        directory,
      );
      expect(missingFontText.code).toBe(1);
      expect(missingFontText.stderr).toContain(
        "Page 1 deck/slide[font-missing-page]/text[unbundled-label] [preview-missing-font]:",
      );

      // Providing substitute font bytes renders all pages cleanly.
      const subFontOutDir = join(directory, "substitute-font-preview");
      const subFontResult = await runInMemory(
        [
          "preview",
          source,
          "-e",
          "SubstituteFontPreviewDeck",
          "-o",
          subFontOutDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(subFontResult.code).toBe(0);
      expect(subFontResult.stderr).toBe("");
      expect(JSON.parse(subFontResult.stdout)).toEqual({
        schemaVersion: "3",
        command: "preview",
        outputMode: "structured",
        kind: "data",
        variant: "previewed",
        data: {
          outputDir: subFontOutDir,
          pages: [
            {
              page: 1,
              id: "font-missing-page",
              output: join(subFontOutDir, "page-01.png"),
            },
            {
              page: 2,
              id: "blank-sibling",
              output: join(subFontOutDir, "page-02.png"),
            },
          ],
          placeholders: [],
        },
      });
      expect((await readdir(subFontOutDir)).toSorted()).toEqual([
        "page-01.png",
        "page-02.png",
      ]);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });
});

describe("pptxdk CLI codegen", () => {
  it("exposes codegen help, shared text/structured contract schemas, mutual exclusion, and invalidOutput checks", async () => {
    const rootHelp = await runInMemory(["--help"], import.meta.dirname);
    expect(rootHelp.code).toBe(0);
    expect(rootHelp.stdout).toContain("codegen");

    const codegenHelp = await runInMemory(
      ["codegen", "-h"],
      import.meta.dirname,
    );
    expect(codegenHelp.code).toBe(0);
    expect(codegenHelp.stderr).toBe("");
    expect(codegenHelp.stdout).toContain("pptxdk codegen [--output <mode>]");
    expect(codegenHelp.stdout).toContain("--target");
    expect(codegenHelp.stdout).toContain("-t");
    expect(codegenHelp.stdout).toContain("--runtime");
    expect(codegenHelp.stdout).toContain("--out-dir");
    expect(codegenHelp.stdout).toContain("--out-zip");
    expect(codegenHelp.stdout).toContain("Constraints");
    expect(codegenHelp.stdout).toContain(
      "At most 1 of --out-dir, --out-zip may be specified",
    );
    expect(codegenHelp.stdout).toContain("Schema");
    expect(codegenHelp.stdout).toContain('(choices: "vanilla", "react")');
    expect(codegenHelp.stdout).toContain('(choices: "node", "web")');

    const codegenSummary = await runInMemory(
      ["codegen", "--schema"],
      import.meta.dirname,
    );
    expect(codegenSummary.code).toBe(0);
    expect(JSON.parse(codegenSummary.stdout)).toMatchObject({
      kind: "summary",
      schemaVersion: "6",
      command: "codegen",
    });

    const codegenInput = await runInMemory(
      ["codegen", "--schema=input"],
      import.meta.dirname,
    );
    expect(codegenInput.code).toBe(0);
    expect(JSON.parse(codegenInput.stdout)).toMatchObject({
      kind: "input",
      schemaVersion: "6",
      command: "codegen",
      usageConstraints: [
        { kind: "count", fields: ["outDir", "outZip"], max: 1 },
      ],
      input: {
        inputSchema: {
          required: ["entry", "target"],
          properties: {
            target: { enum: ["vanilla", "react"] },
            runtime: { enum: ["node", "web"] },
          },
        },
      },
    });

    const [successText, successStructured, failuresText, failuresStructured] =
      await Promise.all([
        runInMemory(["codegen", "--schema=success:text"], import.meta.dirname),
        runInMemory(
          ["codegen", "--schema=success:structured"],
          import.meta.dirname,
        ),
        runInMemory(["codegen", "--schema=failures:text"], import.meta.dirname),
        runInMemory(
          ["codegen", "--schema=failures:structured"],
          import.meta.dirname,
        ),
      ]);
    for (const response of [
      successText,
      successStructured,
      failuresText,
      failuresStructured,
    ]) {
      expect(response.code).toBe(0);
    }
    const parsedSuccessText = JSON.parse(successText.stdout) as {
      readonly success: unknown;
    };
    const parsedSuccessStructured = JSON.parse(successStructured.stdout) as {
      readonly success: unknown;
    };
    expect(parsedSuccessText).toMatchObject({
      kind: "success",
      schemaVersion: "6",
      command: "codegen",
      mode: "text",
      success: {
        kind: "data",
        variants: {
          generated: {
            exitCode: 0,
            outputSchema: {
              required: [
                "target",
                "delivery",
                "output",
                "entry",
                "files",
                "slides",
                "diagnostics",
              ],
            },
          },
        },
      },
    });
    expect(parsedSuccessText.success).toEqual(parsedSuccessStructured.success);

    const parsedFailuresText = JSON.parse(failuresText.stdout) as {
      readonly failures: Record<string, unknown>;
    };
    const parsedFailuresStructured = JSON.parse(failuresStructured.stdout) as {
      readonly failures: Record<string, unknown>;
    };
    expect(Object.keys(parsedFailuresStructured.failures)).toEqual([
      "invalidOutput",
      "inputReadFailed",
      "importFailed",
      "codegenFailed",
      "writeFailed",
      "cancelled",
    ]);
    expect(parsedFailuresText.failures).toEqual(
      parsedFailuresStructured.failures,
    );

    const directory = await mkdtemp(
      join(tmpdir(), "pptxdk-cli-codegen-usage-"),
    );
    try {
      const missingEntry = await runInMemory(
        ["codegen", "--target", "vanilla"],
        directory,
      );
      expect(missingEntry.code).toBe(2);
      expect(missingEntry.stdout).toBe("");
      expect(JSON.parse(missingEntry.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "codegen",
        kind: "usageFailure",
      });

      const missingTarget = await runInMemory(
        ["codegen", "deck.pptx"],
        directory,
      );
      expect(missingTarget.code).toBe(2);
      expect(missingTarget.stdout).toBe("");

      const invalidTarget = await runInMemory(
        ["codegen", "deck.pptx", "-t", "svelte"],
        directory,
      );
      expect(invalidTarget.code).toBe(2);

      const mutuallyExclusive = await runInMemory(
        [
          "codegen",
          "deck.pptx",
          "--target",
          "react",
          "--out-dir",
          "dir-out",
          "--out-zip",
          "out.zip",
        ],
        directory,
      );
      expect(mutuallyExclusive.code).toBe(2);
      expect(mutuallyExclusive.stdout).toBe("");
      expect(JSON.parse(mutuallyExclusive.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "codegen",
        kind: "usageFailure",
        issues: [{ code: "countConstraintViolation" }],
      });
      expect(existsSync(join(directory, "dir-out"))).toBe(false);
      expect(existsSync(join(directory, "out.zip"))).toBe(false);

      const inputPptx = join(directory, "deck.pptx");
      const { pptx } = await build(
        deck({ width: 120, height: 96 }).append(slide({ id: "s1" })),
      );
      await writeFile(inputPptx, pptx);

      const symlinkInput = join(directory, "deck-link.pptx");
      await symlink(inputPptx, symlinkInput);
      const sameZip = await runInMemory(
        [
          "codegen",
          inputPptx,
          "-t",
          "vanilla",
          "--out-zip",
          symlinkInput,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(sameZip.code).toBe(2);
      expect(sameZip.stdout).toBe("");
      expect(JSON.parse(sameZip.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "codegen",
        kind: "failure",
        variant: "invalidOutput",
        data: { entry: inputPptx, output: symlinkInput },
      });

      const existingFile = join(directory, "not-a-dir");
      await writeFile(existingFile, "occupied");
      const fileOutDir = await runInMemory(
        ["codegen", inputPptx, "-t", "react", "--out-dir", existingFile],
        directory,
      );
      expect(fileOutDir.code).toBe(2);
      expect(fileOutDir.stdout).toBe("");
      expect(fileOutDir.stderr).toContain(
        "Output directory cannot be a non-directory path",
      );

      const loopA = join(directory, "loop-a");
      const loopB = join(directory, "loop-b");
      await symlink(loopB, loopA);
      await symlink(loopA, loopB);
      const loopOutDir = await runInMemory(
        ["codegen", inputPptx, "-t", "react", "--out-dir", loopA],
        directory,
      );
      expect(loopOutDir.code).toBe(2);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("delivers identical directory and deterministic ZIP outputs with image and font assets that rebuild after deleting input and relocating", async () => {
    const collectDirFiles = async (
      rootDir: string,
      prefix = "",
    ): Promise<Record<string, Uint8Array>> => {
      const entries = await readdir(rootDir, { withFileTypes: true });
      const collected: Record<string, Uint8Array> = {};
      for (const entry of entries) {
        const relPath = prefix === "" ? entry.name : `${prefix}/${entry.name}`;
        const fullPath = join(rootDir, entry.name);
        if (entry.isDirectory()) {
          Object.assign(collected, await collectDirFiles(fullPath, relPath));
        } else {
          collected[relPath] = new Uint8Array(await readFile(fullPath));
        }
      }
      return collected;
    };

    const writeUnzippedEntries = async (
      targetDir: string,
      entries: Record<string, Uint8Array>,
    ): Promise<void> => {
      for (const [relPath, bytes] of Object.entries(entries)) {
        const dest = join(targetDir, ...relPath.split("/"));
        await mkdir(dirname(dest), { recursive: true });
        await writeFile(dest, bytes);
      }
    };

    const stageRoot = await mkdtemp(join(tmpdir(), "pptxdk-cli-codegen-e2e-"));
    const consumerRoot = await mkdtemp(
      join(tmpdir(), "pptxdk-cli-codegen-consumer-"),
    );
    try {
      const inputDir = join(stageRoot, "input");
      await mkdir(inputDir, { recursive: true });
      const inputPptx = join(inputDir, "deck.pptx");

      const jostBytes = new Uint8Array(
        await readFile(
          new URL("../assets/fonts/Jost-400-Book.ttf", import.meta.url),
        ),
      );
      const pngBytes = Uint8Array.from(
        Buffer.from(
          "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
          "base64",
        ),
      );

      const jostFont = vanillaFont("Jost*", [{ weight: 400, data: jostBytes }]);
      const sourceDeck = deck({ width: 320, height: 180 }).append(
        slide({ id: "asset-slide" }).append(
          text("CLI Asset Heading", {
            id: "asset-heading",
            style: {
              position: "absolute",
              left: 20,
              top: 16,
              width: 240,
              height: 40,
              fontFamily: jostFont,
              fontSize: 18,
              color: "#1E293B",
            },
          }),
          image({
            id: "hero-image",
            src: pngBytes,
            alt: "Red pixel",
            style: {
              position: "absolute",
              left: 20,
              top: 72,
              width: 80,
              height: 60,
            },
          }),
        ),
      );

      const { pptx } = await build(sourceDeck, { embedFonts: "full" });
      await writeFile(inputPptx, pptx);

      const imported = await importPptxFile(inputPptx);
      expect(imported.report.diagnostics).toEqual([]);

      // Default --out-dir creates <stem>-source in cwd.
      const defaultCwd = join(stageRoot, "default-cwd");
      await mkdir(defaultCwd, { recursive: true });
      const defaultVanilla = runNode(
        [cli, "codegen", inputPptx, "--target", "vanilla"],
        defaultCwd,
      );
      expect(defaultVanilla.code).toBe(0);
      expect(defaultVanilla.stderr).toBe("");
      expect(defaultVanilla.stdout).toContain(
        `Generated vanilla source (directory): ${join(defaultCwd, "deck-source")}`,
      );
      expect(defaultVanilla.stdout).toContain("Entry: deck.ts");

      const deliveries: {
        readonly target: "vanilla" | "react";
        readonly dirPath: string;
        readonly zipPath: string;
        readonly entry: string;
      }[] = [];

      for (const target of ["vanilla", "react"] as const) {
        const expected = codegen(imported.document, { target });
        const expectedPaths = Object.keys(expected.files).toSorted((a, b) =>
          a < b ? -1 : a > b ? 1 : 0,
        );
        expect(expectedPaths.some((p) => p.startsWith("assets/"))).toBe(true);
        expect(expectedPaths).toContain("assets.ts");

        const outDir = join(stageRoot, `${target}-dir`);
        const webOutDir = join(stageRoot, `${target}-web-dir`);
        const outZip = join(stageRoot, `${target}.zip`);

        const dirResult = runNode(
          [
            cli,
            "codegen",
            inputPptx,
            "-t",
            target,
            "--out-dir",
            outDir,
            "--output",
            "structured",
          ],
          stageRoot,
        );
        expect(dirResult.code).toBe(0);
        expect(dirResult.stderr).toBe("");
        expect(JSON.parse(dirResult.stdout)).toEqual({
          schemaVersion: "3",
          command: "codegen",
          outputMode: "structured",
          kind: "data",
          variant: "generated",
          data: {
            target,
            delivery: "directory",
            output: outDir,
            entry: expected.entry,
            files: expectedPaths,
            slides: 1,
            diagnostics: [],
          },
        });

        const zipResult = await runInMemory(
          [
            "codegen",
            inputPptx,
            "--target",
            target,
            "--out-zip",
            outZip,
            "--output",
            "structured",
          ],
          stageRoot,
        );
        expect(zipResult.code).toBe(0);
        expect(zipResult.stderr).toBe("");
        expect(JSON.parse(zipResult.stdout)).toEqual({
          schemaVersion: "3",
          command: "codegen",
          outputMode: "structured",
          kind: "data",
          variant: "generated",
          data: {
            target,
            delivery: "zip",
            output: outZip,
            entry: expected.entry,
            files: expectedPaths,
            slides: 1,
            diagnostics: [],
          },
        });

        // Repeat ZIP generation must produce byte-identical archive.
        const outZipRepeat = join(stageRoot, `${target}-repeat.zip`);
        const repeatResult = await runInMemory(
          ["codegen", inputPptx, "-t", target, "--out-zip", outZipRepeat],
          stageRoot,
        );
        expect(repeatResult.code).toBe(0);
        const zipBytes = await readFile(outZip);
        const zipRepeatBytes = await readFile(outZipRepeat);
        expect(Buffer.compare(zipBytes, zipRepeatBytes)).toBe(0);

        const dirFiles = await collectDirFiles(outDir);
        const unzippedFiles = unzipSync(new Uint8Array(zipBytes));

        expect(Object.keys(dirFiles).toSorted()).toEqual(expectedPaths);
        expect(Object.keys(unzippedFiles).toSorted()).toEqual(expectedPaths);
        for (const relPath of expectedPaths) {
          const expectedContent = expected.files[relPath];
          const expectedBytes =
            typeof expectedContent === "string"
              ? Buffer.from(expectedContent, "utf8")
              : Buffer.from(expectedContent!);
          expect(Buffer.from(dirFiles[relPath]!)).toEqual(expectedBytes);
          expect(Buffer.from(unzippedFiles[relPath]!)).toEqual(expectedBytes);
        }

        const expectedWeb = codegen(imported.document, {
          target,
          runtime: "web",
        });
        const expectedWebPaths = Object.keys(expectedWeb.files).toSorted(
          (a, b) => (a < b ? -1 : a > b ? 1 : 0),
        );
        const webDirResult = await runInMemory(
          [
            "codegen",
            inputPptx,
            "--target",
            target,
            "--runtime",
            "web",
            "--out-dir",
            webOutDir,
            "--output",
            "structured",
          ],
          stageRoot,
        );
        expect(webDirResult.code).toBe(0);
        expect(webDirResult.stderr).toBe("");
        expect(JSON.parse(webDirResult.stdout)).toEqual({
          schemaVersion: "3",
          command: "codegen",
          outputMode: "structured",
          kind: "data",
          variant: "generated",
          data: {
            target,
            delivery: "directory",
            output: webOutDir,
            entry: expectedWeb.entry,
            files: expectedWebPaths,
            slides: 1,
            diagnostics: [],
          },
        });
        const webDirFiles = await collectDirFiles(webOutDir);
        expect(Buffer.from(webDirFiles["assets.ts"]!).toString("utf8")).toBe(
          expectedWeb.files["assets.ts"],
        );
        expect(
          Buffer.from(webDirFiles["assets.ts"]!).toString("utf8"),
        ).not.toContain("node:fs");

        deliveries.push({
          target,
          dirPath: outDir,
          zipPath: outZip,
          entry: expected.entry,
        });
      }

      const badRuntimeResult = await runInMemory(
        [
          "codegen",
          inputPptx,
          "--target",
          "vanilla",
          "--runtime",
          "deno",
          "--output",
          "structured",
        ],
        stageRoot,
      );
      expect(badRuntimeResult.code).toBe(2);

      // Remove original input PPTX completely before relocated rebuilds.
      await rm(inputDir, { recursive: true, force: true });
      expect(existsSync(inputPptx)).toBe(false);

      // Prepare isolated consumer environment resolving only public pptxdk and react packages.
      const packageRoot = join(import.meta.dirname, "../..");
      await mkdir(join(consumerRoot, "node_modules/@officedk"), {
        recursive: true,
      });
      await symlink(
        packageRoot,
        join(consumerRoot, "node_modules/@officedk/pptxdk"),
        "dir",
      );
      await symlink(
        join(packageRoot, "node_modules/react"),
        join(consumerRoot, "node_modules/react"),
        "dir",
      );

      for (const item of deliveries) {
        const movedDir = join(consumerRoot, `moved-${item.target}`);
        const unzippedDir = join(consumerRoot, `unzipped-${item.target}`);
        await rename(item.dirPath, movedDir);
        await writeUnzippedEntries(
          unzippedDir,
          unzipSync(new Uint8Array(await readFile(item.zipPath))),
        );

        for (const relocatedDir of [movedDir, unzippedDir]) {
          const rebuilt = await buildFromSource(
            join(relocatedDir, item.entry),
            { embedFonts: "full" },
          );
          const validation = await validatePptx(rebuilt.pptx);
          expect(validation.errors).toEqual([]);

          const parts = unzipSync(rebuilt.pptx);
          const slideXml = strFromU8(parts["ppt/slides/slide1.xml"]!);
          expect(slideXml).toContain("CLI Asset Heading");

          const mediaEntries = Object.entries(parts).filter(([partPath]) =>
            partPath.startsWith("ppt/media/"),
          );
          expect(
            mediaEntries.some(
              ([, bytes]) => Buffer.compare(bytes, pngBytes) === 0,
            ),
          ).toBe(true);

          const presentationXml = strFromU8(parts["ppt/presentation.xml"]!);
          expect(presentationXml).toContain("embeddedFontLst");
          expect(presentationXml).toContain("Jost*");
          const fontParts = Object.keys(parts).filter((partPath) =>
            partPath.startsWith("ppt/fonts/"),
          );
          expect(fontParts.length).toBeGreaterThan(0);
        }
      }
    } finally {
      await rm(stageRoot, { recursive: true, force: true });
      await rm(consumerRoot, { recursive: true, force: true });
    }
  }, 30_000);

  it("surfaces import diagnostics while generating retained source on partial import", async () => {
    const directory = await mkdtemp(
      join(tmpdir(), "pptxdk-cli-codegen-partial-"),
    );
    try {
      const { pptx } = await build(
        deck({ width: 240, height: 140 }).append(
          slide({ id: "partial-slide" }).append(
            text("Retained Healthy Text", {
              id: "healthy-text",
              style: {
                position: "absolute",
                left: 16,
                top: 16,
                width: 180,
                height: 40,
              },
            }),
          ),
        ),
      );

      const parts = unzipSync(pptx);
      const slideXml = strFromU8(parts["ppt/slides/slide1.xml"]!);
      const mutatedSlideXml = slideXml.replace(
        "</p:spTree>",
        '<unknown:widget xmlns:unknown="https://pptxdk.example.com/unknown"/></p:spTree>',
      );
      expect(mutatedSlideXml).not.toBe(slideXml);
      const partialPptx = zipSync({
        ...parts,
        "ppt/slides/slide1.xml": Buffer.from(mutatedSlideXml, "utf8"),
      });

      const partialPath = join(directory, "partial.pptx");
      await writeFile(partialPath, partialPptx);
      const expectedImport = await importPptxFile(partialPath);
      expect(expectedImport.report.diagnostics.length).toBeGreaterThan(0);

      const outDir = join(directory, "partial-react-dir");
      const textResult = await runInMemory(
        ["codegen", partialPath, "-t", "react", "--out-dir", outDir],
        directory,
      );
      expect(textResult.code).toBe(0);
      expect(textResult.stderr).toBe("");
      expect(textResult.stdout).toContain("ppt/slides/slide1.xml");
      expect(textResult.stdout).toContain(
        expectedImport.report.diagnostics[0]!.code,
      );
      expect(textResult.stdout).toContain(
        `Generated react source (directory): ${outDir}`,
      );

      const outZip = join(directory, "partial-vanilla.zip");
      const structuredResult = await runInMemory(
        [
          "codegen",
          partialPath,
          "-t",
          "vanilla",
          "--out-zip",
          outZip,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(structuredResult.code).toBe(0);
      expect(structuredResult.stderr).toBe("");
      expect(JSON.parse(structuredResult.stdout)).toMatchObject({
        schemaVersion: "3",
        command: "codegen",
        outputMode: "structured",
        kind: "data",
        variant: "generated",
        data: {
          target: "vanilla",
          delivery: "zip",
          output: outZip,
          entry: "deck.ts",
          diagnostics: expectedImport.report.diagnostics,
        },
      });

      const rebuilt = await buildFromSource(join(outDir, "deck.tsx"));
      const rebuiltParts = unzipSync(rebuilt.pptx);
      expect(strFromU8(rebuiltParts["ppt/slides/slide1.xml"]!)).toContain(
        "Retained Healthy Text",
      );
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });

  it("reports inputReadFailed, importFailed, writeFailed, and cancelled without creating stale outputs, and never loads @resvg/resvg-js", async () => {
    const directory = await mkdtemp(
      join(tmpdir(), "pptxdk-cli-codegen-failures-"),
    );
    try {
      const missingPptx = join(directory, "missing.pptx");
      const missingOutDir = join(directory, "missing-out-dir");
      const missingOutZip = join(directory, "missing-out.zip");

      const readFailText = await runInMemory(
        ["codegen", missingPptx, "-t", "vanilla", "--out-dir", missingOutDir],
        directory,
      );
      expect(readFailText.code).toBe(1);
      expect(readFailText.stdout).toBe("");
      expect(readFailText.stderr).toContain(
        `Failed to read PPTX input ${missingPptx}:`,
      );
      expect(existsSync(missingOutDir)).toBe(false);

      const readFailStructured = await runInMemory(
        [
          "codegen",
          missingPptx,
          "-t",
          "react",
          "--out-zip",
          missingOutZip,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(readFailStructured.code).toBe(1);
      expect(readFailStructured.stdout).toBe("");
      expect(JSON.parse(readFailStructured.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "codegen",
        outputMode: "structured",
        kind: "failure",
        variant: "inputReadFailed",
        data: { entry: missingPptx },
      });
      expect(existsSync(missingOutZip)).toBe(false);

      // Corrupt archive -> importFailed (corrupt-archive).
      const corruptPath = join(directory, "corrupt.pptx");
      await writeFile(corruptPath, Uint8Array.from([1, 2, 3, 4]));
      const corruptOutDir = join(directory, "corrupt-out-dir");
      const corruptRes = await runInMemory(
        [
          "codegen",
          corruptPath,
          "-t",
          "vanilla",
          "--out-dir",
          corruptOutDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(corruptRes.code).toBe(1);
      expect(corruptRes.stdout).toBe("");
      expect(JSON.parse(corruptRes.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "codegen",
        kind: "failure",
        variant: "importFailed",
        data: {
          entry: corruptPath,
          issue: { code: "corrupt-archive" },
        },
      });
      expect(existsSync(corruptOutDir)).toBe(false);

      // Malformed presentation.xml -> importFailed with part location.
      const { pptx: validPptx } = await build(
        deck({ width: 120, height: 96 }).append(slide({ id: "s1" })),
      );
      const validParts = unzipSync(validPptx);
      const malformedPath = join(directory, "malformed.pptx");
      await writeFile(
        malformedPath,
        zipSync({
          ...validParts,
          "ppt/presentation.xml": Buffer.from("<p:presentation", "utf8"),
        }),
      );
      const malformedRes = await runInMemory(
        ["codegen", malformedPath, "-t", "react"],
        directory,
      );
      expect(malformedRes.code).toBe(1);
      expect(malformedRes.stdout).toBe("");
      expect(malformedRes.stderr).toContain("malformed-xml");
      expect(malformedRes.stderr).toContain("ppt/presentation.xml");
      expect(existsSync(join(directory, "malformed-source"))).toBe(false);

      // Strict OOXML baseline -> importFailed (unsupported-format-baseline).
      const strictPath = join(directory, "strict.pptx");
      const strictPresentationXml = strFromU8(
        validParts["ppt/presentation.xml"]!,
      ).replace(
        "http://schemas.openxmlformats.org/presentationml/2006/main",
        "http://purl.oclc.org/ooxml/presentationml/main",
      );
      await writeFile(
        strictPath,
        zipSync({
          ...validParts,
          "ppt/presentation.xml": Buffer.from(strictPresentationXml, "utf8"),
        }),
      );
      const strictRes = await runInMemory(
        ["codegen", strictPath, "-t", "vanilla", "--output", "structured"],
        directory,
      );
      expect(strictRes.code).toBe(1);
      expect(strictRes.stdout).toBe("");
      expect(JSON.parse(strictRes.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "codegen",
        kind: "failure",
        variant: "importFailed",
        data: {
          entry: strictPath,
          issue: {
            code: "unsupported-format-baseline",
            baseline: "ISO/IEC 29500 Strict",
            location: { part: "ppt/presentation.xml" },
          },
        },
      });

      // Write failure: ZIP path occupied by existing directory.
      const healthyPath = join(directory, "healthy.pptx");
      await writeFile(healthyPath, validPptx);
      const occupiedDir = join(directory, "occupied-zip-dir");
      await mkdir(occupiedDir, { recursive: true });
      const writeFailRes = await runInMemory(
        [
          "codegen",
          healthyPath,
          "-t",
          "vanilla",
          "--out-zip",
          occupiedDir,
          "--output",
          "structured",
        ],
        directory,
      );
      expect(writeFailRes.code).toBe(1);
      expect(writeFailRes.stdout).toBe("");
      expect(JSON.parse(writeFailRes.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "codegen",
        kind: "failure",
        variant: "writeFailed",
        data: { output: occupiedDir },
      });

      // Pre-aborted signal -> cancelled (130), zero output.
      const abortController = new AbortController();
      abortController.abort(new Error("User aborted"));
      const cancelledOutDir = join(directory, "cancelled-out");
      const cancelledRes = await runInMemory(
        ["codegen", healthyPath, "-t", "react", "--out-dir", cancelledOutDir],
        directory,
        abortController.signal,
      );
      expect(cancelledRes.code).toBe(130);
      expect(cancelledRes.stdout).toBe("");
      expect(cancelledRes.stderr).toBe("Source generation cancelled\n");
      expect(existsSync(cancelledOutDir)).toBe(false);

      // Running CLI `codegen` must never load @resvg/resvg-js.
      const cliRoot = join(import.meta.dirname, "../..");
      const isolatedOut = join(directory, "isolated-codegen.zip");
      const script = `
import { registerHooks } from "node:module";

registerHooks({
  resolve(specifier, context, nextResolve) {
    if (specifier.includes("@resvg/resvg-js")) {
      throw new Error("CLI codegen loaded forbidden @resvg/resvg-js: " + specifier);
    }
    return nextResolve(specifier, context);
  },
});

const { runCli } = await import("./src/cli-commands.ts");
const code = await runCli({
  argv: ["node", "pptxdk", "codegen", ${JSON.stringify(healthyPath)}, "--target", "react", "--out-zip", ${JSON.stringify(isolatedOut)}],
  cwd: ${JSON.stringify(directory)},
  write: () => {},
});
if (code !== 0) {
  throw new Error("CLI codegen exited with code " + code);
}
process.stdout.write("ok");
`;
      const child = runNode(
        ["--conditions=source", "--input-type=module", "--eval", script],
        cliRoot,
      );
      expect(child.code).toBe(0);
      expect(child.stdout).toBe("ok");
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });
});
