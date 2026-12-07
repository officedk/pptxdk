import { spawn } from "node:child_process";
import { mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { build } from "@officedk/pptxdk";
import { deck, shape, slide } from "@officedk/pptxdk/vanilla";
import { afterAll, beforeAll, describe, expect, it } from "vitest";

const cli = join(import.meta.dirname, "../../dist/cli.js");
const fixture = (name: string) => join(import.meta.dirname, "fixtures", name);

function waitForClose(child: ReturnType<typeof spawn>) {
  return new Promise<number>((resolve, reject) => {
    child.once("error", reject);
    child.once("close", (code) => resolve(code ?? 1));
  });
}

async function runCli(args: readonly string[], cwd: string) {
  const child = spawn(process.execPath, [cli, ...args], {
    cwd,
    stdio: ["ignore", "pipe", "pipe"],
  });
  let stdout = "";
  let stderr = "";
  child.stdout.setEncoding("utf8");
  child.stderr.setEncoding("utf8");
  child.stdout.on("data", (chunk: string) => {
    stdout += chunk;
  });
  child.stderr.on("data", (chunk: string) => {
    stderr += chunk;
  });
  const code = await waitForClose(child);
  return { code, stdout, stderr };
}

type SuccessScenario = {
  readonly command: "build" | "preview" | "codegen";
  readonly variant: string;
  readonly argv: readonly string[];
};

type FailureScenario = {
  readonly command: "build" | "preview" | "codegen";
  readonly variant: string;
  readonly argv: readonly string[];
  readonly exitCode: number;
};

describe("pptxdk CLI contract scenarios", () => {
  let stageDir = "";
  let validPptxPath = "";
  let corruptPptxPath = "";
  let occupiedFilePath = "";
  let buildWriteFailDir = "";
  let previewWriteFailDir = "";
  let codegenWriteFailZipDir = "";

  beforeAll(async () => {
    stageDir = await mkdtemp(join(tmpdir(), "pptxdk-cli-scenarios-"));
    validPptxPath = join(stageDir, "valid.pptx");
    corruptPptxPath = join(stageDir, "corrupt.pptx");
    occupiedFilePath = join(stageDir, "occupied-file");
    buildWriteFailDir = join(stageDir, "occupied-out.pptx");
    previewWriteFailDir = join(stageDir, "preview-write-fail");
    codegenWriteFailZipDir = join(stageDir, "occupied-codegen.zip");

    const { pptx } = await build(
      deck({ width: 240, height: 140 }).append(
        slide({ id: "s1" }).append(
          shape({
            id: "box",
            style: {
              position: "absolute",
              left: 16,
              top: 16,
              width: 80,
              height: 40,
              background: "#2563EB",
            },
          }),
        ),
      ),
    );
    await writeFile(validPptxPath, pptx);
    await writeFile(corruptPptxPath, "not-a-pptx-zip");
    await writeFile(occupiedFilePath, "occupied");
    await mkdir(buildWriteFailDir, { recursive: true });
    await mkdir(join(previewWriteFailDir, "page-01.png"), { recursive: true });
    await mkdir(codegenWriteFailZipDir, { recursive: true });
  });

  afterAll(async () => {
    if (stageDir.length > 0) {
      await rm(stageDir, { recursive: true, force: true });
    }
  });

  it("covers every executable command through the published CLI with structured success output", async () => {
    const rootSchema = JSON.parse(
      (await runCli(["--schema"], stageDir)).stdout,
    ) as {
      readonly children: readonly { readonly command: string }[];
    };
    const scenarios: readonly SuccessScenario[] = [
      {
        command: "build",
        variant: "built",
        argv: [
          "build",
          fixture("source deck.tsx"),
          "--out",
          join(stageDir, "built.pptx"),
        ],
      },
      {
        command: "preview",
        variant: "previewed",
        argv: [
          "preview",
          fixture("preview deck.tsx"),
          "--out-dir",
          join(stageDir, "preview-out"),
        ],
      },
      {
        command: "codegen",
        variant: "generated",
        argv: [
          "codegen",
          validPptxPath,
          "-t",
          "vanilla",
          "--out-dir",
          join(stageDir, "codegen-out"),
        ],
      },
    ];

    expect(scenarios.map((scenario) => scenario.command).toSorted()).toEqual(
      rootSchema.children.map((child) => child.command).toSorted(),
    );

    for (const scenario of scenarios) {
      const result = await runCli(
        [...scenario.argv, "--output", "structured"],
        stageDir,
      );
      expect(result.stderr, scenario.command).toBe("");
      expect(result.code, scenario.command).toBe(0);
      expect(JSON.parse(result.stdout)).toMatchObject({
        schemaVersion: "3",
        kind: "data",
        command: scenario.command,
        variant: scenario.variant,
      });
    }
  });

  it("covers every deterministic failure variant declared by the published CLI schema", async () => {
    const sourceDeck = fixture("source deck.tsx");
    const previewDeck = fixture("preview deck.tsx");
    const brokenDeck = fixture("broken deck.tsx");

    const failureScenarios: readonly FailureScenario[] = [
      {
        command: "build",
        variant: "invalidOutput",
        argv: ["build", sourceDeck, "--out", sourceDeck],
        exitCode: 2,
      },
      {
        command: "build",
        variant: "sourceLoadFailed",
        argv: [
          "build",
          sourceDeck,
          "--export",
          "MissingExport",
          "--out",
          join(stageDir, "never-build-load.pptx"),
        ],
        exitCode: 1,
      },
      {
        command: "build",
        variant: "buildFailed",
        argv: [
          "build",
          brokenDeck,
          "--out",
          join(stageDir, "never-build-fail.pptx"),
        ],
        exitCode: 1,
      },
      {
        command: "build",
        variant: "writeFailed",
        argv: ["build", sourceDeck, "--out", buildWriteFailDir],
        exitCode: 1,
      },
      {
        command: "preview",
        variant: "invalidOutput",
        argv: ["preview", previewDeck, "--out-dir", occupiedFilePath],
        exitCode: 2,
      },
      {
        command: "preview",
        variant: "pageOutOfRange",
        argv: [
          "preview",
          previewDeck,
          "--pages",
          "99",
          "--out-dir",
          join(stageDir, "never-preview-range"),
        ],
        exitCode: 2,
      },
      {
        command: "preview",
        variant: "sourceLoadFailed",
        argv: [
          "preview",
          previewDeck,
          "--export",
          "MissingExport",
          "--out-dir",
          join(stageDir, "never-preview-load"),
        ],
        exitCode: 1,
      },
      {
        command: "preview",
        variant: "buildFailed",
        argv: [
          "preview",
          brokenDeck,
          "--out-dir",
          join(stageDir, "never-preview-build"),
        ],
        exitCode: 1,
      },
      {
        command: "preview",
        variant: "previewFailed",
        argv: [
          "preview",
          fixture("partial-failure-preview.tsx"),
          "--out-dir",
          join(stageDir, "partial-preview-fail"),
        ],
        exitCode: 1,
      },
      {
        command: "preview",
        variant: "writeFailed",
        argv: ["preview", previewDeck, "--out-dir", previewWriteFailDir],
        exitCode: 1,
      },
      {
        command: "codegen",
        variant: "invalidOutput",
        argv: [
          "codegen",
          validPptxPath,
          "-t",
          "vanilla",
          "--out-zip",
          validPptxPath,
        ],
        exitCode: 2,
      },
      {
        command: "codegen",
        variant: "inputReadFailed",
        argv: [
          "codegen",
          join(stageDir, "missing.pptx"),
          "-t",
          "vanilla",
          "--out-dir",
          join(stageDir, "never-codegen-read"),
        ],
        exitCode: 1,
      },
      {
        command: "codegen",
        variant: "importFailed",
        argv: [
          "codegen",
          corruptPptxPath,
          "-t",
          "vanilla",
          "--out-dir",
          join(stageDir, "never-codegen-import"),
        ],
        exitCode: 1,
      },
      {
        command: "codegen",
        variant: "writeFailed",
        argv: [
          "codegen",
          validPptxPath,
          "-t",
          "vanilla",
          "--out-zip",
          codegenWriteFailZipDir,
        ],
        exitCode: 1,
      },
    ];

    // `cancelled` is exercised through real SIGINT in cli.test.ts. `codegenFailed` is a defensive
    // mapping for an imported document codegen cannot express; every declaration importPptx
    // produces has an official codegen handler, so a PPTX file cannot trigger it deterministically.
    const schemaOnlyVariants = {
      build: ["cancelled"],
      preview: ["cancelled"],
      codegen: ["cancelled", "codegenFailed"],
    } as const;

    for (const command of ["build", "preview", "codegen"] as const) {
      const schema = JSON.parse(
        (await runCli([command, "--schema=failures:structured"], stageDir))
          .stdout,
      ) as { readonly failures: Readonly<Record<string, unknown>> };
      const covered = failureScenarios
        .filter((scenario) => scenario.command === command)
        .map((scenario) => scenario.variant);
      expect(Object.keys(schema.failures).toSorted()).toEqual(
        [...covered, ...schemaOnlyVariants[command]].toSorted(),
      );
    }

    for (const scenario of failureScenarios) {
      const result = await runCli(
        [...scenario.argv, "--output", "structured"],
        stageDir,
      );
      expect(result.code, `${scenario.command}:${scenario.variant}`).toBe(
        scenario.exitCode,
      );
      expect(result.stdout, `${scenario.command}:${scenario.variant}`).toBe("");
      expect(
        JSON.parse(result.stderr),
        `${scenario.command}:${scenario.variant}`,
      ).toMatchObject({
        schemaVersion: "3",
        kind: "failure",
        command: scenario.command,
        variant: scenario.variant,
      });
    }
  });
});
