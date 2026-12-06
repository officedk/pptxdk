import { existsSync } from "node:fs";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { runCliScenario } from "@boringparts/cli-contract/testing";
import { CodegenError, build } from "@officedk/pptxdk";
import { deck, slide, text } from "@officedk/pptxdk/vanilla";
import { strFromU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";

type CliContract = Parameters<typeof runCliScenario>[0];

const { cliContract } = (await import(
  new URL("../../dist/pptxdk/src/cli-commands.js", import.meta.url).href
)) as { readonly cliContract: CliContract };

describe("pptxdk CLI codegen CodegenError handling", () => {
  it("maps CodegenError to codegenFailed with declaration location and prior import diagnostics without disk writes", async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk-cli-codegen-err-"));
    try {
      const { pptx } = await build(
        deck({ width: 200, height: 120 }).append(
          slide({ id: "s1" }).append(
            text("Hello", {
              id: "t1",
              style: {
                position: "absolute",
                left: 10,
                top: 10,
                width: 120,
                height: 30,
              },
            }),
          ),
        ),
      );

      // Inject an unconsumed element so import succeeds partially with a diagnostic before codegen fails.
      const parts = unzipSync(pptx);
      const slideXml = strFromU8(parts["ppt/slides/slide1.xml"]!).replace(
        "</p:spTree>",
        '<unknown:widget xmlns:unknown="https://pptxdk.example.com/unknown"/></p:spTree>',
      );
      const partialPath = join(directory, "partial-codegen-fail.pptx");
      await writeFile(
        partialPath,
        zipSync({
          ...parts,
          "ppt/slides/slide1.xml": Buffer.from(slideXml, "utf8"),
        }),
      );

      const dependencies = {
        cwd: directory,
        codegen: () => {
          throw new CodegenError([
            {
              path: "deck/slide[s1]/shape[unsupported]",
              code: "unsupported-declaration",
              declaration: "shape",
              message: "Cannot serialize custom declaration node",
            },
          ]);
        },
      } as const;

      const outDir = join(directory, "should-not-exist");
      const textObservation = await runCliScenario(cliContract, {
        argv: ["codegen", partialPath, "-t", "vanilla", "--out-dir", outDir],
        dependencies,
      });
      expect(textObservation.termination.exitCode).toBe(1);
      expect(textObservation.stdout).toBe("");
      expect(textObservation.stderr).toContain("ppt/slides/slide1.xml");
      expect(textObservation.stderr).toContain("Source generation failed:");
      expect(textObservation.stderr).toContain(
        "deck/slide[s1]/shape[unsupported] [unsupported-declaration]: Cannot serialize custom declaration node",
      );
      expect(existsSync(outDir)).toBe(false);

      const outZip = join(directory, "should-not-exist.zip");
      const jsonObservation = await runCliScenario(cliContract, {
        argv: [
          "codegen",
          partialPath,
          "-t",
          "react",
          "--out-zip",
          outZip,
          "--output",
          "structured",
        ],
        dependencies,
      });
      expect(jsonObservation.termination.exitCode).toBe(1);
      expect(jsonObservation.stdout).toBe("");
      expect(JSON.parse(jsonObservation.stderr)).toMatchObject({
        schemaVersion: "3",
        command: "codegen",
        outputMode: "structured",
        kind: "failure",
        variant: "codegenFailed",
        data: {
          entry: partialPath,
          diagnostics: [
            {
              path: "deck/slide[s1]/shape[unsupported]",
              code: "unsupported-declaration",
              declaration: "shape",
              message: "Cannot serialize custom declaration node",
            },
          ],
          importDiagnostics: [
            {
              location: { part: "ppt/slides/slide1.xml" },
            },
          ],
        },
      });
      expect(existsSync(outZip)).toBe(false);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  });
});
