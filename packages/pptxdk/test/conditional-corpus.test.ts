import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import {
  copyFile,
  mkdir,
  mkdtemp,
  readFile,
  rm,
  symlink,
  writeFile,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

import { build, defineTheme } from "@officedk/pptxdk";
import { deck, image, shape, slide, text } from "@officedk/pptxdk/vanilla";
import { describe, it } from "vitest";

import { runExternalCorpusCheck } from "../scripts/check-external-corpus.ts";
import { modifySfntTables } from "./acceptance/sfnt-test-helpers.ts";
import { encodePng } from "./helpers/png.ts";

function packSingleFaceTtc(sfnt: Uint8Array): Uint8Array {
  const view = new DataView(sfnt.buffer, sfnt.byteOffset, sfnt.byteLength);
  const sfntVersion = view.getUint32(0);
  const numTables = view.getUint16(4);
  const headerSize = 16; // ttcf v1 with 1 face
  const dirSize = 12 + numTables * 16;
  let dataCursor = headerSize + dirSize;
  const recs: {
    tag: Uint8Array;
    checksum: number;
    data: Uint8Array;
    offset: number;
  }[] = [];
  for (let i = 0; i < numTables; i += 1) {
    const rec = 12 + i * 16;
    const offset = view.getUint32(rec + 8);
    const length = view.getUint32(rec + 12);
    recs.push({
      tag: sfnt.subarray(rec, rec + 4),
      checksum: view.getUint32(rec + 4),
      data: sfnt.subarray(offset, offset + length),
      offset: dataCursor,
    });
    dataCursor += Math.ceil(length / 4) * 4;
  }
  const out = new Uint8Array(dataCursor);
  const outView = new DataView(out.buffer);
  out.set([0x74, 0x74, 0x63, 0x66], 0);
  outView.setUint16(4, 1);
  outView.setUint32(8, 1);
  outView.setUint32(12, headerSize);
  outView.setUint32(headerSize, sfntVersion);
  outView.setUint16(headerSize + 4, numTables);
  out.set(sfnt.subarray(6, 12), headerSize + 6);
  for (let i = 0; i < numTables; i += 1) {
    const tbl = recs[i]!;
    const recOff = headerSize + 12 + i * 16;
    out.set(tbl.tag, recOff);
    outView.setUint32(recOff + 4, tbl.checksum);
    outView.setUint32(recOff + 8, tbl.offset);
    outView.setUint32(recOff + 12, tbl.data.byteLength);
    out.set(tbl.data, tbl.offset);
  }
  return out;
}

const packageRoot = fileURLToPath(new URL("../", import.meta.url));
const jostAssetUrl = new URL(
  "./assets/fonts/Jost-400-Book.ttf",
  import.meta.url,
);
const jostItalicAssetUrl = new URL(
  "./assets/fonts/Jost-400-Italic.ttf",
  import.meta.url,
);
const darkerAssetUrl = new URL(
  "./assets/fonts/DarkerGrotesque-SemiBold.ttf",
  import.meta.url,
);

describe("L4 decoupled conditional external corpus runner", () => {
  it("verifies a single .pptx file and a flat top-layer directory with substitute fonts while ignoring subdirectories and non-pptx files", async () => {
    const tempRoot = await mkdtemp(join(tmpdir(), "pptxdk-l4-runner-test-"));
    try {
      const dualDeck = deck({
        width: 640,
        height: 360,
        theme: defineTheme({
          fonts: {
            major: "Jost*",
            minor: "Jost*",
            majorEastAsian: "Missing EA Sans",
            minorEastAsian: "Missing EA Sans",
          },
        }),
      }).append(
        slide({ id: "s1", background: "#FFFFFF" }).append(
          shape({
            id: "card",
            style: {
              position: "absolute",
              left: 24,
              top: 24,
              width: 160,
              height: 60,
              background: "#2563EB",
            },
          }),
          text("Conditional check", {
            id: "title",
            style: {
              position: "absolute",
              left: 24,
              top: 100,
              width: 300,
              height: 48,
              fontFamily: "Missing System Sans",
              eastAsianFontFamily: "Jost*",
              fontSize: 18,
            },
          }),
        ),
      );
      const validBytes = (await build(dualDeck)).pptx;

      // 1. Single .pptx file input.
      const singlePptx = join(tempRoot, "single.pptx");
      await writeFile(singlePptx, validBytes);
      const singleReport = await runExternalCorpusCheck({ input: singlePptx });
      assert.equal(singleReport.passed, true);
      assert.equal(singleReport.totalFiles, 1);
      assert.equal(singleReport.violations, 0);
      assert.equal(singleReport.summary.importedCount, 1);
      assert.equal(singleReport.summary.codegenPassedCount, 1);
      assert.equal(singleReport.summary.batchTscPassed, true);
      assert.equal(singleReport.summary.emitPassedCount, 1);

      // 2. Flat directory with valid + typed-reject corrupt pptx + non-pptx + nested subdirectory pptx + flat fonts dir.
      const flatDir = join(tempRoot, "flat-corpus");
      await mkdir(join(flatDir, "nested-subdir"), { recursive: true });
      await writeFile(join(flatDir, "01-valid.pptx"), validBytes);
      await writeFile(
        join(flatDir, "02-corrupt.pptx"),
        new Uint8Array([1, 2, 3, 4]),
      );
      await writeFile(join(flatDir, "ignored.txt"), "not a pptx");
      await writeFile(join(flatDir, "ignored.zip"), validBytes);
      // Nested .pptx inside subdirectory must not be discovered.
      await writeFile(
        join(flatDir, "nested-subdir", "nested.pptx"),
        validBytes,
      );

      const fontsDir = join(tempRoot, "flat-fonts");
      await mkdir(join(fontsDir, "nested-fonts"), { recursive: true });
      const jostTtcBytes = packSingleFaceTtc(
        new Uint8Array(await readFile(jostAssetUrl)),
      );
      await writeFile(join(fontsDir, "Jost.ttc"), jostTtcBytes);
      await copyFile(jostItalicAssetUrl, join(fontsDir, "Jost-400-Italic.ttf"));
      await copyFile(
        darkerAssetUrl,
        join(fontsDir, "DarkerGrotesque-SemiBold.ttf"),
      );
      await copyFile(
        jostAssetUrl,
        join(fontsDir, "nested-fonts", "Nested.ttf"),
      );

      const reportPath = join(tempRoot, "out", "report.json");
      const dirReport = await runExternalCorpusCheck({
        input: flatDir,
        fontsDir,
        reportPath,
      });

      assert.equal(dirReport.passed, true);
      assert.equal(dirReport.totalFiles, 2);
      assert.equal(dirReport.violations, 0);
      assert.equal(dirReport.summary.importedCount, 1);
      assert.equal(dirReport.summary.typedRejectedCount, 1);
      assert.equal(dirReport.summary.codegenPassedCount, 1);
      assert.equal(dirReport.summary.batchTscPassed, true);
      assert.equal(dirReport.summary.emitPassedCount, 1);
      assert.equal(dirReport.summary.paintCompletedCount, 1);
      assert.equal(dirReport.results[0]?.status, "passed");
      assert.equal(dirReport.results[1]?.status, "rejected-typed");
      assert.equal(dirReport.results[1]?.importErrorCode, "corrupt-archive");

      const concurrentReport = await runExternalCorpusCheck({
        input: flatDir,
        fontsDir,
        concurrency: 2,
      });
      assert.equal(concurrentReport.passed, true);
      assert.equal(concurrentReport.totalFiles, 2);
      assert.deepEqual(
        concurrentReport.results.map((item) => ({
          file: item.file,
          status: item.status,
          importErrorCode: item.importErrorCode,
        })),
        dirReport.results.map((item) => ({
          file: item.file,
          status: item.status,
          importErrorCode: item.importErrorCode,
        })),
      );

      const persisted = JSON.parse(await readFile(reportPath, "utf8")) as {
        readonly totalFiles: number;
        readonly passed: boolean;
      };
      assert.equal(persisted.totalFiles, 2);
      assert.equal(persisted.passed, true);
    } finally {
      await rm(tempRoot, { recursive: true, force: true });
    }
  }, 60_000);

  it("handles multi-file ./assets.ts codegen, omitted default theme, missing bold/italic font slots, and excludes color/bitmap-only fonts from --fonts", async () => {
    const tempRoot = await mkdtemp(join(tmpdir(), "pptxdk-l4-hardening-"));
    try {
      const png1x1 = encodePng({
        width: 1,
        height: 1,
        data: Uint8Array.of(37, 99, 235, 255),
      });
      // Deck omits explicit theme (relying on defaultTheme), includes an embedded image
      // (forcing multi-file codegen with `./assets.ts` imports), and uses regular/bold/italic/bold-italic runs.
      const defaultThemeAssetDeck = deck({
        width: 640,
        height: 360,
      }).append(
        slide({ id: "s1", background: "#FFFFFF" }).append(
          image({
            id: "hero",
            src: png1x1,
            style: {
              position: "absolute",
              left: 24,
              top: 24,
              width: 80,
              height: 80,
            },
          }),
          text("Regular default theme", {
            id: "reg",
            style: {
              position: "absolute",
              left: 120,
              top: 24,
              width: 300,
              height: 36,
              fontSize: 16,
            },
          }),
          text("Bold default theme", {
            id: "bold",
            style: {
              position: "absolute",
              left: 120,
              top: 72,
              width: 300,
              height: 36,
              fontSize: 16,
              fontWeight: "bold",
            },
          }),
          text("Bold Italic default theme", {
            id: "bold-italic",
            style: {
              position: "absolute",
              left: 120,
              top: 120,
              width: 300,
              height: 36,
              fontSize: 16,
              fontWeight: "bold",
              fontStyle: "italic",
            },
          }),
        ),
      );

      const corpusDir = join(tempRoot, "corpus");
      const fontsDir = join(tempRoot, "fonts");
      await mkdir(corpusDir, { recursive: true });
      await mkdir(fontsDir, { recursive: true });
      await writeFile(
        join(corpusDir, "multi-file-default-theme.pptx"),
        (await build(defaultThemeAssetDeck)).pptx,
      );

      // Put color and bitmap-only fonts alphabetically ahead of the valid monochrome outline font
      // so the runner must explicitly filter them out rather than selecting them as fallback.
      const jostBytes = new Uint8Array(await readFile(jostAssetUrl));
      const colorEmojiBytes = modifySfntTables(jostBytes, {
        set: {
          CBDT: Uint8Array.of(0x00, 0x03, 0x00, 0x00),
          CBLC: Uint8Array.of(0x00, 0x03, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00),
        },
      });
      const pureBitmapBytes = modifySfntTables(jostBytes, {
        set: {
          EBDT: Uint8Array.of(0x00, 0x02, 0x00, 0x00),
          EBLC: Uint8Array.of(0x00, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00),
        },
        remove: ["glyf", "loca"],
      });
      await writeFile(join(fontsDir, "00-ColorEmoji.ttf"), colorEmojiBytes);
      await writeFile(join(fontsDir, "01-PureBitmap.ttf"), pureBitmapBytes);
      // Supply only a symlinked 400-normal monochrome outline face so symlinks are followed
      // and bold/italic/bold-italic must be backfilled.
      const jostTarget = join(tempRoot, "Jost-Regular-target.ttf");
      await writeFile(jostTarget, jostBytes);
      await symlink(jostTarget, join(fontsDir, "99-Jost-Regular.ttf"));

      const report = await runExternalCorpusCheck({
        input: corpusDir,
        fontsDir,
      });

      assert.equal(
        report.passed,
        true,
        report.batchTscDiagnostics ?? JSON.stringify(report.results),
      );
      assert.equal(report.violations, 0);
      assert.equal(
        report.summary.batchTscPassed,
        true,
        report.batchTscDiagnostics,
      );
      assert.equal(report.summary.paintCompletedCount, 1);
      assert.equal(report.summary.paintPageErrorsCount, 0);
      assert.equal(
        (report.results[0]?.previewErrors ?? []).some(
          (err) => err.code === "preview-unsupported-font",
        ),
        false,
      );
    } finally {
      await rm(tempRoot, { recursive: true, force: true });
    }
  }, 60_000);

  it("rejects non-pptx inputs, empty directories, and fails with exit code 2 when invoked without --input or exit code 1 on timeout", async () => {
    const tempRoot = await mkdtemp(join(tmpdir(), "pptxdk-l4-negative-"));
    try {
      const nonPptx = join(tempRoot, "notes.txt");
      await writeFile(nonPptx, "hello");
      await assert.rejects(
        () => runExternalCorpusCheck({ input: nonPptx }),
        /\.pptx extension/u,
      );

      const onlySubdirDir = join(tempRoot, "only-subdir");
      await mkdir(join(onlySubdirDir, "child"), { recursive: true });
      const validBytes = (
        await build(
          deck({ width: 320, height: 180 }).append(slide({ id: "s1" })),
        )
      ).pptx;
      await writeFile(join(onlySubdirDir, "child", "deep.pptx"), validBytes);
      await assert.rejects(
        () => runExternalCorpusCheck({ input: onlySubdirDir }),
        /No top-level \.pptx files found/u,
      );

      await assert.rejects(
        () => runExternalCorpusCheck({ input: onlySubdirDir, concurrency: 0 }),
        /Invalid concurrency/u,
      );

      // Timeout isolation marks sample violated without crashing the orchestrator.
      const slowPptx = join(tempRoot, "slow.pptx");
      await writeFile(slowPptx, validBytes);
      const timeoutReport = await runExternalCorpusCheck({
        input: slowPptx,
        timeoutMs: 1,
      });
      assert.equal(timeoutReport.passed, false);
      assert.equal(timeoutReport.summary.timedOutCount, 1);
      assert.equal(timeoutReport.violations, 1);

      const missingInputCli = spawnSync(
        process.execPath,
        ["scripts/check-external-corpus.ts"],
        { cwd: packageRoot, encoding: "utf8" },
      );
      assert.equal(missingInputCli.status, 2);
    } finally {
      await rm(tempRoot, { recursive: true, force: true });
    }
  }, 30_000);
});
