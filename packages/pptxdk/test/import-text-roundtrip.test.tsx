import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { readFileSync } from "node:fs";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import {
  emit,
  importPptx,
  resolve,
  ImportError,
  RichTextContainer,
  build,
  font,
} from "@officedk/pptxdk";
import {
  createImporter,
  selectCapabilities,
} from "@officedk/pptxdk/capabilities";
import { importPptxFile, previewPng } from "@officedk/pptxdk/node";
import { preview } from "@officedk/pptxdk/preview";
import { Deck, Slide, Text } from "@officedk/pptxdk/react";
import { decodePng } from "@pptxdk/preview/png";
import { validatePptx } from "@pptxdk/validation";
import { FlateErrorCode, strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createElement } from "react";
import { describe, it, vi } from "vitest";

const jostBytes = new Uint8Array(
  readFileSync(new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url)),
);
const jostFont = font("Jost*", [{ weight: 400, data: jostBytes }]);

describe("pptxdk import -> edit -> resolve/preview/emit/build roundtrip", () => {
  it("imports a Transitional single-slide text PPTX, detaches from input bytes, edits text, previews with Font, and re-emits valid OOXML", async () => {
    const initial = await build(
      createElement(
        Deck,
        { width: 640, height: 360 },
        createElement(
          Slide,
          { id: "cover" },
          createElement(
            Text,
            {
              id: "title",
              name: "Title Box",
              style: {
                position: "absolute",
                left: 40,
                top: 36,
                width: 360,
                height: 60,
                fontFamily: "Jost*",
                fontSize: "24pt",
                color: "#0F172A",
                align: "left",
                verticalAlign: "top",
              },
            },
            "Original Slide Title",
          ),
        ),
      ),
    );

    const inputCopy = Buffer.from(initial.pptx);
    const pending = importPptx(inputCopy);
    inputCopy.fill(0);
    assert(pending instanceof Promise);
    const imported = await pending;

    assert.equal(imported.report.evidence, "import");
    assert.equal(
      imported.report.sourceFormat,
      "ECMA-376 5th edition Transitional",
    );
    assert.equal(imported.report.slideCount, 1);
    assert.deepEqual(imported.report.diagnostics, []);

    const slideNode = imported.document.query.get("cover").node;
    const textNode = slideNode.children.find(
      (child): child is RichTextContainer => child instanceof RichTextContainer,
    );
    assert.ok(textNode !== undefined);

    textNode.content("Edited Slide Title");
    textNode.style({ fontFamily: jostFont, color: "#1D4ED8" });

    const resolved = await resolve(imported.document);
    const painted = await preview(imported.document);
    const pngPreviewed = await previewPng(imported.document);
    const emitted = await emit(resolved);
    const rebuilt = await build(imported.document);

    assert.equal(painted.pages.length, 1);
    assert.deepEqual(painted.pages[0]?.errors, []);
    assert.deepEqual(painted.pages[0]?.placeholders, []);
    assert.equal("png" in painted.pages[0], false);
    assert.ok(painted.pages[0]?.svg?.includes('fill="#1D4ED8"'));
    assert.ok(pngPreviewed.pages[0]?.png instanceof Uint8Array);
    const png = decodePng(pngPreviewed.pages[0].png);
    assert.equal(png.width, 640);
    assert.equal(png.height, 360);

    for (const pptxBytes of [emitted.pptx, rebuilt.pptx]) {
      const validated = await validatePptx(pptxBytes);
      assert.deepEqual(validated.errors, []);
      assert.equal(validated.slides.length, 1);
      assert.equal(validated.slides[0]?.id, "cover");
      assert.equal(validated.slides[0]?.objects.length, 1);
      const obj = validated.slides[0].objects[0]!;
      assert.equal(obj.name, "Title Box");
      assert.equal(obj.text?.text, "Edited Slide Title");
      assert.equal(obj.text?.paragraphs[0]?.runs[0]?.fontSizePt, 24);
      assert.equal(obj.text?.paragraphs[0]?.runs[0]?.color, "#1D4ED8");
      assert.deepEqual(obj.boxEmu, {
        x: 40 * 9525,
        y: 36 * 9525,
        width: 360 * 9525,
        height: 60 * 9525,
      });
    }
  });

  it("imports large slide XML from module stdin and strict Node processes", async () => {
    const { pptx } = await build(
      <Deck width={640} height={360}>
        <Slide id="first" />
        <Slide id="second" />
      </Deck>,
    );
    const entries = unzipSync(pptx);
    const firstSlide = "ppt/slides/slide1.xml";
    // XML permits trailing whitespace, so the slide stays valid beyond the 512 KiB threshold.
    entries[firstSlide] = strToU8(
      strFromU8(entries[firstSlide]!) + " ".repeat(512 * 1024),
    );
    const archive = Buffer.from(zipSync(entries)).toString("base64");
    const script = `
      import assert from "node:assert/strict";
      import { importPptx } from "@officedk/pptxdk";
      const { document, report } = await importPptx(Buffer.from("${archive}", "base64"));
      assert.equal(report.slideCount, 2);
      assert.equal(document.query.get("first").node.id, "first");
      assert.equal(document.query.get("second").node.id, "second");
    `;
    for (const flag of ["--input-type=module", "--use-strict"]) {
      const child = spawnSync(
        process.execPath,
        ["--conditions=source", flag, "-"],
        {
          cwd: new URL("../", import.meta.url),
          input: script,
          encoding: "utf8",
        },
      );
      assert.equal(child.status, 0, child.stderr);
    }
  });

  it("reports corrupt archives for non-byte input and invalid DEFLATE data", async () => {
    const corrupt = zipSync({ a: strToU8("example") });
    // A one-byte filename follows the 30-byte local header. Block type 3 is reserved.
    corrupt[31] = 0x07;
    for (const input of [corrupt, "example"]) {
      await assert.rejects(
        // @ts-expect-error JavaScript callers can pass a non-byte input.
        importPptx(input),
        (error) =>
          error instanceof ImportError &&
          error.issue.code === "corrupt-archive",
      );
    }
  });

  it("preserves host errors raised while reading archive entry names", async () => {
    const archive = zipSync({ "例.xml": strToU8("<example/>") });
    const failures = [
      Object.assign(new Error("host decoder failed"), { code: 999 }),
      Object.assign(new Error("host decoder unavailable"), {
        code: FlateErrorCode.InvalidZipData,
      }),
      // DOMException exposes a legacy numeric code (0 for EncodingError), just like fflate.
      new DOMException("host decoder failed", "EncodingError"),
    ];
    const decoder = vi.spyOn(TextDecoder.prototype, "decode");
    try {
      for (const failure of failures) {
        decoder.mockImplementationOnce(() => {
          throw failure;
        });
        await assert.rejects(importPptx(archive), (error) => error === failure);
      }
    } finally {
      decoder.mockRestore();
    }
  });

  it("rejects an in-flight byte import with the original cancellation reason", async () => {
    const input = await build(
      <Deck width={640} height={360}>
        <Slide id="first" />
        <Slide id="second" />
      </Deck>,
    );
    // Load the handlers before timing cancellation of the running import.
    await importPptx(input.pptx);
    const controller = new AbortController();
    const reason = new Error("cancelled while importing bytes");

    const pending = importPptx(Buffer.from(input.pptx), {
      signal: controller.signal,
    });
    setTimeout(() => controller.abort(reason), 0);

    await assert.rejects(pending, (error: unknown) => error === reason);
  });

  it("supports selective capability import via @officedk/pptxdk/capabilities without loading unselected modules, React, or preview", async () => {
    const sample = await build(
      createElement(
        Deck,
        { width: 480, height: 270 },
        createElement(
          Slide,
          { id: "trimmed" },
          createElement(
            Text,
            {
              id: "t1",
              name: "Label",
              style: {
                position: "absolute",
                left: 16,
                top: 16,
                width: 200,
                height: 40,
              },
            },
            "Selective Import",
          ),
        ),
      ),
    );
    const textOnly = await selectCapabilities(["text"]);
    const selectiveImporter = createImporter(textOnly);
    const res = await selectiveImporter(sample.pptx);
    assert.equal(res.report.slideCount, 1);
  });

  it("reads PPTX files via @officedk/pptxdk/node importPptxFile and surfaces ImportError on invalid files", async () => {
    const sample = await build(
      createElement(
        Deck,
        { width: 320, height: 180 },
        createElement(
          Slide,
          { id: "file-slide" },
          createElement(
            Text,
            {
              id: "msg",
              name: "Msg",
              style: {
                position: "absolute",
                left: 10,
                top: 10,
                width: 150,
                height: 32,
              },
            },
            "From File",
          ),
        ),
      ),
    );

    const dir = await mkdtemp(join(tmpdir(), "pptxdk-import-node-"));
    try {
      const validPath = join(dir, "valid.pptx");
      const corruptPath = join(dir, "corrupt.pptx");
      await writeFile(validPath, sample.pptx);
      await writeFile(corruptPath, new Uint8Array([9, 8, 7, 6]));

      const imported = await importPptxFile(validPath);
      assert.equal(imported.report.slideCount, 1);
      assert.deepEqual(imported.report.diagnostics, []);

      const rebuilt = await build(imported.document);
      const validated = await validatePptx(rebuilt.pptx);
      assert.deepEqual(validated.errors, []);
      assert.equal(validated.slides[0]?.objects[0]?.text?.text, "From File");

      await assert.rejects(
        () => importPptxFile(corruptPath),
        (error: unknown) =>
          error instanceof ImportError &&
          error.issue.code === "corrupt-archive",
      );

      const controller = new AbortController();
      const reason = new Error("aborted file import");
      controller.abort(reason);
      await assert.rejects(
        () => importPptxFile(validPath, { signal: controller.signal }),
        (error: unknown) => error === reason,
      );
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it("reports exact part and xpath for unconsumed XML inside a text box while keeping the text editable", async () => {
    const base = await build(
      createElement(
        Deck,
        { width: 480, height: 270 },
        createElement(
          Slide,
          { id: "s1" },
          createElement(
            Text,
            {
              id: "t1",
              name: "Box",
              style: {
                position: "absolute",
                left: 20,
                top: 20,
                width: 200,
                height: 40,
              },
            },
            "Keep text",
          ),
        ),
      ),
    );
    const entries = unzipSync(base.pptx);
    const slideXml = strFromU8(entries["ppt/slides/slide1.xml"]!);
    entries["ppt/slides/slide1.xml"] = strToU8(
      slideXml
        .replace("<a:bodyPr ", '<a:bodyPr vert="eaVert" ')
        .replace("<a:noFill/>", "<a:noFill/><p:unknownUnconsumed/>"),
    );
    const mutatedPptx = zipSync(entries);

    const pendingImport = importPptx(mutatedPptx);
    mutatedPptx.fill(0);
    const imported = await pendingImport;

    assert.equal(imported.report.diagnostics.length, 2);
    const unconsumedAttr = imported.report.diagnostics.find(
      (d) => d.code === "unconsumed-xml" && d.kind === "attribute",
    );
    const unconsumedEl = imported.report.diagnostics.find(
      (d) => d.code === "unconsumed-xml" && d.kind === "element",
    );
    assert.ok(
      unconsumedAttr !== undefined && unconsumedAttr.code === "unconsumed-xml",
    );
    assert.equal(unconsumedAttr.localName, "vert");
    assert.equal(unconsumedAttr.location.part, "ppt/slides/slide1.xml");
    assert.ok(unconsumedAttr.location.xpath?.endsWith("/a:bodyPr/@vert"));

    assert.ok(
      unconsumedEl !== undefined && unconsumedEl.code === "unconsumed-xml",
    );
    assert.equal(unconsumedEl.localName, "unknownUnconsumed");
    assert.equal(unconsumedEl.location.part, "ppt/slides/slide1.xml");
    assert.ok(
      unconsumedEl.location.xpath?.endsWith("/p:spPr/p:unknownUnconsumed"),
    );

    const textNode = imported.document.query
      .get("s1")
      .node.children.find(
        (child): child is RichTextContainer =>
          child instanceof RichTextContainer,
      );
    assert.ok(textNode !== undefined);
    textNode.content("Still editable");

    const rebuilt = await build(imported.document);
    const validated = await validatePptx(rebuilt.pptx);
    assert.deepEqual(validated.errors, []);
    assert.equal(validated.slides[0]?.objects[0]?.text?.text, "Still editable");
  });
});
