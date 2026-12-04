import { readFileSync } from "node:fs";
import { deflateSync } from "node:zlib";

import {
  emit,
  fade,
  repeat,
  resolve,
  BuildError,
  CodegenError,
  CommonContainer,
  CommonNode,
  build,
  buildDiagnosticSchema,
  codegen,
  codegenDiagnosticSchema,
  createMorphScope,
  createMotionScopeHandle,
  font,
  preset,
  previewErrorSchema,
  previewPlaceholderSchema,
  targets,
  type BuildDiagnostic,
  type CodegenDiagnostic,
  type PreviewError,
} from "@officedk/pptxdk";
import {
  createResolver,
  createCodegen,
  selectCapabilities,
} from "@officedk/pptxdk/capabilities";
import {
  buildDiagnosticSchema as nodeBuildDiagnosticSchema,
  buildFromSource,
  previewErrorSchema as nodePreviewErrorSchema,
  previewPlaceholderSchema as nodePreviewPlaceholderSchema,
  type BuildDiagnostic as NodeSubpathDiagnostic,
} from "@officedk/pptxdk/node";
import {
  paint,
  preview,
  previewErrorSchema as previewSubpathErrorSchema,
  previewPlaceholderSchema as previewSubpathPlaceholderSchema,
} from "@officedk/pptxdk/preview";
import {
  Deck,
  Image,
  Shape,
  Slide,
  Text,
  appendJSX,
  buildDiagnosticSchema as reactBuildDiagnosticSchema,
  expandDocument,
  type BuildDiagnostic as ReactSubpathDiagnostic,
} from "@officedk/pptxdk/react";
import {
  audio,
  box,
  buildDiagnosticSchema as vanillaBuildDiagnosticSchema,
  cell,
  chart,
  deck,
  defineSlideLayout,
  group,
  image,
  line,
  motionScope,
  paragraph,
  notes,
  placeholder,
  row,
  section,
  shape,
  slide,
  slideLayout,
  slideMaster,
  step,
  table,
  text,
  video,
  type BuildDiagnostic as VanillaSubpathDiagnostic,
} from "@officedk/pptxdk/vanilla";
import { boxCapability } from "@pptxdk/core/capabilities/box";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";

const jostRegularBytes = readFileSync(
  new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url),
);

const jostFont = font("Jost*", [{ weight: 400, data: jostRegularBytes }]);

function withSyntheticFontTable(source: Buffer, tag: string): Uint8Array {
  const numTables = source.readUInt16BE(4);
  const headerSize = 12 + numTables * 16;
  const nextNumTables = numTables + 1;
  const nextHeaderSize = 12 + nextNumTables * 16;
  const records: {
    tag: string;
    checkSum: number;
    offset: number;
    length: number;
  }[] = [];
  for (let i = 0; i < numTables; i += 1) {
    const off = 12 + i * 16;
    records.push({
      tag: source.subarray(off, off + 4).toString("ascii"),
      checkSum: source.readUInt32BE(off + 4),
      offset: source.readUInt32BE(off + 8) + 16,
      length: source.readUInt32BE(off + 12),
    });
  }
  records.push({
    tag,
    checkSum: 0,
    offset: source.length + 16,
    length: 16,
  });
  records.sort((a, b) => (a.tag < b.tag ? -1 : a.tag > b.tag ? 1 : 0));
  const out = Buffer.alloc(source.length + 32);
  source.copy(out, 0, 0, 12);
  out.writeUInt16BE(nextNumTables, 4);
  const entrySelector = Math.floor(Math.log2(nextNumTables));
  const searchRange = (1 << entrySelector) * 16;
  out.writeUInt16BE(searchRange, 6);
  out.writeUInt16BE(entrySelector, 8);
  out.writeUInt16BE(nextNumTables * 16 - searchRange, 10);
  for (let i = 0; i < records.length; i += 1) {
    const off = 12 + i * 16;
    out.write(records[i]!.tag, off, 4, "ascii");
    out.writeUInt32BE(records[i]!.checkSum, off + 4);
    out.writeUInt32BE(records[i]!.offset, off + 8);
    out.writeUInt32BE(records[i]!.length, off + 12);
  }
  source.copy(out, nextHeaderSize, headerSize);
  return new Uint8Array(out);
}

const colorFont = font(
  "ColrJost",
  [{ weight: 400, data: withSyntheticFontTable(jostRegularBytes, "COLR") }],
  { substitute: true },
);

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (const byte of bytes) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit += 1) {
      crc = (crc >>> 1) ^ ((crc & 1) !== 0 ? 0xedb88320 : 0);
    }
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function pngChunk(type: string, data: Uint8Array): Buffer {
  const typeBuf = Buffer.from(type, "ascii");
  const lenBuf = Buffer.alloc(4);
  lenBuf.writeUInt32BE(data.byteLength, 0);
  const body = Buffer.concat([typeBuf, Buffer.from(data)]);
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(body), 0);
  return Buffer.concat([lenBuf, body, crcBuf]);
}

function createSolidPng(width: number, height: number): Uint8Array {
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  const rowSize = 1 + width * 4;
  const raw = Buffer.alloc(height * rowSize);
  for (let y = 0; y < height; y += 1) {
    raw[y * rowSize] = 0;
    for (let x = 0; x < width; x += 1) {
      const idx = y * rowSize + 1 + x * 4;
      raw[idx] = 0x25;
      raw[idx + 1] = 0x63;
      raw[idx + 2] = 0xeb;
      raw[idx + 3] = 0xff;
    }
  }
  const idat = deflateSync(raw);
  return new Uint8Array(
    Buffer.concat([
      Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
      pngChunk("IHDR", ihdr),
      pngChunk("IDAT", idat),
      pngChunk("IEND", new Uint8Array(0)),
    ]),
  );
}

const validPngBytes = createSolidPng(4, 4);
const corruptPngBytes = (() => {
  const copy = new Uint8Array(validPngBytes);
  const idatOffset = Buffer.from(copy).indexOf(Buffer.from("IDAT"));
  copy[idatOffset + 6] = (copy[idatOffset + 6] ?? 0) ^ 0xff;
  copy[idatOffset + 7] = (copy[idatOffset + 7] ?? 0) ^ 0xff;
  return copy;
})();

describe("typed stage errors & schemas — CodegenDiagnostic union", () => {
  it("narrows CodegenDiagnostic by code with path, optional field, and branch payloads without severity", () => {
    const bareCodegen = createCodegen([]);

    const unexpressibleDoc = deck({
      width: Number.NaN,
      height: 540,
    }).append(slide({ id: "s1" }));

    let unexpressibleDiag: CodegenDiagnostic | undefined;
    try {
      codegen(unexpressibleDoc, { target: "vanilla" });
      expect.unreachable("Expected CodegenError on NaN width");
    } catch (error) {
      expect(error).toBeInstanceOf(CodegenError);
      unexpressibleDiag = (error as CodegenError).diagnostics[0];
    }
    expect(unexpressibleDiag).toBeDefined();
    expect("severity" in (unexpressibleDiag as object)).toBe(false);
    expect(codegenDiagnosticSchema.parse(unexpressibleDiag)).toEqual(
      unexpressibleDiag,
    );
    if (unexpressibleDiag?.code === "unexpressible-value") {
      expect(unexpressibleDiag.path).toBe("deck@width");
      expect(unexpressibleDiag.field).toBe("width");
    } else {
      expect.unreachable(
        `Expected unexpressible-value, received ${unexpressibleDiag?.code}`,
      );
    }

    const unsupportedPropDoc = deck({ width: 960, height: 540 }).append(
      slide({ id: "s1", transition: { type: "transition", kind: "fade" } }),
    );
    let unsupportedPropDiag: CodegenDiagnostic | undefined;
    try {
      bareCodegen(unsupportedPropDoc, { target: "react" });
      expect.unreachable("Expected CodegenError on unsupported slide property");
    } catch (error) {
      expect(error).toBeInstanceOf(CodegenError);
      unsupportedPropDiag = (error as CodegenError).diagnostics[0];
    }
    expect(unsupportedPropDiag).toBeDefined();
    expect("severity" in (unsupportedPropDiag as object)).toBe(false);
    expect(codegenDiagnosticSchema.parse(unsupportedPropDiag)).toEqual(
      unsupportedPropDiag,
    );
    if (unsupportedPropDiag?.code === "unsupported-slide-property") {
      expect(unsupportedPropDiag.path).toBe("deck/slide[s1]@transition");
      expect(unsupportedPropDiag.field).toBe("transition");
    } else {
      expect.unreachable(
        `Expected unsupported-slide-property, received ${unsupportedPropDiag?.code}`,
      );
    }

    expect(
      codegenDiagnosticSchema.safeParse({
        code: "unsupported-declaration",
        path: "deck/slide[s1]/custom[c1]",
        message: "Unsupported node",
        declaration: "custom",
      }).success,
    ).toBe(true);
    expect(
      codegenDiagnosticSchema.safeParse({
        code: "unsupported-declaration",
        path: "deck/slide[s1]/custom[c1]",
        message: "Missing declaration field",
      }).success,
    ).toBe(false);
    expect(
      codegenDiagnosticSchema.safeParse({
        severity: "error",
        code: "invalid-options",
        path: "deck",
        message: "Legacy severity field",
      }).success,
    ).toBe(false);
  });
});

describe("typed stage errors & schemas — PreviewError, PreviewPlaceholder, and page isolation", () => {
  it("exports identical previewErrorSchema and previewPlaceholderSchema across ., ./preview, and ./node", () => {
    expect(previewErrorSchema).toBeDefined();
    expect(previewPlaceholderSchema).toBeDefined();
    expect(previewSubpathErrorSchema).toBe(previewErrorSchema);
    expect(nodePreviewErrorSchema).toBe(previewErrorSchema);

    expect(previewSubpathPlaceholderSchema).toBe(previewPlaceholderSchema);
    expect(nodePreviewPlaceholderSchema).toBe(previewPlaceholderSchema);
  });

  it("records typed PreviewError variants on failed pages, omits svg/png on failed pages, and renders healthy sibling pages across JSX and vanilla", async () => {
    const missingFontToken = font("Unbundled Sans");

    const jsxDeck = (
      <Deck width={320} height={180}>
        <Slide id="missing-font-page">
          <Text
            id="t-missing"
            style={{
              position: "absolute",
              left: 16,
              top: 16,
              width: 200,
              height: 48,
              fontFamily: missingFontToken,
              fontWeight: 700,
              fontStyle: "italic",
            }}
          >
            System font text
          </Text>
        </Slide>
        <Slide id="unsupported-font-page">
          <Text
            id="t-colr"
            style={{
              position: "absolute",
              left: 16,
              top: 16,
              width: 200,
              height: 48,
              fontFamily: colorFont,
            }}
          >
            Color font
          </Text>
        </Slide>
        <Slide id="missing-glyph-page">
          <Text
            id="t-glyph"
            style={{
              position: "absolute",
              left: 16,
              top: 16,
              width: 200,
              height: 48,
              fontFamily: jostFont,
            }}
          >
            汉A
          </Text>
        </Slide>
        <Slide id="corrupt-image-page">
          <Image
            id="img-corrupt"
            src={corruptPngBytes}
            style={{
              position: "absolute",
              left: 16,
              top: 16,
              width: 64,
              height: 64,
            }}
          />
        </Slide>
        <Slide id="healthy-page">
          <Shape
            id="ok-box"
            style={{
              position: "absolute",
              left: 20,
              top: 20,
              width: 120,
              height: 80,
              background: "#0D9488",
            }}
          />
        </Slide>
      </Deck>
    );

    const vanillaDeck = deck({ width: 320, height: 180 }).append(
      slide({ id: "missing-font-page" }).append(
        text("System font text", {
          id: "t-missing",
          style: {
            position: "absolute",
            left: 16,
            top: 16,
            width: 200,
            height: 48,
            fontFamily: missingFontToken,
            fontWeight: 700,
            fontStyle: "italic",
          },
        }),
      ),
      slide({ id: "unsupported-font-page" }).append(
        text("Color font", {
          id: "t-colr",
          style: {
            position: "absolute",
            left: 16,
            top: 16,
            width: 200,
            height: 48,
            fontFamily: colorFont,
          },
        }),
      ),
      slide({ id: "missing-glyph-page" }).append(
        text("汉A", {
          id: "t-glyph",
          style: {
            position: "absolute",
            left: 16,
            top: 16,
            width: 200,
            height: 48,
            fontFamily: jostFont,
          },
        }),
      ),
      slide({ id: "corrupt-image-page" }).append(
        image({
          id: "img-corrupt",
          src: corruptPngBytes,
          style: {
            position: "absolute",
            left: 16,
            top: 16,
            width: 64,
            height: 64,
          },
        }),
      ),
      slide({ id: "healthy-page" }).append(
        shape({
          id: "ok-box",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 120,
            height: 80,
            background: "#0D9488",
          },
        }),
      ),
    );

    // PPTX build without embedFonts succeeds even when preview fails on font/pixel limits.
    const builtVanilla = await build(vanillaDeck);
    expect(builtVanilla.pptx.byteLength).toBeGreaterThan(0);

    for (const candidate of [jsxDeck, vanillaDeck]) {
      const result = await preview(candidate);
      expect(result.pages).toHaveLength(5);

      const [p1, p2, p3, p4, p5] = result.pages;

      // Page 1: preview-missing-font (carries family, weight, style)
      expect(p1?.svg).toBeUndefined();
      expect("png" in (p1 ?? {})).toBe(false);
      expect(p1?.errors).toHaveLength(1);
      const err1: PreviewError | undefined = p1?.errors[0];
      expect(previewErrorSchema.parse(err1)).toEqual(err1);
      expect("severity" in (err1 as object)).toBe(false);
      if (err1?.code === "preview-missing-font") {
        expect(err1.path).toBe("deck/slide[missing-font-page]/text[t-missing]");
        expect(err1.font).toEqual({
          family: "Unbundled Sans",
          weight: 700,
          style: "italic",
        });
      } else {
        expect.unreachable(`Expected preview-missing-font, got ${err1?.code}`);
      }

      // Page 2: preview-unsupported-font
      expect(p2?.svg).toBeUndefined();
      expect("png" in (p2 ?? {})).toBe(false);
      expect(p2?.errors).toHaveLength(1);
      const err2 = p2?.errors[0];
      expect(previewErrorSchema.parse(err2)).toEqual(err2);
      if (err2?.code === "preview-unsupported-font") {
        expect(err2.path).toBe(
          "deck/slide[unsupported-font-page]/text[t-colr]",
        );
        expect(err2.font.family).toBe("ColrJost");
      } else {
        expect.unreachable(
          `Expected preview-unsupported-font, got ${err2?.code}`,
        );
      }

      // Page 3: preview-missing-glyph
      expect(p3?.svg).toBeUndefined();
      expect("png" in (p3 ?? {})).toBe(false);
      expect(p3?.errors).toHaveLength(1);
      const err3 = p3?.errors[0];
      expect(previewErrorSchema.parse(err3)).toEqual(err3);
      if (err3?.code === "preview-missing-glyph") {
        expect(err3.path).toBe("deck/slide[missing-glyph-page]/text[t-glyph]");
        expect(err3.font).toEqual({
          family: "Jost*",
          weight: 400,
          style: "normal",
        });
        expect(err3.characters).toEqual(["汉"]);
      } else {
        expect.unreachable(`Expected preview-missing-glyph, got ${err3?.code}`);
      }

      // Page 4: preview-corrupt-image
      expect(p4?.svg).toBeUndefined();
      expect("png" in (p4 ?? {})).toBe(false);
      expect(p4?.errors).toHaveLength(1);
      const err4 = p4?.errors[0];
      expect(previewErrorSchema.parse(err4)).toEqual(err4);
      if (err4?.code === "preview-corrupt-image") {
        expect(err4.path).toBe(
          "deck/slide[corrupt-image-page]/image[img-corrupt]",
        );
        expect(err4.format).toBe("png");
      } else {
        expect.unreachable(`Expected preview-corrupt-image, got ${err4?.code}`);
      }

      // Page 5: healthy sibling renders SVG normally with zero errors and no png field
      expect(p5?.errors).toEqual([]);
      expect(p5?.placeholders).toEqual([]);
      expect(typeof p5?.svg).toBe("string");
      expect(p5?.svg).toContain("<svg");
      expect("png" in (p5 ?? {})).toBe(false);
    }
  });

  it("records preview-unsupported-capability when an object capability omits paint while rendering sibling pages", async () => {
    const resolveCustom = createResolver([
      ...(await selectCapabilities(["shape"])),
      {
        declaration: "custom-unpainted",
        bind(input) {
          const authorId =
            typeof input.props["id"] === "string"
              ? input.props["id"]
              : undefined;
          return {
            contract: {
              nativeKind: "sp",
              layoutStyle: {
                position: "absolute",
                left: 10,
                top: 10,
                width: 80,
                height: 40,
              },
            },
            resolve(ctx) {
              return {
                observation: {
                  id: ctx.id,
                  ...(authorId === undefined ? {} : { authorId }),
                  kind: "custom-unpainted",
                  name: "Custom 1",
                  box: ctx.layoutBox ?? { x: 10, y: 10, width: 80, height: 40 },
                },
                extensions: [],
                emit() {
                  return { xml: "<p:sp/>" };
                },
              };
            },
          };
        },
      },
    ]);

    const doc = deck({ width: 240, height: 140 }).append(
      slide({ id: "unpainted-slide" }).append(
        new CommonNode("custom-unpainted", "custom-unpainted", { id: "u1" }),
      ),
      slide({ id: "painted-slide" }).append(
        shape({
          id: "s1",
          style: {
            position: "absolute",
            left: 12,
            top: 12,
            width: 100,
            height: 60,
            background: "#2563EB",
          },
        }),
      ),
    );

    const painted = await paint(await resolveCustom(doc));
    expect(painted.pages).toHaveLength(2);
    const [failedPage, okPage] = painted.pages;
    expect(failedPage?.svg).toBeUndefined();
    expect("png" in (failedPage ?? {})).toBe(false);
    expect(failedPage?.errors).toHaveLength(1);
    const capErr = failedPage?.errors[0];
    expect(previewErrorSchema.parse(capErr)).toEqual(capErr);
    if (capErr?.code === "preview-unsupported-capability") {
      expect(capErr.path).toBe(
        "deck/slide[unpainted-slide]/custom-unpainted[u1]",
      );
      expect(capErr.capability).toBe("custom-unpainted");
    } else {
      expect.unreachable(
        `Expected preview-unsupported-capability, got ${capErr?.code}`,
      );
    }

    expect(okPage?.errors).toEqual([]);
    expect(okPage?.svg).toContain("<svg");
    expect("png" in (okPage ?? {})).toBe(false);
  });

  it("renders external images offline as deterministic placeholders with PreviewPageResult.placeholders and ResolvedObject.image without errors or warnings", async () => {
    const heroUrl = "https://cdn.example.com/hero.png";
    const badgeUrl = "https://cdn.example.com/badge.png";

    const doc = deck({ width: 360, height: 200 }).append(
      slide({ id: "external-media" }).append(
        image({
          id: "hero-img",
          src: { externalUrl: heroUrl },
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 140,
            height: 90,
          },
        }),
        shape({
          id: "badge-shape",
          style: {
            position: "absolute",
            left: 180,
            top: 20,
            width: 120,
            height: 90,
            background: { image: { externalUrl: badgeUrl } },
          },
        }),
        image({
          id: "embedded-img",
          src: validPngBytes,
          style: {
            position: "absolute",
            left: 20,
            top: 125,
            width: 48,
            height: 48,
          },
        }),
      ),
    );

    const resolution = await resolve(doc);
    const heroLocator = resolution.slide("external-media").get("hero-img");
    expect(heroLocator.image).toEqual({
      kind: "external",
      id: "hero-img",
      path: "deck/slide[external-media]/image[hero-img]",
      url: heroUrl,
      placeholder: {
        id: "hero-img",
        path: "deck/slide[external-media]/image[hero-img]",
        url: heroUrl,
      },
    });

    const embeddedLocator = resolution
      .slide("external-media")
      .get("embedded-img");
    expect(embeddedLocator.image).toEqual({
      kind: "embedded",
      contentType: "image/png",
      width: 4,
      height: 4,
    });

    const previewed = await preview(doc);
    expect(previewed.pages).toHaveLength(1);
    const page = previewed.pages[0]!;
    expect(page.errors).toEqual([]);
    expect(typeof page.svg).toBe("string");
    expect(page.svg).toContain("<svg");
    expect(page.svg).toContain("<image");
    expect("png" in page).toBe(false);

    expect(page.placeholders).toEqual([
      {
        id: "hero-img",
        path: "deck/slide[external-media]/image[hero-img]",
        url: heroUrl,
      },
      {
        id: "badge-shape",
        path: "deck/slide[external-media]/shape[badge-shape]",
        url: badgeUrl,
      },
    ]);
    for (const item of page.placeholders) {
      expect(previewPlaceholderSchema.parse(item)).toEqual(item);
    }
  });

  it("emits zero runtime warnings across canvas/grid overflow, geometry clamping, table track deltas, overset text, and unbundled fixed-region fonts while preserving OOXML clamping and cell SVG clipping", async () => {
    const systemSans = font("System Sans");
    const doc = deck({ width: 320, height: 180 }).append(
      slide({ id: "painted-former-warnings" }).append(
        shape("Overset line one\nOverset line two\nOverset line three", {
          id: "clamped-overflow-shape",
          geometry: preset("roundRect", { adj: 95000 }),
          style: {
            position: "absolute",
            left: 220,
            top: 120,
            width: 160,
            height: 24,
            borderRadius: 40,
            background: "#DBEAFE",
            fontFamily: jostFont,
            fontSize: 18,
          },
        }),
        box({
          id: "overflowing-grid",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 100,
            height: 60,
            display: "grid",
            gridTemplateColumns: "80px 80px",
            gridTemplateRows: "40px",
          },
        }).append(
          shape({
            id: "grid-item-wide",
            style: {
              width: 120,
              height: 50,
              background: "#FCA5A5",
            },
          }),
        ),
        table({
          id: "clipped-table",
          columns: [90, 90],
          style: {
            position: "absolute",
            left: 10,
            top: 80,
            width: 120,
            height: 36,
            fontFamily: jostFont,
            fontSize: 16,
          },
        }).append(
          row({ style: { height: 22 } }).append(
            cell(
              "Long cell text that wraps onto multiple lines inside a fixed row",
              {
                id: "overset-cell",
              },
            ),
            cell("OK", { id: "ok-cell" }),
          ),
        ),
      ),
      slide({ id: "system-font-fixed", footer: "Confidential" }).append(
        text("Fixed-box system font", {
          id: "sys-text",
          style: {
            position: "absolute",
            left: 16,
            top: 16,
            width: 180,
            height: 40,
            fontFamily: systemSans,
          },
        }),
        chart({
          id: "sys-chart",
          title: "Revenue",
          style: {
            position: "absolute",
            left: 16,
            top: 64,
            width: 240,
            height: 100,
            fontFamily: systemSans,
            fontSize: 12,
          },
          groups: [
            {
              kind: "column",
              data: { kind: "shared-categories", categories: ["Q1", "Q2"] },
              series: [{ name: "Rev", values: [12, 18] }],
            },
          ],
        }),
        notes("Speaker notes with unbundled font", {
          style: { fontFamily: systemSans },
        }),
      ),
    );

    const resolution = await resolve(doc);
    expect("diagnostics" in resolution.report).toBe(false);

    const clampedShape = resolution
      .slide("painted-former-warnings")
      .get("clamped-overflow-shape");
    expect(clampedShape.textMetrics?.status).toBe("measured");
    if (clampedShape.textMetrics?.status === "measured") {
      expect(clampedShape.textMetrics.fits).toBe(false);
    }

    const sysText = resolution.slide("system-font-fixed").get("sys-text");
    expect(sysText.textMetrics).toEqual({
      status: "unmeasured",
      reason: "missing-font-resource",
      fonts: [{ family: "System Sans", weight: 400, style: "normal" }],
    });

    const built = await build(doc);
    expect("diagnostics" in built.report).toBe(false);

    // Verify OOXML roundRect adjustment clamping (<= 50000) is preserved in slide1.xml.
    const parts = unzipSync(built.pptx);
    const slide1Xml = strFromU8(parts["ppt/slides/slide1.xml"]!);
    expect(slide1Xml).toContain('fmla="val 50000"');

    // Preview Page 1: zero errors, no diagnostics property, and overset cell retains SVG <clipPath> from textMetrics.
    const paintedPage1 = await preview(doc, { pages: [1] });
    expect("diagnostics" in paintedPage1.report).toBe(false);
    expect(paintedPage1.pages[0]?.errors).toEqual([]);
    expect("diagnostics" in (paintedPage1.pages[0] ?? {})).toBe(false);
    expect(paintedPage1.pages[0]?.svg).toContain("<clipPath");
    expect("png" in (paintedPage1.pages[0] ?? {})).toBe(false);
  });
});

async function captureAsyncBuildDiagnostic(
  fn: () => Promise<unknown>,
): Promise<BuildDiagnostic> {
  try {
    await fn();
    return expect.unreachable("Expected async BuildError to be thrown");
  } catch (error) {
    expect(error).toBeInstanceOf(BuildError);
    const diag = (error as BuildError).diagnostics[0];
    expect(diag).toBeDefined();
    expect("severity" in (diag as object)).toBe(false);
    const parsed = buildDiagnosticSchema.safeParse(diag);
    expect(parsed.success).toBe(true);
    return diag!;
  }
}

describe("typed stage errors & schemas — BuildDiagnostic discriminated union", () => {
  it("exports identical buildDiagnosticSchema and BuildDiagnostic across ., ./node, ./vanilla, and ./react and rejects legacy severity", () => {
    expect(buildDiagnosticSchema).toBeDefined();
    expect(nodeBuildDiagnosticSchema).toBe(buildDiagnosticSchema);
    expect(vanillaBuildDiagnosticSchema).toBe(buildDiagnosticSchema);
    expect(reactBuildDiagnosticSchema).toBe(buildDiagnosticSchema);

    const sample: BuildDiagnostic = {
      code: "invalid-options",
      path: "build",
      message: "Build options must be an object",
    };
    const asNode: NodeSubpathDiagnostic = sample;
    const asVanilla: VanillaSubpathDiagnostic = asNode;
    const asReact: ReactSubpathDiagnostic = asVanilla;
    expect(buildDiagnosticSchema.parse(asReact)).toEqual(sample);

    expect(
      buildDiagnosticSchema.safeParse({
        severity: "error",
        code: "invalid-options",
        path: "build",
        message: "Legacy severity field must be rejected",
      }).success,
    ).toBe(false);
  });

  it("locates invalid properties on slide slots and named layouts", async () => {
    const master = slideMaster({ id: "master" }).append(
      slideLayout({ id: "brand", layout: 17 } as never),
    );
    for (const [doc, path, field, code] of [
      [
        deck().append(slide({ id: "s", footer: { text: 4 as never } })),
        "deck/slide[s]",
        "footer.text",
        "invalid-prop",
      ],
      [
        deck().append(slide({ id: "s", slideNumber: { idx: -1 } })),
        "deck/slide[s]",
        "slideNumber.idx",
        "invalid-prop",
      ],
      [
        deck().append(master, slide({ id: "s" })),
        "deck/slide-master[master]/slide-layout[brand]",
        "layout",
        "invalid-prop",
      ],
      [
        deck().append(
          slideMaster({ id: "master" }).append(
            slideLayout({ id: "brand", background: 17 as never }),
          ),
          slide({ id: "s" }),
        ),
        "deck/slide-master[master]/slide-layout[brand]",
        "background",
        "invalid-prop",
      ],
      [
        deck().append(
          slideMaster({ id: "master" }).append(
            slideLayout(defineSlideLayout({ id: "brand" })).style({
              background: 17 as never,
            }),
          ),
          slide({ id: "s" }),
        ),
        "deck/slide-master[master]/slide-layout[brand]",
        "style.background",
        "invalid-style",
      ],
    ] as const) {
      expect(await captureAsyncBuildDiagnostic(() => build(doc))).toMatchObject(
        { code, path, field },
      );
    }
  });

  it("locates invalid fields in a selected geometry, error bar, or motion declaration", async () => {
    const style = { width: 100, height: 100 };
    const errorBarChart = (errorBars: never) =>
      chart({
        id: "data",
        style,
        groups: [
          {
            kind: "line",
            data: { kind: "shared-categories", categories: ["A", "B"] },
            series: [{ name: "S", values: [1, 2], errorBars }],
          },
        ],
      });
    for (const [node, path, field] of [
      [
        shape({
          id: "fig",
          style,
          geometry: { type: "preset", name: 4 as never },
        }),
        "shape[fig]",
        "geometry.name",
      ],
      [
        shape({
          id: "fig",
          style,
          geometry: { type: "wrong", name: "rect" } as never,
        }),
        "shape[fig]",
        "geometry.type",
      ],
      [
        errorBarChart({
          type: "custom",
          include: "plus",
          plus: [1, false],
        } as never),
        "chart[data]",
        "groups.0.series.0.errorBars.plus.1",
      ],
      [
        errorBarChart({ type: "fixed", value: "bad" } as never),
        "chart[data]",
        "groups.0.series.0.errorBars.value",
      ],
      [
        shape({ id: "fig", style, enter: { ...fade(), type: 3 as never } }),
        "shape[fig]",
        "enter.type",
      ],
      [
        shape({
          id: "fig",
          style,
          enter: repeat({ ...fade(), type: 4 as never }, 2),
        }),
        "shape[fig]",
        "enter.effect.type",
      ],
    ] as const) {
      expect(
        await captureAsyncBuildDiagnostic(() =>
          build(deck().append(slide({ id: "s" }).append(node))),
        ),
      ).toMatchObject({
        code: "invalid-prop",
        path: `deck/slide[s]/${path}`,
        field,
      });
    }
  });

  it("validates native effect durations before resolving or generating source", async () => {
    for (const duration of [4_294_967_295, 4_294_967_296]) {
      const doc = deck().append(
        slide({ id: "s" }).append(
          shape({
            id: "fig",
            style: { width: 100, height: 100 },
            enter: fade({ duration }),
          }),
        ),
      );
      for (const target of ["vanilla", "react"] as const) {
        if (duration === 4_294_967_295) codegen(doc, { target });
        else
          expect(() => codegen(doc, { target })).toThrowError(
            expect.objectContaining({
              diagnostics: [
                expect.objectContaining({ field: "enter.duration" }),
              ],
            }),
          );
      }
      if (duration === 4_294_967_295) await resolve(doc);
      else
        expect(
          await captureAsyncBuildDiagnostic(() => resolve(doc)),
        ).toMatchObject({
          code: "invalid-prop",
          path: "deck/slide[s]/shape[fig]",
          field: "enter.duration",
        });
    }
  });

  it("locates nested endpoint and motion properties on their author nodes", async () => {
    const contents = [
      [
        line({
          id: "wire",
          from: { id: "card", port: false as never },
          to: { x: 0, y: 0 },
        }),
        "line[wire]",
        "from.port",
      ],
      [
        text(paragraph("first").set({ enter: fade({ duration: 0 }) }), {
          id: "copy",
          style: { width: 80, height: 40 },
        }),
        "text[copy]/paragraph[1]",
        "enter.duration",
      ],
    ] as const;
    for (const [node, path, field] of contents) {
      const diagnostic = await captureAsyncBuildDiagnostic(() =>
        build(deck().append(slide({ id: "s1" }).append(node))),
      );
      expect(diagnostic).toMatchObject({
        code: "invalid-prop",
        path: `deck/slide[s1]/${path}`,
        field,
      });
    }
    const layout = defineSlideLayout({ name: "Default" });
    const document = deck().append(
      slideMaster({
        id: "owner",
        motion: {
          steps: [
            {
              trigger: "click",
              effects: [
                {
                  target: { spid: 2 },
                  effect: fade({ duration: 4_294_967_296 }),
                },
              ],
            },
          ],
        },
      }).append(slideLayout(layout)),
      slide({ id: "s1", layout }),
    );
    const diagnostic = await captureAsyncBuildDiagnostic(() => build(document));
    expect(diagnostic).toMatchObject({
      code: "invalid-prop",
      path: "deck/slide-master[owner]",
      field: "motion.steps.0.effects.0.effect.duration",
    });
  });

  it("produces unknown-prop, invalid-prop, invalid-style, invalid-structure, duplicate-id, broken-reference, and invalid-continuity with field and branch payloads", async () => {
    // 1. unknown-prop on props, style, and options
    const unknownNodeProp = await captureAsyncBuildDiagnostic(() =>
      resolve(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            new CommonNode("shape", "shape", {
              id: "sh1",
              bogusProp: 123,
              style: { width: 80, height: 40 },
            }),
          ),
        ),
      ),
    );
    if (unknownNodeProp.code === "unknown-prop") {
      expect(unknownNodeProp.path).toBe("deck/slide[s1]/shape[sh1]");
      expect(unknownNodeProp.prop).toBe("bogusProp");
      expect(unknownNodeProp.field).toBe("bogusProp");
      expect(unknownNodeProp.scope).toBe("props");
    } else {
      expect.unreachable(`Expected unknown-prop, got ${unknownNodeProp.code}`);
    }

    const unknownStyleProp = await captureAsyncBuildDiagnostic(() =>
      resolve(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            shape({
              id: "sh-style",
              style: {
                width: 80,
                height: 40,
                bogusStyle: "nope",
              } as never,
            }),
          ),
        ),
      ),
    );
    if (unknownStyleProp.code === "unknown-prop") {
      expect(unknownStyleProp.path).toBe("deck/slide[s1]/shape[sh-style]");
      expect(unknownStyleProp.prop).toBe("bogusStyle");
      expect(unknownStyleProp.field).toBe("style.bogusStyle");
      expect(unknownStyleProp.scope).toBe("style");
    } else {
      expect.unreachable(`Expected unknown-prop, got ${unknownStyleProp.code}`);
    }

    const validResolution = await resolve(
      deck({ width: 320, height: 180 }).append(slide({ id: "s1" })),
    );
    const unknownOptionProp = await captureAsyncBuildDiagnostic(() =>
      emit(validResolution, { unexpectedFlag: true } as never),
    );
    if (unknownOptionProp.code === "unknown-prop") {
      expect(unknownOptionProp.path).toBe("build");
      expect(unknownOptionProp.prop).toBe("unexpectedFlag");
      expect(unknownOptionProp.field).toBe("unexpectedFlag");
      expect(unknownOptionProp.scope).toBe("options");
    } else {
      expect.unreachable(
        `Expected unknown-prop, got ${unknownOptionProp.code}`,
      );
    }

    // 2. invalid-prop with localized field
    const invalidDeckWidth = await captureAsyncBuildDiagnostic(() =>
      resolve(deck({ width: -10, height: 180 }).append(slide({ id: "s1" }))),
    );
    if (invalidDeckWidth.code === "invalid-prop") {
      expect(invalidDeckWidth.path).toBe("deck");
      expect(invalidDeckWidth.field).toBe("width");
    } else {
      expect.unreachable(`Expected invalid-prop, got ${invalidDeckWidth.code}`);
    }

    // 3. invalid-style with localized field
    const invalidWidthStyle = await captureAsyncBuildDiagnostic(() =>
      resolve(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            shape({
              id: "bad-w",
              style: { width: -20, height: 40 },
            }),
          ),
        ),
      ),
    );
    if (invalidWidthStyle.code === "invalid-style") {
      expect(invalidWidthStyle.path).toBe("deck/slide[s1]/shape[bad-w]");
      expect(invalidWidthStyle.field).toBe("style.width");
    } else {
      expect.unreachable(
        `Expected invalid-style, got ${invalidWidthStyle.code}`,
      );
    }

    const invalidBgStyle = await captureAsyncBuildDiagnostic(() =>
      resolve(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            shape({
              id: "bad-bg",
              style: {
                width: 80,
                height: 40,
                background: "not-a-valid-color" as never,
              },
            }),
          ),
        ),
      ),
    );
    if (invalidBgStyle.code === "invalid-style") {
      expect(invalidBgStyle.path).toBe("deck/slide[s1]/shape[bad-bg]");
      expect(invalidBgStyle.field).toBe("style.background");
    } else {
      expect.unreachable(`Expected invalid-style, got ${invalidBgStyle.code}`);
    }

    // 4. invalid-structure
    const emptyGroupDiag = await captureAsyncBuildDiagnostic(() =>
      resolve(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(group({ id: "g-empty" })),
        ),
      ),
    );
    expect(emptyGroupDiag.code).toBe("invalid-structure");
    expect(emptyGroupDiag.path).toBe("deck/slide[s1]/group[g-empty]");

    // 5. duplicate-id
    const duplicateIdDiag = await captureAsyncBuildDiagnostic(() =>
      resolve(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            shape({ id: "dup", style: { width: 40, height: 40 } }),
            shape({ id: "dup", style: { width: 40, height: 40 } }),
          ),
        ),
      ),
    );
    if (duplicateIdDiag.code === "duplicate-id") {
      expect(duplicateIdDiag.path).toBe("deck/slide[s1]/shape[dup]");
      expect(duplicateIdDiag.field).toBe("id");
      expect(duplicateIdDiag.identifier).toBe("dup");
    } else {
      expect.unreachable(`Expected duplicate-id, got ${duplicateIdDiag.code}`);
    }

    // 6. broken-reference (slide link & unknown layout placeholder)
    const brokenLinkDiag = await captureAsyncBuildDiagnostic(() =>
      resolve(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            shape({
              id: "jump",
              link: { id: "nonexistent-slide" },
              style: { width: 80, height: 40 },
            }),
          ),
        ),
      ),
    );
    if (brokenLinkDiag.code === "broken-reference") {
      expect(brokenLinkDiag.path).toBe("deck/slide[s1]/shape[jump]");
      expect(brokenLinkDiag.field).toBe("link");
      expect(brokenLinkDiag.reference).toBe("nonexistent-slide");
      expect(brokenLinkDiag.targetKind).toBe("slide");
    } else {
      expect.unreachable(
        `Expected broken-reference, got ${brokenLinkDiag.code}`,
      );
    }

    const titleLayout = defineSlideLayout({
      id: "title-only",
      placeholders: {
        title: {
          type: "title",
          style: {
            position: "absolute",
            left: 20,
            top: 20,
            width: 200,
            height: 50,
          },
        },
      },
    });
    const brokenPhDiag = await captureAsyncBuildDiagnostic(() =>
      resolve(
        deck({ width: 320, height: 180 }).append(
          slideMaster({ id: "m1" }).append(slideLayout(titleLayout)),
          slide({ id: "s1", layout: titleLayout }).append(
            placeholder({ placeholder: "missingSlot" }),
          ),
        ),
      ),
    );
    if (brokenPhDiag.code === "broken-reference") {
      expect(brokenPhDiag.field).toBe("placeholder");
      expect(brokenPhDiag.reference).toBe("missingSlot");
      expect(brokenPhDiag.targetKind).toBe("placeholder");
    } else {
      expect.unreachable(`Expected broken-reference, got ${brokenPhDiag.code}`);
    }

    // 7. invalid-continuity
    const morphScope = createMorphScope();
    const continuityDiag = await captureAsyncBuildDiagnostic(() =>
      resolve(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            shape({
              id: "hero",
              name: "CustomHero",
              morphKey: morphScope.handle("hero"),
              style: { width: 80, height: 40 },
            }),
          ),
        ),
      ),
    );
    if (continuityDiag.code === "invalid-continuity") {
      expect(continuityDiag.path).toBe("deck/slide[s1]/shape[hero]");
      expect(continuityDiag.field).toBe("morphKey");
      expect(continuityDiag.reason).toBe("name-conflict");
    } else {
      expect.unreachable(
        `Expected invalid-continuity, got ${continuityDiag.code}`,
      );
    }
  });

  it("produces font-unavailable and font-missing-glyph across resolve and emit with structured font and character payloads", async () => {
    const unbundledFont = font("Unbundled Display");
    const nonEmbeddableJost = font(
      "Jost*",
      [{ weight: 400, data: jostRegularBytes }],
      { embeddable: false },
    );

    // 1. font-unavailable in resolve (content-sized Text)
    const resolveMissingFont = await captureAsyncBuildDiagnostic(() =>
      resolve(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            text("Auto-height headline", {
              id: "t-auto",
              style: {
                width: 200,
                fontFamily: unbundledFont,
                fontWeight: 700,
                fontStyle: "italic",
              },
            }),
          ),
        ),
      ),
    );
    if (resolveMissingFont.code === "font-unavailable") {
      expect(resolveMissingFont.path).toBe("deck/slide[s1]/text[t-auto]");
      expect(resolveMissingFont.font).toEqual({
        family: "Unbundled Display",
        weight: 700,
        style: "italic",
      });
      expect(resolveMissingFont.reason).toBe("missing-resource");
    } else {
      expect.unreachable(
        `Expected font-unavailable, got ${resolveMissingFont.code}`,
      );
    }

    // 2. font-unavailable in emit when embedFonts is requested on fixed-box system font
    const fixedSystemFontRes = await resolve(
      deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          text("Fixed-box headline", {
            id: "t-fixed",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 200,
              height: 48,
              fontFamily: unbundledFont,
            },
          }),
        ),
      ),
    );
    const emitMissingFont = await captureAsyncBuildDiagnostic(() =>
      emit(fixedSystemFontRes, { embedFonts: "full" }),
    );
    if (emitMissingFont.code === "font-unavailable") {
      expect(emitMissingFont.path).toBe("deck/slide[s1]/text[t-fixed]");
      expect(emitMissingFont.font).toEqual({
        family: "Unbundled Display",
        weight: 400,
        style: "normal",
      });
      expect(emitMissingFont.reason).toBe("missing-resource");
    } else {
      expect.unreachable(
        `Expected font-unavailable, got ${emitMissingFont.code}`,
      );
    }

    const nonEmbeddableRes = await resolve(
      deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          text("Non-embeddable", {
            id: "t-no-embed",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 200,
              height: 48,
              fontFamily: nonEmbeddableJost,
            },
          }),
        ),
      ),
    );
    const emitNotEmbeddable = await captureAsyncBuildDiagnostic(() =>
      emit(nonEmbeddableRes, { embedFonts: "subset" }),
    );
    if (emitNotEmbeddable.code === "font-unavailable") {
      expect(emitNotEmbeddable.font.family).toBe("Jost*");
      expect(emitNotEmbeddable.reason).toBe("not-embeddable");
    } else {
      expect.unreachable(
        `Expected font-unavailable, got ${emitNotEmbeddable.code}`,
      );
    }

    // 3. font-unavailable in content-sized resolve
    const resolveMissingGlyph = await captureAsyncBuildDiagnostic(() =>
      resolve(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            text("Hello 汉字", {
              id: "t-cjk",
              style: { width: 200, fontFamily: jostFont },
            }),
          ),
        ),
      ),
    );
    if (resolveMissingGlyph.code === "font-unavailable") {
      expect(resolveMissingGlyph.path).toBe("deck/slide[s1]/text[t-cjk]");
      expect(resolveMissingGlyph.font).toEqual({
        family: "Jost*",
        weight: 400,
        style: "normal",
      });
      expect(resolveMissingGlyph.reason).toBe("missing-glyphs");
      expect(resolveMissingGlyph.characters).toEqual(["汉", "字"]);
    } else {
      expect.unreachable(
        `Expected font-unavailable, got ${resolveMissingGlyph.code}`,
      );
    }

    // 4. font-missing-glyph in fixed-box emit with embedFonts ("full" and "subset")
    const fixedMissingGlyphRes = await resolve(
      deck({ width: 320, height: 180 }).append(
        slide({ id: "s1" }).append(
          text("Fixed 汉", {
            id: "t-fixed-cjk",
            style: {
              position: "absolute",
              left: 20,
              top: 20,
              width: 200,
              height: 48,
              fontFamily: jostFont,
            },
          }),
        ),
      ),
    );
    for (const mode of ["full", "subset"] as const) {
      const emitMissingGlyph = await captureAsyncBuildDiagnostic(() =>
        emit(fixedMissingGlyphRes, { embedFonts: mode }),
      );
      if (emitMissingGlyph.code === "font-missing-glyph") {
        expect(emitMissingGlyph.path).toBe("deck/slide[s1]/text[t-fixed-cjk]");
        expect(emitMissingGlyph.font).toEqual({
          family: "Jost*",
          weight: 400,
          style: "normal",
        });
        expect(emitMissingGlyph.characters).toEqual(["汉"]);
      } else {
        expect.unreachable(
          `Expected font-missing-glyph for ${mode}, got ${emitMissingGlyph.code}`,
        );
      }
    }
  });

  it("produces target-violation, missing-capability, invalid-resource, invalid-options, and render-failed across SDK entries", async () => {
    // 1. target-violation on baselineOnly target with p14 sections
    const sectionedRes = await resolve(
      deck({ width: 320, height: 180 }).append(
        section({ name: "Intro" }).append(slide({ id: "s1" })),
      ),
    );
    const targetDiag = await captureAsyncBuildDiagnostic(() =>
      emit(sectionedRes, { target: targets.baselineOnly }),
    );
    if (targetDiag.code === "target-violation") {
      expect(targetDiag.path).toBe("deck/sections");
      expect(targetDiag.target).toBe("baseline-only");
      expect(targetDiag.extension).toBe("p14");
      expect(targetDiag.mechanism).toBe("sections");
    } else {
      expect.unreachable(`Expected target-violation, got ${targetDiag.code}`);
    }

    // 2. missing-capability in selectCapabilities and bare createResolver
    const unknownCapDiag = await captureAsyncBuildDiagnostic(() =>
      selectCapabilities(["nonexistent-cap" as never]),
    );
    if (unknownCapDiag.code === "missing-capability") {
      expect(unknownCapDiag.path).toBe("build.capabilities[0]");
      expect(unknownCapDiag.capability).toBe("nonexistent-cap");
    } else {
      expect.unreachable(
        `Expected missing-capability, got ${unknownCapDiag.code}`,
      );
    }

    const bareResolve = createResolver([]);
    const missingShapeCapDiag = await captureAsyncBuildDiagnostic(() =>
      bareResolve(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            shape({ id: "sh1", style: { width: 50, height: 50 } }),
          ),
        ),
      ),
    );
    if (missingShapeCapDiag.code === "missing-capability") {
      expect(missingShapeCapDiag.path).toBe("deck/slide[s1]/shape[sh1]");
      expect(missingShapeCapDiag.capability).toBe("shape");
    } else {
      expect.unreachable(
        `Expected missing-capability, got ${missingShapeCapDiag.code}`,
      );
    }

    // 3. invalid-resource on empty image bytes
    const badImageDiag = await captureAsyncBuildDiagnostic(() =>
      resolve(
        deck({ width: 320, height: 180 }).append(
          slide({ id: "s1" }).append(
            image({
              id: "empty-img",
              src: new Uint8Array(0),
              style: { width: 64, height: 64 },
            }),
          ),
        ),
      ),
    );
    if (badImageDiag.code === "invalid-resource") {
      expect(badImageDiag.path).toBe("deck/slide[s1]/image[empty-img]");
      expect(badImageDiag.resourceKind).toBe("image");
    } else {
      expect.unreachable(`Expected invalid-resource, got ${badImageDiag.code}`);
    }

    // 4. invalid-options on emit and buildFromSource
    const nullOptionsDiag = await captureAsyncBuildDiagnostic(() =>
      emit(sectionedRes, null as never),
    );
    expect(nullOptionsDiag.code).toBe("invalid-options");
    expect(nullOptionsDiag.path).toBe("build");

    const badExportNameDiag = await captureAsyncBuildDiagnostic(() =>
      buildFromSource(new URL(import.meta.url), { exportName: "" }),
    );
    if (badExportNameDiag.code === "invalid-options") {
      expect(badExportNameDiag.path).toBe("build.exportName");
      expect(badExportNameDiag.field).toBe("exportName");
    } else {
      expect.unreachable(
        `Expected invalid-options, got ${badExportNameDiag.code}`,
      );
    }

    // 5. render-failed on expandDocument and appendJSX
    const Boom = (): never => {
      throw new Error("Component exploded");
    };
    const expandFailDiag = await captureAsyncBuildDiagnostic(() =>
      expandDocument(
        <Deck width={320} height={180}>
          <Slide id="s1">
            <Boom />
          </Slide>
        </Deck>,
      ),
    );
    if (expandFailDiag.code === "render-failed") {
      expect(expandFailDiag.path).toBe("deck");
      expect(expandFailDiag.phase).toBe("expand");
      expect(expandFailDiag.message).toContain("Component exploded");
    } else {
      expect.unreachable(`Expected render-failed, got ${expandFailDiag.code}`);
    }

    const targetSlide = slide({ id: "s1" });
    const appendFailDiag = await captureAsyncBuildDiagnostic(() =>
      appendJSX(targetSlide, <Boom />),
    );
    if (appendFailDiag.code === "render-failed") {
      expect(appendFailDiag.path).toBe("fragment");
      expect(appendFailDiag.phase).toBe("append");
      expect(appendFailDiag.message).toContain("Component exploded");
    } else {
      expect.unreachable(`Expected render-failed, got ${appendFailDiag.code}`);
    }
  });
});

it("directs a Row in a grouped Box to its Table", async () => {
  const misplaced = deck().append(
    slide({ id: "row-placement" }).append(
      group().append(
        // @ts-expect-error -- A Row needs a Table as its direct parent.
        box().append(row()),
      ),
    ),
  );
  await expect(resolve(misplaced)).rejects.toMatchObject({
    diagnostics: [
      {
        code: "invalid-structure",
        message: "Row must be a direct child of Table.",
        path: "deck/slide[row-placement]/group[1]/box[1]/row[1]",
      },
    ],
  });
});

it("rejects media in a layout Box under a native group or a motion container", async () => {
  const videoProps = {
    src: { externalUrl: "https://example.com/clip.mp4" },
    style: { width: 40, height: 20 },
  };
  const audioProps = { src: { externalUrl: "https://example.com/clip.mp3" } };
  const docs = [
    deck().append(
      slide({ id: "media-placement" }).append(
        group().append(
          // @ts-expect-error -- A Box containing Video needs a slide.
          box().append(video(videoProps)),
        ),
      ),
    ),
    deck().append(
      slide({ id: "media-placement" }).append(
        group().append(
          // @ts-expect-error -- The inner Box constrains its outer Box to a slide.
          box()
            .append(box().append(audio(audioProps)))
            .append(shape()),
        ),
      ),
    ),
    deck().append(
      slide({ id: "media-placement" }).append(
        group().append(
          step().append(
            // @ts-expect-error -- A Step accepts only canvas objects.
            box().append(video(videoProps)),
          ),
        ),
      ),
    ),
    deck().append(
      slide({ id: "media-placement" }).append(
        group().append(
          motionScope(createMotionScopeHandle()).append(
            // @ts-expect-error -- A MotionScope accepts only canvas objects.
            box().append(audio(audioProps)),
          ),
        ),
      ),
    ),
  ];
  for (const [index, doc] of docs.entries()) {
    await expect(resolve(doc)).rejects.toMatchObject({
      diagnostics: [
        {
          code: "invalid-structure",
          message: expect.stringMatching(
            index % 2 === 0
              ? /Place Video under Slide, either directly or in Box\.$/u
              : /Place Audio under Slide, either directly or in Box\.$/u,
          ),
          path: expect.stringMatching(
            index % 2 === 0 ? /\/video\[1\]$/u : /\/audio\[1\]$/u,
          ),
        },
      ],
    });
  }

  const supported = deck().append(
    slide({ id: "media-placement" }).append(
      box()
        .append(shape({ style: { width: 40, height: 20 } }))
        .append(box().append(video(videoProps), audio(audioProps))),
      group().append(
        box().append(box().append(shape({ style: { width: 40, height: 20 } }))),
      ),
    ),
  );
  await expect(resolve(supported)).resolves.toBeDefined();
});

it("keeps a media Box in its slide host when a custom canvas container is available", async () => {
  const resolvePanel = createResolver([
    ...(await selectCapabilities(["audio", "box", "shape", "video"])),
    {
      declaration: "panel",
      bind(input, context) {
        return boxCapability.bind(input, context);
      },
    },
  ]);
  const panel = () => new CommonContainer("panel", "panel", {});
  const videoProps = {
    src: { externalUrl: "https://example.com/clip.mp4" },
    style: { width: 40, height: 20 },
  };
  const invalid = deck().append(
    slide({ id: "panel" }).append(
      panel().append(
        // @ts-expect-error -- A media Box needs a Slide or another media Box.
        box().append(video(videoProps)),
      ),
    ),
  );
  await expect(resolvePanel(invalid)).rejects.toMatchObject({
    diagnostics: [
      {
        code: "invalid-structure",
        message: expect.stringMatching(
          /Place Video under Slide, either directly or in Box\.$/u,
        ),
        path: "deck/slide[panel]/panel[1]/box[1]/video[1]",
      },
    ],
  });

  const valid = deck().append(
    slide({ id: "panel" }).append(
      panel().append(
        audio({ src: { externalUrl: "https://example.com/clip.mp3" } }),
        box().append(shape({ style: { width: 40, height: 20 } })),
      ),
    ),
  );
  await expect(resolvePanel(valid)).resolves.toBeDefined();
});
