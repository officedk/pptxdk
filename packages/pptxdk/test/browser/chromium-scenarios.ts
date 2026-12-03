import {
  BuildError,
  build,
  codegen,
  emit,
  font,
  importPptx,
  preview,
  resolve,
  type FontProvider,
} from "@officedk/pptxdk";
import {
  createResolver,
  selectCapabilities,
} from "@officedk/pptxdk/capabilities";
import { paint } from "@officedk/pptxdk/preview";
import { deck, image, shape, slide, text } from "@officedk/pptxdk/vanilla";
import { unzipSync } from "fflate";

export type WorkerScenarioName =
  | "variable-font"
  | "bitmaps-svg"
  | "http-font-provider"
  | "missing-font"
  | "import-codegen-web"
  | "abort-signal";

export type WorkerRequest = {
  readonly id: number;
  readonly scenario: WorkerScenarioName;
};

export type WorkerResponse =
  | { readonly id: number; readonly ok: true; readonly result: unknown }
  | { readonly id: number; readonly ok: false; readonly error: string };

export const fontAssetUrls = {
  hebrew: new URL("../assets/fonts/NotoSansHebrew.ttf", import.meta.url).href,
  jost400: new URL("../assets/fonts/Jost-400-Book.ttf", import.meta.url).href,
  jost700: new URL("../assets/fonts/Jost-700-Bold.ttf", import.meta.url).href,
} as const;

const png1x1Base64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

const jpeg1x1Base64 =
  "/9j/4AAQSkZJRgABAQAAAQABAAD/2wCEAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRQBAwQEBQQFCQUFCRQNCw0UFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFP/AABEIAAEAAQMBEQACEQEDEQH/xAGiAAABBQEBAQEBAQAAAAAAAAAAAQIDBAUGBwgJCgsQAAIBAwMCBAMFBQQEAAABfQECAwAEEQUSITFBBhNRYQcicRQygZGhCCNCscEVUtHwJDNicoIJChYXGBkaJSYnKCkqNDU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6g4SFhoeIiYqSk5SVlpeYmZqio6Slpqeoqaqys7S1tre4ubrCw8TFxsfIycrS09TV1tfY2drh4uPk5ebn6Onq8fLz9PX29/j5+gEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoLEQACAQIEBAMEBwUEBAABAncAAQIDEQQFITEGEkFRB2FxEyIygQgUQpGhscEJIzNS8BVictEKFiQ04SXxFxgZGiYnKCkqNTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqCg4SFhoeIiYqSk5SVlpeYmZqio6Slpqeoqaqys7S1tre4ubrCw8TFxsfIycrS09TV1tfY2dri4+Tl5ufo6ery8/T19vf4+fr/2gAMAwEAAhEDEQA/AOMr+qz+cj//2Q==";

function base64ToBytes(encoded: string): Uint8Array {
  const binary = atob(encoded);
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) {
    bytes[index] = binary.charCodeAt(index);
  }
  return bytes;
}

export const samplePngBytes = base64ToBytes(png1x1Base64);
export const sampleJpegBytes = base64ToBytes(jpeg1x1Base64);
export const sampleGifBytes = new Uint8Array([
  0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 1, 0, 1, 0, 0x80, 0, 0, 0xff, 0xff, 0xff,
  0, 0, 0, 0x2c, 0, 0, 0, 0, 1, 0, 1, 0, 0, 2, 2, 0x44, 1, 0, 0x3b,
]);

export function assertCondition(
  condition: unknown,
  message: string,
): asserts condition {
  if (!condition) {
    throw new Error(message);
  }
}

export async function fetchFontBytes(
  url: string,
  signal?: AbortSignal,
): Promise<Uint8Array> {
  const response = await fetch(
    url,
    signal === undefined ? undefined : { signal },
  );
  if (!response.ok) {
    throw new Error(
      `Failed to fetch ${url}: ${String(response.status)} ${response.statusText}`,
    );
  }
  return new Uint8Array(await response.arrayBuffer());
}

export async function runVariableFontScenario(): Promise<{
  readonly widths: readonly [number, number, number];
  readonly svgs: readonly string[];
  readonly zipEntries: readonly string[];
}> {
  const hebrewBytes = await fetchFontBytes(fontAssetUrls.hebrew);
  const hebrewFont = font("Noto Sans Hebrew Thin", [{ data: hebrewBytes }]);
  const weights = [400, 500, 700] as const;
  const doc = deck({ width: 320, height: 120 }).append(
    ...weights.map((weight) =>
      slide({ id: `w${String(weight)}` }).append(
        text("שלום", {
          id: "sample",
          style: {
            fontFamily: hebrewFont,
            fontWeight: weight,
            fontSize: 36,
            width: 300,
            height: "auto",
          },
        }),
      ),
    ),
  );

  const resolved = await resolve(doc);
  const previewed = await preview(doc);

  // OOXML <p:embeddedFont> has 4 slots per family (regular/bold/italic/boldItalic), so build with [400, 700].
  const embedDoc = deck({ width: 320, height: 120 }).append(
    ...[400, 700].map((weight) =>
      slide({ id: `embed-w${String(weight)}` }).append(
        text("שלום", {
          id: "sample",
          style: {
            fontFamily: hebrewFont,
            fontWeight: weight,
            fontSize: 36,
            width: 300,
            height: "auto",
          },
        }),
      ),
    ),
  );
  const built = await build(embedDoc, { embedFonts: "subset" });

  const widthValues: number[] = [];
  const svgs: string[] = [];
  for (const [index, weight] of weights.entries()) {
    const metrics = resolved
      .slide(`w${String(weight)}`)
      .get("sample").textMetrics;
    assertCondition(
      metrics?.status === "measured",
      `Expected weight ${String(weight)} to measure`,
    );
    widthValues.push(metrics.content.width);

    const page = previewed.pages[index];
    assertCondition(
      page !== undefined,
      `Missing preview page ${String(index)}`,
    );
    assertCondition(
      page.errors.length === 0,
      `Unexpected preview errors: ${JSON.stringify(page.errors)}`,
    );
    assertCondition(
      !("png" in page),
      "Cross-platform preview must not emit png",
    );
    assertCondition(
      typeof page.svg === "string" &&
        page.svg.includes("<svg") &&
        page.svg.includes("<path"),
      `Expected SVG with vector glyph paths on page ${String(index)}`,
    );
    svgs.push(page.svg);
  }

  const [w400 = 0, w500 = 0, w700 = 0] = widthValues;
  assertCondition(
    w400 > 0 && w500 > w400 && w700 > w500,
    `Expected strictly increasing variable weights (${String(w400)}, ${String(w500)}, ${String(w700)})`,
  );

  const zipEntries = Object.keys(unzipSync(built.pptx)).toSorted();
  assertCondition(
    zipEntries.some((entry) => entry.endsWith(".fntdata")),
    "Expected subset variable font .fntdata entry in PPTX archive",
  );

  return {
    widths: [w400, w500, w700],
    svgs,
    zipEntries,
  };
}

export async function runBitmapsSvgPreviewScenario(): Promise<{
  readonly svg: string;
  readonly mediaEntries: readonly string[];
}> {
  const doc = deck({ width: 640, height: 360 }).append(
    slide({ id: "bitmaps", background: "#F8FAFC" }).append(
      shape({
        id: "backdrop",
        style: {
          position: "absolute",
          left: 20,
          top: 20,
          width: 600,
          height: 320,
          background: "#FFFFFF",
        },
      }),
      image({
        id: "img-png",
        src: samplePngBytes,
        style: {
          position: "absolute",
          left: 40,
          top: 60,
          width: 120,
          height: 120,
        },
      }),
      image({
        id: "img-jpeg",
        src: sampleJpegBytes,
        style: {
          position: "absolute",
          left: 240,
          top: 60,
          width: 120,
          height: 120,
        },
      }),
      image({
        id: "img-gif",
        src: sampleGifBytes,
        style: {
          position: "absolute",
          left: 440,
          top: 60,
          width: 120,
          height: 120,
        },
      }),
    ),
  );

  const previewed = await preview(doc);
  const painted = await paint(await resolve(doc));
  const page = previewed.pages[0];
  const paintedPage = painted.pages[0];
  assertCondition(
    page !== undefined && paintedPage !== undefined,
    "Missing page",
  );
  assertCondition(
    page.errors.length === 0,
    `Unexpected bitmap preview errors: ${JSON.stringify(page.errors)}`,
  );
  assertCondition(!("png" in page), "Cross-platform preview must omit png");
  assertCondition(
    typeof page.svg === "string" && page.svg === paintedPage.svg,
    "preview() and paint() must emit identical self-contained SVG",
  );
  const matches = page.svg.match(/data:image\/png;base64,/gu) ?? [];
  assertCondition(
    matches.length === 3,
    `Expected 3 inlined PNG data URIs in SVG, saw ${String(matches.length)}`,
  );

  const built = await build(doc);
  const mediaEntries = Object.keys(unzipSync(built.pptx))
    .filter((entry) => entry.startsWith("ppt/media/"))
    .toSorted();
  assertCondition(
    mediaEntries.some((entry) => entry.endsWith(".png")) &&
      mediaEntries.some((entry) => entry.endsWith(".jpeg")) &&
      mediaEntries.some((entry) => entry.endsWith(".gif")),
    `Expected png/jpeg/gif media parts, saw ${mediaEntries.join(", ")}`,
  );

  return { svg: page.svg, mediaEntries };
}

export async function runHttpFontProviderScenario(): Promise<{
  readonly requested: readonly string[];
  readonly svg: string;
}> {
  const requested: string[] = [];
  const unusedCalls: string[] = [];
  const httpProvider: FontProvider = async (descriptor, signal) => {
    requested.push(
      `${descriptor.family}:${String(descriptor.weight)}:${descriptor.style}`,
    );
    if (descriptor.family !== "Jost*" || descriptor.style !== "normal") {
      return undefined;
    }
    if (descriptor.weight === 400) {
      return fetchFontBytes(fontAssetUrls.jost400, signal);
    }
    if (descriptor.weight === 700) {
      return fetchFontBytes(fontAssetUrls.jost700, signal);
    }
    return undefined;
  };
  const trailingProvider: FontProvider = (descriptor) => {
    unusedCalls.push(`${descriptor.family}:${String(descriptor.weight)}`);
    return undefined;
  };

  const doc = deck({ width: 480, height: 240 }).append(
    slide({ id: "http-fonts" }).append(
      text("Regular HTTP font", {
        id: "t-regular",
        style: {
          position: "absolute",
          left: 24,
          top: 24,
          width: 320,
          fontFamily: "Jost*",
          fontWeight: 400,
          fontSize: 24,
        },
      }),
    ),
  );

  const options = { fonts: [httpProvider, trailingProvider] } as const;
  const resolved = await resolve(doc, options);
  assertCondition(
    resolved.slide("http-fonts").get("t-regular").textMetrics?.status ===
      "measured",
    "Expected HTTP FontProvider text to measure",
  );
  assertCondition(
    requested.length === 1 && requested[0] === "Jost*:400:normal",
    `Expected on-demand fetch only for Jost*:400:normal on resolve, saw ${requested.join(", ")}`,
  );
  assertCondition(
    unusedCalls.length === 0,
    `Expected trailing FontProvider not to be queried after match, saw ${unusedCalls.join(", ")}`,
  );

  const painted = await paint(resolved);
  const emitted = await emit(resolved, { embedFonts: "subset" });
  assertCondition(
    emitted.pptx.byteLength > 0,
    "Expected non-empty PPTX bytes from emit",
  );
  assertCondition(
    requested.length === 1,
    `Expected paint/emit on existing resolution not to re-fetch fonts, saw ${requested.join(", ")}`,
  );

  const page = painted.pages[0];
  assertCondition(
    page !== undefined &&
      page.errors.length === 0 &&
      typeof page.svg === "string" &&
      page.svg.includes("<path"),
    "Expected clean SVG glyph path output from HTTP FontProvider",
  );
  return { requested, svg: page.svg };
}

export async function runMissingFontDiagnosticScenario(): Promise<{
  readonly diagnostics: readonly string[];
}> {
  const doc = deck({ width: 480, height: 240 }).append(
    slide({ id: "missing" }).append(
      text("Missing font metrics", {
        id: "t-missing",
        style: { width: 200 },
      }),
    ),
  );
  const customResolve = createResolver(await selectCapabilities(["text"]));
  const messages: string[] = [];

  for (const run of [
    () => resolve(doc),
    () => build(doc),
    () => preview(doc),
    () => customResolve(doc),
  ]) {
    let caught: unknown;
    try {
      await run();
    } catch (error) {
      caught = error;
    }
    assertCondition(
      caught instanceof BuildError,
      `Expected BuildError, got ${String(caught)}`,
    );
    const match = caught.diagnostics.find(
      (diagnostic) =>
        diagnostic.code === "font-unavailable" &&
        diagnostic.reason === "missing-resource" &&
        diagnostic.message.includes("options.fonts") &&
        diagnostic.message.includes("@officedk/pptxdk/node"),
    );
    assertCondition(
      match !== undefined,
      `Missing actionable font-unavailable diagnostic: ${JSON.stringify(caught.diagnostics)}`,
    );
    messages.push(match.message);
  }

  return { diagnostics: messages };
}

export async function runImportCodegenWebScenario(): Promise<{
  readonly vanillaFiles: readonly string[];
  readonly reactFiles: readonly string[];
  readonly roundtripSvg: string;
}> {
  const jostBytes = await fetchFontBytes(fontAssetUrls.jost400);
  const jostFont = font("Jost*", [{ data: jostBytes }]);
  const sourceDoc = deck({
    width: 640,
    height: 360,
    theme: { fonts: { major: jostFont, minor: jostFont } },
  }).append(
    slide({ id: "roundtrip" }).append(
      text("Roundtrip web", {
        id: "title",
        style: {
          position: "absolute",
          left: 32,
          top: 32,
          width: 300,
          height: 48,
          fontFamily: jostFont,
          fontSize: 24,
        },
      }),
      image({
        id: "badge",
        src: samplePngBytes,
        style: {
          position: "absolute",
          left: 32,
          top: 100,
          width: 80,
          height: 80,
        },
      }),
    ),
  );

  const built = await build(sourceDoc, { embedFonts: "subset" });
  const imported = await importPptx(built.pptx);
  assertCondition(
    imported.report.diagnostics.length === 0,
    `Unexpected import diagnostics: ${JSON.stringify(imported.report.diagnostics)}`,
  );

  const vanillaGen = codegen(imported.document, {
    target: "vanilla",
    runtime: "web",
  });
  const reactGen = codegen(imported.document, {
    target: "react",
    runtime: "web",
  });

  for (const [label, gen, expectedEntry] of [
    ["vanilla", vanillaGen, "deck.ts"],
    ["react", reactGen, "deck.tsx"],
  ] as const) {
    assertCondition(
      gen.entry === expectedEntry,
      `Expected ${label} entry ${expectedEntry}, got ${gen.entry}`,
    );
    const entrySource = gen.files[gen.entry];
    const assetsSource = gen.files["assets.ts"];
    assertCondition(
      typeof entrySource === "string" && entrySource.includes("./assets.ts"),
      `Expected ${label} entry to import ./assets.ts`,
    );
    assertCondition(
      typeof assetsSource === "string" &&
        !assetsSource.includes("node:fs") &&
        assetsSource.includes("await (await fetch(new URL("),
      `Expected ${label} assets.ts to use standard fetch(new URL(..., import.meta.url))`,
    );
    const assetKeys = Object.keys(gen.files).filter((key) =>
      key.startsWith("assets/"),
    );
    assertCondition(
      assetKeys.some((key) => key.includes("image-")) &&
        assetKeys.some((key) => key.includes("font-")),
      `Expected embedded image and font assets for ${label}, saw ${assetKeys.join(", ")}`,
    );
    for (const key of assetKeys) {
      assertCondition(
        gen.files[key] instanceof Uint8Array,
        `Expected ${key} to be Uint8Array`,
      );
    }
  }

  const rebuilt = await build(imported.document, { embedFonts: "subset" });
  assertCondition(rebuilt.pptx.byteLength > 0, "Expected rebuilt PPTX bytes");
  const roundtripPreview = await preview(imported.document);
  const page = roundtripPreview.pages[0];
  assertCondition(
    page !== undefined &&
      page.errors.length === 0 &&
      typeof page.svg === "string" &&
      page.svg.includes("<path") &&
      page.svg.includes("data:image/png;base64,"),
    "Expected clean roundtrip SVG with vector glyphs and inlined bitmap",
  );

  return {
    vanillaFiles: Object.keys(vanillaGen.files).toSorted(),
    reactFiles: Object.keys(reactGen.files).toSorted(),
    roundtripSvg: page.svg,
  };
}

export async function runAbortSignalScenario(): Promise<void> {
  const simpleDoc = deck({ width: 320, height: 180 }).append(
    slide({ id: "s1" }).append(
      shape("Cancel", {
        id: "sh1",
        style: {
          position: "absolute",
          left: 10,
          top: 10,
          width: 80,
          height: 40,
        },
      }),
    ),
  );
  const preAborted = new AbortController();
  const preReason = new Error("pre-aborted browser operation");
  preAborted.abort(preReason);

  for (const run of [
    () => resolve(simpleDoc, { signal: preAborted.signal }),
    () => build(simpleDoc, { signal: preAborted.signal }),
    () => preview(simpleDoc, { signal: preAborted.signal }),
    () =>
      importPptx(new Uint8Array([0x50, 0x4b, 0x03, 0x04]), {
        signal: preAborted.signal,
      }),
  ]) {
    let caught: unknown;
    try {
      await run();
    } catch (error) {
      caught = error;
    }
    assertCondition(
      caught === preReason,
      `Expected pre-aborted rejection with exact reason, got ${String(caught)}`,
    );
  }

  // In-flight abort triggered inside an async HTTP FontProvider fetch.
  const inflightController = new AbortController();
  const inflightReason = new Error("inflight browser font fetch aborted");
  const abortingProvider: FontProvider = async (_descriptor, signal) => {
    inflightController.abort(inflightReason);
    return fetchFontBytes(fontAssetUrls.jost400, signal);
  };
  const fontDoc = deck({ width: 320, height: 180 }).append(
    slide({ id: "s1" }).append(
      text("Aborted font", {
        id: "t1",
        style: { fontFamily: "Jost*", width: 200 },
      }),
    ),
  );
  let inflightCaught: unknown;
  try {
    await resolve(fontDoc, {
      fonts: [abortingProvider],
      signal: inflightController.signal,
    });
  } catch (error) {
    inflightCaught = error;
  }
  assertCondition(
    inflightCaught === inflightReason,
    `Expected in-flight abort reason, got ${String(inflightCaught)}`,
  );
}
