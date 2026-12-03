import {
  build,
  codegen,
  importPptx,
  preview,
  type FontProvider,
} from "@officedk/pptxdk";
import { Box, Deck, Image, Slide, Text } from "@officedk/pptxdk/react";
import { afterAll, describe, expect, it } from "vitest";

import {
  fetchFontBytes,
  fontAssetUrls,
  runAbortSignalScenario,
  runBitmapsSvgPreviewScenario,
  runHttpFontProviderScenario,
  runImportCodegenWebScenario,
  runMissingFontDiagnosticScenario,
  runVariableFontScenario,
  samplePngBytes,
  type WorkerResponse,
  type WorkerScenarioName,
} from "./chromium-scenarios.ts";

let activeWorker:
  | {
      readonly worker: Worker;
      readonly ready: Promise<void>;
    }
  | undefined;
let nextRequestId = 1;

function getWorker(): {
  readonly worker: Worker;
  readonly ready: Promise<void>;
} {
  if (activeWorker !== undefined) {
    return activeWorker;
  }
  const worker = new Worker(
    new URL("./chromium-host.worker.ts", import.meta.url),
    { type: "module" },
  );
  const ready = new Promise<void>((resolveReady, rejectReady) => {
    const onReady = (event: MessageEvent<WorkerResponse>) => {
      if (event.data.id !== 0) return;
      worker.removeEventListener("message", onReady);
      worker.removeEventListener("error", onInitError);
      resolveReady();
    };
    const onInitError = (event: ErrorEvent) => {
      worker.removeEventListener("message", onReady);
      worker.removeEventListener("error", onInitError);
      rejectReady(new Error(event.message || "Worker initialization failed"));
    };
    worker.addEventListener("message", onReady);
    worker.addEventListener("error", onInitError);
  });
  activeWorker = { worker, ready };
  return activeWorker;
}

async function callWorker(scenario: WorkerScenarioName): Promise<unknown> {
  const { worker, ready } = getWorker();
  await ready;
  const id = nextRequestId;
  nextRequestId += 1;

  return new Promise((resolvePromise, rejectPromise) => {
    const onMessage = (event: MessageEvent<WorkerResponse>) => {
      if (event.data.id !== id) return;
      cleanup();
      if (event.data.ok) {
        resolvePromise(event.data.result);
      } else {
        rejectPromise(new Error(event.data.error));
      }
    };
    const onError = (event: ErrorEvent) => {
      cleanup();
      rejectPromise(new Error(event.message || "Web Worker execution failed"));
    };
    const onMessageError = () => {
      cleanup();
      rejectPromise(new Error("Web Worker message deserialization failed"));
    };
    const cleanup = () => {
      worker.removeEventListener("message", onMessage);
      worker.removeEventListener("error", onError);
      worker.removeEventListener("messageerror", onMessageError);
    };
    worker.addEventListener("message", onMessage);
    worker.addEventListener("error", onError);
    worker.addEventListener("messageerror", onMessageError);
    worker.postMessage({ id, scenario });
  });
}

async function renderSvgInImageElement(svg: string): Promise<{
  readonly width: number;
  readonly height: number;
}> {
  const blob = new Blob([svg], { type: "image/svg+xml" });
  const objectUrl = URL.createObjectURL(blob);
  try {
    return await new Promise((resolveDimensions, rejectDimensions) => {
      const element = new globalThis.Image();
      element.addEventListener("load", () => {
        resolveDimensions({
          width: element.naturalWidth,
          height: element.naturalHeight,
        });
      });
      element.addEventListener("error", () => {
        rejectDimensions(
          new Error("Browser failed to decode self-contained SVG"),
        );
      });
      element.src = objectUrl;
    });
  } finally {
    URL.revokeObjectURL(objectUrl);
  }
}

afterAll(() => {
  activeWorker?.worker.terminate();
  activeWorker = undefined;
});

describe("Chromium main thread host contracts", () => {
  it("forbids large synchronous WebAssembly compilation natively and avoids sync WebAssembly.Module during variable font async prewarm", async () => {
    expect(typeof window).toBe("object");
    expect(typeof document).toBe("object");
    const overLimitWasm = new Uint8Array(9 * 1024 * 1024);
    overLimitWasm.set([0x00, 0x61, 0x73, 0x6d, 0x01, 0x00, 0x00, 0x00], 0);
    expect(() => new WebAssembly.Module(overLimitWasm)).toThrow(RangeError);

    const OriginalModule = WebAssembly.Module;
    let largeSyncCompiles = 0;
    WebAssembly.Module = function GuardedSyncWasmModule(bytes: BufferSource) {
      const byteLength = bytes.byteLength;
      if (byteLength > 4096) {
        largeSyncCompiles += 1;
        throw new RangeError(
          `WebAssembly.Module() synchronous compilation of ${String(byteLength)} bytes exceeds 4 KB main-thread limit`,
        );
      }
      return new OriginalModule(bytes);
    } as unknown as typeof WebAssembly.Module;
    try {
      const outcome = await runVariableFontScenario();
      expect(largeSyncCompiles).toBe(0);
      expect(outcome.widths[1]).toBeGreaterThan(outcome.widths[0]);
      expect(outcome.widths[2]).toBeGreaterThan(outcome.widths[1]);
      expect(outcome.svgs).toHaveLength(3);
      expect(
        outcome.zipEntries.some((entry) => entry.endsWith(".fntdata")),
      ).toBe(true);
    } finally {
      WebAssembly.Module = OriginalModule;
    }
  });

  it("produces self-contained SVG previews with inlined PNG, JPEG, and GIF bitmaps renderable by Chromium", async () => {
    const outcome = await runBitmapsSvgPreviewScenario();
    const dimensions = await renderSvgInImageElement(outcome.svg);
    expect(dimensions).toEqual({ width: 640, height: 360 });
  });

  it("loads fonts on demand over HTTP fetch via FontProvider and authors React + preview decks", async () => {
    const outcome = await runHttpFontProviderScenario();
    expect(outcome.requested).toEqual(["Jost*:400:normal"]);

    const reactProvider: FontProvider = async (descriptor, signal) => {
      if (descriptor.family === "Jost*" && descriptor.weight === 400) {
        return fetchFontBytes(fontAssetUrls.jost400, signal);
      }
      return undefined;
    };
    const reactTree = (
      <Deck width={480} height={240}>
        <Slide id="react-browser">
          <Box
            style={{
              position: "absolute",
              left: 24,
              top: 24,
              display: "flex",
              flexDirection: "column",
              gap: 12,
            }}
          >
            <Text style={{ fontFamily: "Jost*", fontSize: 24, width: 280 }}>
              React in Chromium
            </Text>
            <Image src={samplePngBytes} style={{ width: 64, height: 64 }} />
          </Box>
        </Slide>
      </Deck>
    );

    const built = await build(reactTree, {
      fonts: [reactProvider],
      embedFonts: "subset",
    });
    const previewed = await preview(reactTree, { fonts: [reactProvider] });
    const page = previewed.pages[0];
    expect(page?.errors).toEqual([]);
    expect(page?.svg).toContain("<path");
    expect(page?.svg).toContain("data:image/png;base64,");
    const imported = await importPptx(built.pptx);
    const webReactCode = codegen(imported.document, {
      target: "react",
      runtime: "web",
    });
    expect(webReactCode.entry).toBe("deck.tsx");
    expect(typeof webReactCode.files["assets.ts"]).toBe("string");
  });

  it("surfaces actionable font-unavailable diagnostics when no fonts are provided", async () => {
    const outcome = await runMissingFontDiagnosticScenario();
    expect(outcome.diagnostics).toHaveLength(4);
  });

  it("completes importPptx -> codegen({ runtime: 'web' }) round-trip with embedded assets", async () => {
    const outcome = await runImportCodegenWebScenario();
    expect(outcome.vanillaFiles).toContain("deck.ts");
    expect(outcome.vanillaFiles).toContain("assets.ts");
    expect(outcome.reactFiles).toContain("deck.tsx");
    expect(outcome.reactFiles).toContain("assets.ts");
    const dimensions = await renderSvgInImageElement(outcome.roundtripSvg);
    expect(dimensions).toEqual({ width: 640, height: 360 });
  });

  it("honors pre-aborted and in-flight AbortSignal cancellation", async () => {
    await runAbortSignalScenario();
  });
});

describe("Chromium Web Worker host contracts", () => {
  it("runs variable font resolve, build, and preview inside a Web Worker", async () => {
    const outcome = (await callWorker("variable-font")) as {
      readonly widths: readonly [number, number, number];
      readonly svgs: readonly string[];
    };
    expect(outcome.widths[1]).toBeGreaterThan(outcome.widths[0]);
    expect(outcome.widths[2]).toBeGreaterThan(outcome.widths[1]);
    expect(outcome.svgs).toHaveLength(3);
  });

  it("runs PNG, JPEG, and GIF SVG preview inside a Web Worker", async () => {
    const outcome = (await callWorker("bitmaps-svg")) as {
      readonly svg: string;
      readonly mediaEntries: readonly string[];
    };
    expect(outcome.svg).toContain("data:image/png;base64,");
    expect(outcome.mediaEntries.length).toBeGreaterThanOrEqual(3);
  });

  it("loads FontProvider over HTTP fetch inside a Web Worker", async () => {
    const outcome = (await callWorker("http-font-provider")) as {
      readonly requested: readonly string[];
      readonly svg: string;
    };
    expect(outcome.requested).toEqual(["Jost*:400:normal"]);
    expect(outcome.svg).toContain("<path");
  });

  it("surfaces font-unavailable guidance diagnostics inside a Web Worker", async () => {
    const outcome = (await callWorker("missing-font")) as {
      readonly diagnostics: readonly string[];
    };
    expect(outcome.diagnostics).toHaveLength(4);
  });

  it("completes importPptx -> codegen({ runtime: 'web' }) round-trip inside a Web Worker", async () => {
    const outcome = (await callWorker("import-codegen-web")) as {
      readonly vanillaFiles: readonly string[];
      readonly reactFiles: readonly string[];
    };
    expect(outcome.vanillaFiles).toContain("assets.ts");
    expect(outcome.reactFiles).toContain("assets.ts");
  });

  it("honors AbortSignal cancellation inside a Web Worker", async () => {
    await expect(callWorker("abort-signal")).resolves.toEqual({
      aborted: true,
    });
  });
});
