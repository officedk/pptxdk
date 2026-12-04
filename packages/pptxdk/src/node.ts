import { readFileSync, statSync } from "node:fs";
import { readFile } from "node:fs/promises";
import { registerHooks } from "node:module";
import { extname, sep } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

import {
  CommonNode,
  invalidPaintOptionsError,
  invalidResolveOptionsError,
  previewPagesSchema,
  toBuildDiagnostic,
  type DeclarationContainer,
  type Font,
  type FontProvider,
  type FontProviderResult,
  type ResolutionReport,
  type ResolvedLayout,
  type SlideLocator,
} from "@pptxdk/core/kernel";
import { transformSync, type Loader } from "esbuild";
import type { ComponentType, ReactNode } from "react";
import { z } from "zod";

import { bundledFonts } from "./bundled-fonts.ts";
import {
  build as baseBuild,
  prepareDocumentInput,
  resolve as baseResolve,
  resolveDocumentInput,
} from "./compose.ts";
import {
  BuildError,
  ImportError,
  buildDiagnosticSchema,
  importPptx,
  previewErrorSchema,
  previewPlaceholderSchema,
  resolveOptionsSchema,
  type BuildDiagnostic,
  type BuildOptions,
  type BuildResult,
  type FatalImportIssue,
  type ImportDiagnostic,
  type ImportOptions,
  type ImportReport,
  type ImportResult,
  type PreviewError,
  type PreviewPlaceholder,
  type Resolution,
  type ResolveOptions,
} from "./index.ts";
import {
  buildOptionsShape,
  isOptionRecord,
  parseCoreBuildOptions,
  previewDpiSchema,
  resolveOptionsShape,
  throwBuildOptionsError,
} from "./options.ts";
import type {
  PaintOptions,
  PreviewNode,
  PreviewOptions,
  PreviewPageResult,
  PreviewResult,
} from "./preview.ts";
import { validateCapabilityNames } from "./select-capabilities.ts";
import {
  SourcePlacementError,
  validateSourcePlacement,
} from "./source-placement.ts";
import { systemFonts } from "./system-fonts.ts";

type AssertExact<A, B> =
  (<T>() => T extends A ? 1 : 2) extends <T>() => T extends B ? 1 : 2
    ? true
    : never;

const sourceLoaders: Readonly<Record<string, Loader>> = {
  ".ts": "ts",
  ".tsx": "tsx",
  ".mts": "ts",
  ".jsx": "jsx",
};

const relativeSourceFallbacks: Readonly<Record<string, readonly string[]>> = {
  ".js": [".ts", ".tsx"],
  ".jsx": [".tsx"],
  ".mjs": [".mts"],
};

const rawExportNameSchema = z.string().min(1);
export const exportNameSchema: z.ZodType<string> = rawExportNameSchema;

const nodeUseSystemFontsSchema = z.boolean().optional();

const nodeFontOptionsShape = {
  useSystemFonts: nodeUseSystemFontsSchema,
};

export type NodeResolveOptions = ResolveOptions & {
  /** Allow host font queries for exact installed font faces (Linux Fontconfig, Windows DirectWrite, macOS Core Text) without substituting missing families or glyphs. Defaults to false. */
  readonly useSystemFonts?: boolean | undefined;
};

const rawNodeResolveOptionsSchema = z
  .strictObject({
    ...resolveOptionsShape,
    ...nodeFontOptionsShape,
  })
  .readonly();
export const nodeResolveOptionsSchema: z.ZodType<NodeResolveOptions> =
  rawNodeResolveOptionsSchema satisfies z.ZodType<
    AssertExact<
      NodeResolveOptions,
      z.infer<typeof rawNodeResolveOptionsSchema>
    > extends true
      ? NodeResolveOptions
      : never
  >;

export type NodeBuildOptions = BuildOptions & {
  /** Allow host font queries for exact installed font faces (Linux Fontconfig, Windows DirectWrite, macOS Core Text) without substituting missing families or glyphs. Defaults to false. */
  readonly useSystemFonts?: boolean | undefined;
};

const rawNodeBuildOptionsSchema = z
  .strictObject({
    ...buildOptionsShape,
    ...nodeFontOptionsShape,
  })
  .readonly();
export const nodeBuildOptionsSchema: z.ZodType<NodeBuildOptions> =
  rawNodeBuildOptionsSchema satisfies z.ZodType<
    AssertExact<
      NodeBuildOptions,
      z.infer<typeof rawNodeBuildOptionsSchema>
    > extends true
      ? NodeBuildOptions
      : never
  >;

export type BuildFromSourceOptions = BuildOptions & {
  /** Allow host font queries for exact installed font faces (Linux Fontconfig, Windows DirectWrite, macOS Core Text) without substituting missing families or glyphs. Defaults to false. */
  readonly useSystemFonts?: boolean | undefined;
  /** Use the named export of the entry module as the deck; defaults to "default". */
  readonly exportName?: string | undefined;
};

const rawBuildFromSourceOptionsSchema = z
  .strictObject({
    ...buildOptionsShape,
    ...nodeFontOptionsShape,
    exportName: rawExportNameSchema.optional(),
  })
  .readonly();
export const buildFromSourceOptionsSchema: z.ZodType<BuildFromSourceOptions> =
  rawBuildFromSourceOptionsSchema satisfies z.ZodType<
    AssertExact<
      BuildFromSourceOptions,
      z.infer<typeof rawBuildFromSourceOptionsSchema>
    > extends true
      ? BuildFromSourceOptions
      : never
  >;

type PngRasterOptions = {
  /** Positive, finite PNG raster DPI. Defaults to 96, the density of slide layout pixels. */
  readonly dpi?: number | undefined;
};

export type PngPaintOptions = PaintOptions & PngRasterOptions;

const pngPaintOptionsShape = {
  pages: previewPagesSchema.optional(),
  signal: resolveOptionsShape.signal,
  dpi: previewDpiSchema.optional(),
};
const pngPaintOptionsSchema = z.strictObject(pngPaintOptionsShape).readonly();

export type NodePreviewOptions = PreviewOptions &
  PngRasterOptions & {
    /** Allow host font queries for exact installed font faces (Linux Fontconfig, Windows DirectWrite, macOS Core Text) without substituting missing families or glyphs. Defaults to false. */
    readonly useSystemFonts?: boolean | undefined;
  };

const nodePreviewOptionsShape = {
  ...resolveOptionsShape,
  ...pngPaintOptionsShape,
  ...nodeFontOptionsShape,
};
const rawNodePreviewOptionsSchema = z
  .strictObject(nodePreviewOptionsShape)
  .readonly();
export const nodePreviewOptionsSchema: z.ZodType<NodePreviewOptions> =
  rawNodePreviewOptionsSchema satisfies z.ZodType<
    AssertExact<
      NodePreviewOptions,
      z.infer<typeof rawNodePreviewOptionsSchema>
    > extends true
      ? NodePreviewOptions
      : never
  >;

export type PreviewFromSourceOptions = NodePreviewOptions & {
  /** Use the named export of the entry module as the deck; defaults to "default". */
  readonly exportName?: string | undefined;
};

const rawPreviewFromSourceOptionsSchema = z
  .strictObject({
    ...nodePreviewOptionsShape,
    exportName: rawExportNameSchema.optional(),
  })
  .readonly();
export const previewFromSourceOptionsSchema: z.ZodType<PreviewFromSourceOptions> =
  rawPreviewFromSourceOptionsSchema satisfies z.ZodType<
    AssertExact<
      PreviewFromSourceOptions,
      z.infer<typeof rawPreviewFromSourceOptionsSchema>
    > extends true
      ? PreviewFromSourceOptions
      : never
  >;

export type ResolveFromSourceOptions = ResolveOptions & {
  /** Allow host font queries for exact installed font faces (Linux Fontconfig, Windows DirectWrite, macOS Core Text) without substituting missing families or glyphs. Defaults to false. */
  readonly useSystemFonts?: boolean | undefined;
  /** Use the named export of the entry module as the deck; defaults to "default". */
  readonly exportName?: string | undefined;
};

const rawResolveFromSourceOptionsSchema = z
  .strictObject({
    ...resolveOptionsShape,
    ...nodeFontOptionsShape,
    exportName: rawExportNameSchema.optional(),
  })
  .readonly();
export const resolveFromSourceOptionsSchema: z.ZodType<ResolveFromSourceOptions> =
  rawResolveFromSourceOptionsSchema satisfies z.ZodType<
    AssertExact<
      ResolveFromSourceOptions,
      z.infer<typeof rawResolveFromSourceOptionsSchema>
    > extends true
      ? ResolveFromSourceOptions
      : never
  >;

export type PngPreviewPageResult = {
  readonly id: string;
  readonly page: number;
  readonly svg?: string;
  readonly png?: Uint8Array;
  readonly nodes: readonly PreviewNode[];
  readonly layouts: readonly ResolvedLayout[];
  readonly errors: readonly PreviewError[];
  readonly placeholders: readonly PreviewPlaceholder[];
};

export type PngPaintResult = {
  readonly pages: readonly PngPreviewPageResult[];
};

export type PngPreviewResult = {
  readonly report: ResolutionReport;
  readonly pages: readonly PngPreviewPageResult[];
  readonly slides: readonly SlideLocator[];
  slide(id: string): SlideLocator;
};

export type {
  BuildDiagnostic,
  BuildOptions,
  BuildResult,
  FatalImportIssue,
  FontProvider,
  FontProviderResult,
  ImportDiagnostic,
  ImportOptions,
  ImportReport,
  ImportResult,
  PaintOptions,
  PreviewError,
  PreviewNode,
  PreviewOptions,
  PreviewPageResult,
  PreviewPlaceholder,
  PreviewResult,
  Resolution,
  ResolutionReport,
  ResolvedLayout,
  ResolveOptions,
  SlideLocator,
};
export {
  ImportError,
  buildDiagnosticSchema,
  bundledFonts,
  previewErrorSchema,
  previewPlaceholderSchema,
  resolveOptionsSchema,
  systemFonts,
};

/**
 * Reads a Transitional PPTX file from disk and imports it into an editable CommonNode document
 * and structured `ImportReport`, detaching completely from the file buffer after import.
 */
export async function importPptxFile(
  entry: string | URL,
  options: ImportOptions = {},
): Promise<ImportResult> {
  if (options.signal?.aborted) {
    throw options.signal.reason;
  }
  let bytes: Uint8Array;
  try {
    bytes = await readFile(
      entry,
      options.signal === undefined ? undefined : { signal: options.signal },
    );
  } catch (error) {
    if (options.signal?.aborted) throw options.signal.reason;
    throw error;
  }
  return importPptx(bytes, options);
}

/** Error thrown when loading author deck source fails. */
export class SourceLoadError extends Error {
  constructor(message: string, options?: ErrorOptions) {
    super(message, options);
    this.name = "SourceLoadError";
  }
}

function findRelativeSourceFallbackUrl(
  specifier: string,
  parentURL: string,
): string | undefined {
  const targetUrl = new URL(specifier, parentURL);
  if (targetUrl.protocol !== "file:") return undefined;

  const currentExt = extname(targetUrl.pathname);
  const fallbackExts = relativeSourceFallbacks[currentExt];
  if (fallbackExts === undefined) return undefined;

  const stem = targetUrl.pathname.slice(0, -currentExt.length);
  for (const fallbackExt of fallbackExts) {
    const candidateUrl = new URL(targetUrl.href);
    candidateUrl.pathname = `${stem}${fallbackExt}`;
    if (
      statSync(fileURLToPath(candidateUrl), {
        throwIfNoEntry: false,
      })?.isFile() === true
    ) {
      return candidateUrl.href;
    }
  }
  return undefined;
}

function registerSourceLoader() {
  // Deferred imports also require source transformation, so hold the loader hook throughout the source operation.
  return registerHooks({
    resolve(specifier, context, nextResolve) {
      if (
        typeof context.parentURL !== "string" ||
        !context.parentURL.startsWith("file:") ||
        (!specifier.startsWith("./") && !specifier.startsWith("../")) ||
        fileURLToPath(context.parentURL).split(sep).includes("node_modules")
      ) {
        return nextResolve(specifier, context);
      }

      // Let native resolution win when a real .js/.jsx/.mjs file exists; only fall back to TS/TSX/MTS on missing modules.
      try {
        return nextResolve(specifier, context);
      } catch (error) {
        if (
          (error as { readonly code?: unknown })?.code !==
          "ERR_MODULE_NOT_FOUND"
        ) {
          throw error;
        }
        const fallbackUrl = findRelativeSourceFallbackUrl(
          specifier,
          context.parentURL,
        );
        if (fallbackUrl === undefined) throw error;
        return nextResolve(fallbackUrl, context);
      }
    },
    load(url, context, nextLoad) {
      if (!url.startsWith("file:")) return nextLoad(url, context);

      const file = fileURLToPath(url);
      if (file.split(sep).includes("node_modules")) {
        return nextLoad(url, context);
      }

      const loader = sourceLoaders[extname(file)];
      if (loader === undefined) return nextLoad(url, context);

      const source = readFileSync(file, "utf8");
      const result = transformSync(source, {
        loader,
        format: "esm",
        jsx: "automatic",
        jsxImportSource: "react",
        sourcemap: "inline",
        sourcefile: file,
        target: "node24",
      });
      if (loader === "tsx" || loader === "jsx")
        validateSourcePlacement(source, file);
      return { format: "module", source: result.code, shortCircuit: true };
    },
  });
}

function sourceUrl(entry: string | URL): URL {
  if (entry instanceof URL) {
    if (entry.protocol !== "file:") {
      throw new SourceLoadError(
        "Deck entry must be a local file path or file URL",
      );
    }
    return entry;
  }
  return pathToFileURL(entry);
}

type SettledPromise<T> =
  | { readonly kind: "resolved"; readonly value: T }
  | { readonly kind: "cancelled" }
  | { readonly kind: "rejected"; readonly cause: unknown };

function settleWithSignal<T>(
  promise: PromiseLike<T>,
  signal?: AbortSignal,
): Promise<SettledPromise<T>> {
  return new Promise((resolve) => {
    let settled = false;
    const settle = (result: SettledPromise<T>) => {
      if (settled) return;
      settled = true;
      signal?.removeEventListener("abort", onAbort);
      resolve(result);
    };
    const onAbort = () => settle({ kind: "cancelled" });

    if (signal?.aborted) {
      onAbort();
      return;
    }
    signal?.addEventListener("abort", onAbort, { once: true });
    if (signal?.aborted) {
      onAbort();
      return;
    }

    // Intercept late settlement after abort to prevent unhandled rejection in the host process.
    void Promise.resolve(promise).then(
      (value) => settle({ kind: "resolved", value }),
      (cause: unknown) => settle({ kind: "rejected", cause }),
    );
  });
}

function isPromiseLike(value: unknown): value is PromiseLike<unknown> {
  return (
    typeof value === "object" &&
    value !== null &&
    "then" in value &&
    typeof (value as { readonly then?: unknown }).then === "function"
  );
}

async function awaitSourcePromise<T>(
  promise: PromiseLike<T>,
  filePath: string,
  signal?: AbortSignal,
): Promise<T> {
  const settled = await settleWithSignal(promise, signal);
  if (settled.kind === "cancelled") throw signal?.reason;
  if (settled.kind === "rejected") {
    if (signal?.aborted && settled.cause === signal.reason) {
      throw settled.cause;
    }
    if (settled.cause instanceof SourcePlacementError) throw settled.cause;
    const details =
      settled.cause instanceof Error
        ? (settled.cause.stack ?? settled.cause.message)
        : String(settled.cause);
    throw new SourceLoadError(
      `Failed to load deck source at ${filePath}:\n${details}`,
      { cause: settled.cause },
    );
  }
  return settled.value;
}

async function loadDeck(
  url: URL,
  exportName: string,
  signal?: AbortSignal,
): Promise<ReactNode | CommonNode> {
  const filePath = fileURLToPath(url);
  const deckModule = await awaitSourcePromise<Record<string, unknown>>(
    import(url.href),
    filePath,
    signal,
  );

  if (
    !Object.hasOwn(deckModule, exportName) ||
    deckModule[exportName] === undefined
  ) {
    throw new SourceLoadError(
      `Deck source at ${filePath} does not export ${JSON.stringify(exportName)}`,
    );
  }

  const exported = deckModule[exportName];
  if (exported instanceof CommonNode) {
    return exported;
  }

  if (isPromiseLike(exported)) {
    const resolved = await awaitSourcePromise(exported, filePath, signal);
    if (resolved instanceof CommonNode) {
      return resolved;
    }
    throw new SourceLoadError(
      `Deck source at ${filePath} export ${JSON.stringify(exportName)} resolved to an unsupported value; expected an editable document node`,
    );
  }

  if (typeof exported === "function") {
    const { createElement } = await import("react");
    return createElement(exported as ComponentType);
  }
  if (
    typeof exported === "object" &&
    exported !== null &&
    !Array.isArray(exported)
  ) {
    const { isValidElement } = await import("react");
    if (isValidElement(exported)) return exported;
  }

  throw new SourceLoadError(
    `Deck source at ${filePath} must export an editable document node, Promise of document node, React element, or zero-arg React component named ${JSON.stringify(exportName)}`,
  );
}

function invalidUseSystemFontsError(path: string): BuildError {
  return new BuildError([
    toBuildDiagnostic(
      path,
      "invalid-options",
      "useSystemFonts must be a boolean",
      {
        field: "useSystemFonts",
        expected: "boolean",
      },
    ),
  ]);
}

function resolveNodeFonts(options: {
  readonly fonts?: readonly (Font | FontProvider)[] | undefined;
  readonly useSystemFonts?: boolean | undefined;
}): readonly (Font | FontProvider)[] {
  // Precedence: caller-supplied fonts/providers first, then bundled Noto Sans SC, then OS fonts if opted in.
  return [
    ...(options.fonts ?? []),
    bundledFonts,
    ...(options.useSystemFonts ? [systemFonts] : []),
  ];
}

function throwSharedNodeOptionErrors(
  stage: "resolve" | "build",
  options: Record<string, unknown>,
  error: z.ZodError,
  includeExportName: boolean,
  exportNameAsTypeError = false,
): void {
  const field = error.issues[0]?.path[0];
  if (field === "useSystemFonts") {
    throw invalidUseSystemFontsError(`${stage}.useSystemFonts`);
  }
  if (field === "capabilities") {
    validateCapabilityNames(options["capabilities"]);
  }
  if (includeExportName && field === "exportName") {
    if (exportNameAsTypeError) {
      throw new TypeError(
        "Preview options exportName must be a non-empty string",
      );
    }
    throw new BuildError([
      toBuildDiagnostic(
        `${stage}.exportName`,
        "invalid-options",
        "exportName must be a non-empty string",
        { field: "exportName" },
      ),
    ]);
  }
}

function parseNodeResolveOptions(
  options: NodeResolveOptions,
  includeExportName: false,
): NodeResolveOptions;
function parseNodeResolveOptions(
  options: ResolveFromSourceOptions,
  includeExportName: true,
): ResolveFromSourceOptions;
function parseNodeResolveOptions(
  options: NodeResolveOptions | ResolveFromSourceOptions,
  includeExportName: boolean,
): ResolveFromSourceOptions {
  if (!isOptionRecord(options)) {
    throw invalidResolveOptionsError(
      resolveOptionsSchema.safeParse(options).error!,
    );
  }
  const schema = includeExportName
    ? resolveFromSourceOptionsSchema
    : nodeResolveOptionsSchema;
  const parsed = schema.safeParse(options);
  if (!parsed.success) {
    throwSharedNodeOptionErrors(
      "resolve",
      options,
      parsed.error,
      includeExportName,
    );
    throw invalidResolveOptionsError(parsed.error);
  }
  return parsed.data;
}

function parseNodeBuildOptions(
  options: NodeBuildOptions,
  includeExportName: false,
): NodeBuildOptions;
function parseNodeBuildOptions(
  options: BuildFromSourceOptions,
  includeExportName: true,
): BuildFromSourceOptions;
function parseNodeBuildOptions(
  options: NodeBuildOptions | BuildFromSourceOptions,
  includeExportName: boolean,
): BuildFromSourceOptions {
  if (!isOptionRecord(options)) {
    return parseCoreBuildOptions(options as BuildOptions);
  }
  const schema = includeExportName
    ? buildFromSourceOptionsSchema
    : nodeBuildOptionsSchema;
  const parsed = schema.safeParse(options);
  if (!parsed.success) {
    throwSharedNodeOptionErrors(
      "build",
      options,
      parsed.error,
      includeExportName,
    );
    throwBuildOptionsError(options, parsed.error);
  }
  return parsed.data;
}

/**
 * Node.js convenience `resolve` assembling caller `fonts`, bundled `Noto Sans SC`,
 * and optional OS `systemFonts` (`useSystemFonts: true`).
 */
export async function resolve(
  input: ReactNode | CommonNode,
  options: NodeResolveOptions = {},
): Promise<Resolution> {
  const { useSystemFonts, fonts, ...coreOptions } = parseNodeResolveOptions(
    options,
    false,
  );
  coreOptions.signal?.throwIfAborted();
  return await baseResolve(input, {
    ...coreOptions,
    fonts: resolveNodeFonts({ fonts, useSystemFonts }),
  });
}

/**
 * Node.js convenience `build` assembling caller `fonts`, bundled `Noto Sans SC`,
 * and optional OS `systemFonts` (`useSystemFonts: true`).
 */
export async function build(
  input: ReactNode | CommonNode,
  options: NodeBuildOptions = {},
): Promise<BuildResult> {
  const { useSystemFonts, fonts, ...coreOptions } = parseNodeBuildOptions(
    options,
    false,
  );
  coreOptions.signal?.throwIfAborted();
  return await baseBuild(input, {
    ...coreOptions,
    fonts: resolveNodeFonts({ fonts, useSystemFonts }),
  });
}

/**
 * Run a formal build from a Node.js local ESM source entry (`TS`, `TSX`, `MTS`, or `JSX`) via `esbuild`
 * with relative `NodeNext` extension fallback (`.js` -> `.ts`/`.tsx`, `.jsx` -> `.tsx`, `.mjs` -> `.mts`)
 * outside `node_modules`. Assembles caller `fonts`, bundled `Noto Sans SC`, and optional OS `systemFonts`
 * (`useSystemFonts: true`), covers source import, async deck promises, and expansion with cancellation
 * signals, and returns the same `BuildResult` as `build`.
 */
export async function buildFromSource(
  entry: string | URL,
  options: BuildFromSourceOptions = {},
): Promise<BuildResult> {
  const url = sourceUrl(entry);
  const {
    exportName = "default",
    useSystemFonts,
    fonts,
    ...coreOptions
  } = parseNodeBuildOptions(options, true);
  if (coreOptions.signal?.aborted) throw coreOptions.signal.reason;

  const hooks = registerSourceLoader();
  try {
    const deck = await loadDeck(url, exportName, coreOptions.signal);
    return await baseBuild(deck, {
      ...coreOptions,
      fonts: resolveNodeFonts({ fonts, useSystemFonts }),
    });
  } finally {
    hooks.deregister();
  }
}

function parseNodePreviewOptions(
  options: NodePreviewOptions | PreviewFromSourceOptions,
  includeExportName: false,
): NodePreviewOptions;
function parseNodePreviewOptions(
  options: PreviewFromSourceOptions,
  includeExportName: true,
): PreviewFromSourceOptions;
function parseNodePreviewOptions(
  options: NodePreviewOptions,
  includeExportName: false,
): NodePreviewOptions;
function parseNodePreviewOptions(
  options: PreviewFromSourceOptions,
  includeExportName: true,
): PreviewFromSourceOptions;
function parseNodePreviewOptions(
  options: NodePreviewOptions | PreviewFromSourceOptions,
  includeExportName: boolean,
): PreviewFromSourceOptions {
  if (!isOptionRecord(options)) {
    throw invalidResolveOptionsError(
      rawNodePreviewOptionsSchema.safeParse(options).error!,
    );
  }
  const schema = includeExportName
    ? previewFromSourceOptionsSchema
    : nodePreviewOptionsSchema;
  const parsed = schema.safeParse(options);
  if (!parsed.success) {
    throwSharedNodeOptionErrors(
      "resolve",
      options,
      parsed.error,
      includeExportName,
      true,
    );
    const field = parsed.error.issues[0]?.path[0];
    if (field === "pages" || field === "dpi") {
      throw invalidPngPaintOptionsError(parsed.error);
    }
    throw invalidResolveOptionsError(parsed.error);
  }
  return parsed.data;
}

function invalidPngPaintOptionsError(
  error: z.ZodError,
): RangeError | TypeError {
  if (error.issues[0]?.path[0] === "dpi") {
    return new RangeError("Preview DPI must be a positive finite number");
  }
  return invalidPaintOptionsError(error);
}

/**
 * Node.js convenience `paint` that consumes cross-platform self-contained SVGs
 * and rasterizes error-free pages to PNG via `@resvg/resvg-js` on demand.
 */
export async function paintPng(
  resolution: Resolution,
  options: PngPaintOptions = {},
): Promise<PngPaintResult> {
  const { paint } = await import("./preview.ts");
  const parsed = pngPaintOptionsSchema.safeParse(options);
  if (!parsed.success) throw invalidPngPaintOptionsError(parsed.error);
  const { dpi, signal, pages: requestedPages } = parsed.data;
  const painted = await paint(resolution, { pages: requestedPages, signal });
  const hasRenderablePage = painted.pages.some(
    (page) => page.errors.length === 0 && page.svg !== undefined,
  );
  if (!hasRenderablePage) {
    return Object.freeze({
      pages: painted.pages,
    });
  }

  signal?.throwIfAborted();
  const { renderAsync } = await import("@resvg/resvg-js");
  signal?.throwIfAborted();

  const pages: PngPreviewPageResult[] = [];
  for (const page of painted.pages) {
    if (page.errors.length > 0 || page.svg === undefined) {
      pages.push(page);
      continue;
    }
    if (signal !== undefined && pages.length > 0) {
      await new Promise<void>((resolve) => {
        setTimeout(resolve, 0);
      });
    }
    signal?.throwIfAborted();
    let png: Uint8Array;
    try {
      const image = await renderAsync(page.svg, {
        font: { loadSystemFonts: false },
        // Zoom samples the SVG at the output density while preserving its logical canvas.
        ...(dpi === undefined
          ? {}
          : { fitTo: { mode: "zoom", value: dpi / 96 } }),
      });
      png = new Uint8Array(image.asPng());
    } finally {
      signal?.throwIfAborted();
    }
    pages.push(
      Object.freeze({
        ...page,
        png,
      }),
    );
  }
  return Object.freeze({
    pages: Object.freeze(pages),
  });
}

async function runNodePreview(
  preparedInput: ReactNode | DeclarationContainer,
  options: NodePreviewOptions,
): Promise<PngPreviewResult> {
  const {
    capabilities,
    fonts,
    referenceDate,
    useSystemFonts,
    ...paintOptions
  } = options;
  const resolution = await resolveDocumentInput(preparedInput, {
    ...(capabilities === undefined ? {} : { capabilities }),
    fonts: resolveNodeFonts({ fonts, useSystemFonts }),
    ...(referenceDate === undefined ? {} : { referenceDate }),
    ...(paintOptions.signal === undefined
      ? {}
      : { signal: paintOptions.signal }),
  });
  const { pages } = await paintPng(resolution, paintOptions);
  return Object.freeze({
    report: resolution.report,
    pages,
    slides: resolution.slides,
    slide: (id: string) => resolution.slide(id),
  });
}

/**
 * Node.js convenience `preview` assembling caller `fonts`, bundled `Noto Sans SC`,
 * and optional OS `systemFonts` (`useSystemFonts: true`), then rasterizing error-free
 * pages into PNGs alongside self-contained SVGs.
 */
export async function previewPng(
  input: ReactNode | CommonNode,
  options: NodePreviewOptions = {},
): Promise<PngPreviewResult> {
  const prepared = prepareDocumentInput(input);
  const parsed = parseNodePreviewOptions(options, false);
  if (parsed.signal?.aborted) throw parsed.signal.reason;
  return runNodePreview(prepared, parsed);
}

/**
 * Run a formal static PNG preview from a Node.js local ESM source entry. Shares source loading
 * (including local relative `NodeNext` extension fallback outside `node_modules`), export selection,
 * Node font assembly, and cancellation semantics with `buildFromSource` and `previewPng`.
 */
export async function previewFromSource(
  entry: string | URL,
  options: PreviewFromSourceOptions = {},
): Promise<PngPreviewResult> {
  const url = sourceUrl(entry);
  const { exportName = "default", ...previewOptions } = parseNodePreviewOptions(
    options,
    true,
  );
  if (previewOptions.signal?.aborted) throw previewOptions.signal.reason;

  const hooks = registerSourceLoader();
  try {
    const deck = await loadDeck(url, exportName, previewOptions.signal);
    return await runNodePreview(prepareDocumentInput(deck), previewOptions);
  } finally {
    hooks.deregister();
  }
}

/**
 * Run a read-only resolve from a Node.js local ESM source entry. Shares source loading (including local
 * relative `NodeNext` extension fallback outside `node_modules`), export selection, and cancellation semantics
 * with `buildFromSource` and `previewFromSource`, without emitting PPTX or PNGs.
 * The return value is identical to `resolve`.
 */
export async function resolveFromSource(
  entry: string | URL,
  options: ResolveFromSourceOptions = {},
): Promise<Resolution> {
  const url = sourceUrl(entry);
  const {
    exportName = "default",
    useSystemFonts,
    fonts,
    ...resolveOptions
  } = parseNodeResolveOptions(options, true);
  if (resolveOptions.signal?.aborted) throw resolveOptions.signal.reason;

  const hooks = registerSourceLoader();
  try {
    const deck = await loadDeck(url, exportName, resolveOptions.signal);
    return await baseResolve(deck, {
      ...resolveOptions,
      fonts: resolveNodeFonts({ fonts, useSystemFonts }),
    });
  } finally {
    hooks.deregister();
  }
}
