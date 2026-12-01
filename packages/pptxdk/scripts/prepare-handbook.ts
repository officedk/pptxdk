import { createHash } from "node:crypto";
import {
  mkdir,
  readdir,
  readFile,
  rm,
  stat,
  writeFile,
} from "node:fs/promises";
import { dirname, join, posix, relative, resolve } from "node:path";
import { pathToFileURL } from "node:url";

import { parse as parseYaml } from "yaml";
import { z } from "zod";

export const DEFAULT_HANDBOOK_LOCALE = "en";
export const DEFAULT_HANDBOOK_BASE = "/pptxdk/";

export const HANDBOOK_LOCALE_PREFIXES: Readonly<Record<string, string>> = {
  en: "",
  "zh-CN": "zh",
};

export type HandbookSourceAsset = {
  /** Output path relative to the assembled page directory. */
  readonly relativePath: string;
  readonly content: Uint8Array;
};

/**
 * Cross-package handbook document entry contract shared between local pages
 * and workspace capability packages (such as `@pptxdk/core/handbook`).
 */
export type HandbookSourceEntry = {
  readonly slug: string;
  readonly locale: string;
  readonly filePath: string;
  readonly content: string;
  readonly assets?: readonly HandbookSourceAsset[];
};

const compatibilityEngineEvidenceSchema = z.object({
  app: z.string().trim().min(1),
  version: z.string().trim().min(1),
  os: z.string().trim().min(1),
  fonts: z.string().trim().min(1),
  summary: z.string().trim().min(1),
  evidenceRoute: z.string().trim().min(1).optional(),
});

export type CompatibilityEngineEvidence = z.infer<
  typeof compatibilityEngineEvidenceSchema
>;

export const compatibilityFactRowSchema = z.object({
  key: z.string().trim().min(1),
  role: z.enum(["canvas", "show"]),
  publicSymbols: z.array(z.string().trim().min(1)),
  formatBaseline: z.string().trim().min(1),
  extensions: z.array(z.string().trim().min(1)),
  targetViolationCode: z.string().trim().min(1).optional(),
  roundTripVerified: z.boolean(),
  codegenTargets: z.array(z.enum(["vanilla", "react"])),
  testPath: z.string().trim().min(1).optional(),
  noteRoute: z.string().trim().min(1).optional(),
  engineEvidence: z.array(compatibilityEngineEvidenceSchema).optional(),
});

export type CompatibilityFactRow = z.infer<typeof compatibilityFactRowSchema>;

const compatibilityTableFrontmatterSchema = z.object({
  columns: z.object({
    mechanism: z.string().trim().min(1),
    publicApi: z.string().trim().min(1),
    formatRequirements: z.string().trim().min(1),
    targetViolation: z.string().trim().min(1),
    roundTrip: z.string().trim().min(1),
    staticPreview: z.string().trim().min(1),
    engineEvidence: z.string().trim().min(1),
  }),
  labels: z.object({
    notApplicable: z.string().trim().min(1),
    notTested: z.string().trim().min(1),
    verified: z.string().trim().min(1),
    pending: z.string().trim().min(1),
  }),
});

type CompatibilityTableFrontmatter = z.infer<
  typeof compatibilityTableFrontmatterSchema
>;

const llmsSectionSchema = z.object({
  key: z.string().trim().min(1),
  title: z.string().trim().min(1),
});

const handbookLinkSchema = z.object({ link: z.string().optional() });
const handbookFrontmatterSchema = z.object({
  title: z.string().trim().min(1).optional(),
  description: z.string().trim().min(1).optional(),
  section: z.string().trim().min(1).optional(),
  order: z.number().int().optional(),
  llmsSections: z.array(llmsSectionSchema).optional(),
  compatibilityTable: compatibilityTableFrontmatterSchema.optional(),
  hero: z
    .object({ actions: z.array(handbookLinkSchema).optional() })
    .optional(),
  features: z.array(handbookLinkSchema).optional(),
});

type HandbookFrontmatter = z.infer<typeof handbookFrontmatterSchema>;

export type PreparedHandbookPage = {
  readonly locale: string;
  readonly slug: string;
  readonly route: string;
  readonly outputRelativePath: string;
  readonly outputPath: string;
  readonly sourcePath: string;
  readonly title: string;
  readonly description?: string;
  readonly section?: string;
  readonly order?: number;
  readonly llmsSections?: readonly {
    readonly key: string;
    readonly title: string;
  }[];
  readonly publicMarkdown: string;
};

export type PreparedHandbook = {
  readonly defaultLocale: string;
  readonly buildPagesDir: string;
  readonly pages: readonly PreparedHandbookPage[];
};

export type PrepareHandbookOptions = {
  readonly packageRoot?: string;
  readonly pagesDir?: string;
  readonly publicDir?: string;
  readonly buildPagesDir?: string;
  readonly defaultLocale?: string;
  readonly localePrefixes?: Readonly<Record<string, string>>;
  readonly extraSources?: readonly HandbookSourceEntry[];
  readonly compatibilityRows?: readonly CompatibilityFactRow[];
  readonly clean?: boolean;
};

export type EmitHandbookTextArtifactsOptions = {
  readonly prepared: PreparedHandbook;
  readonly distDir: string;
  readonly base?: string;
};

const packageRootDefault = resolve(import.meta.dirname, "..");

function toPosixPath(filePath: string): string {
  return filePath.replaceAll("\\", "/");
}

function normalizeRelativePosixPath(
  rawPath: string,
  label: string,
  context: string,
): string {
  const posixPath = toPosixPath(rawPath);
  if (
    posixPath.length === 0 ||
    posixPath.includes("\0") ||
    posixPath.startsWith("/")
  ) {
    throw new Error(`Invalid ${label} "${rawPath}" in ${context}`);
  }
  const normalized = posix.normalize(posixPath);
  if (
    normalized === "." ||
    normalized === ".." ||
    normalized.startsWith("../") ||
    posix.isAbsolute(normalized)
  ) {
    throw new Error(`Invalid ${label} "${rawPath}" in ${context}`);
  }
  return normalized;
}

function normalizeSlug(rawSlug: string, sourceFilePath: string): string {
  const normalized = normalizeRelativePosixPath(
    rawSlug,
    "handbook slug",
    sourceFilePath,
  );
  if (normalized.endsWith(".md")) {
    throw new Error(
      `Handbook slug "${rawSlug}" in ${sourceFilePath} must not include the .md extension`,
    );
  }
  return normalized;
}

function routeFromOutputRelativePath(outputRelativePath: string): string {
  const withoutExtension = outputRelativePath.replace(/\.md$/u, "");
  if (withoutExtension === "index") {
    return "/";
  }
  if (withoutExtension.endsWith("/index")) {
    return `/${withoutExtension.slice(0, -"index".length)}`;
  }
  return `/${withoutExtension}`;
}

function splitFrontmatter(
  content: string,
  sourceFilePath: string,
): {
  readonly rawFrontmatterBlock: string;
  readonly frontmatter: HandbookFrontmatter;
  readonly body: string;
  readonly bodyStartLine: number;
} {
  const match = /^(---\r?\n([\s\S]*?)\r?\n---(?:\r?\n|$))/u.exec(content);
  if (match === null) {
    return {
      rawFrontmatterBlock: "",
      frontmatter: {},
      body: content,
      bodyStartLine: 1,
    };
  }

  const rawFrontmatterBlock = match[1]!;
  const yamlSource = match[2]!;
  const body = content.slice(rawFrontmatterBlock.length);
  const bodyStartLine = rawFrontmatterBlock.split(/\r?\n/u).length;

  let parsedRaw: unknown;
  try {
    parsedRaw = parseYaml(yamlSource);
  } catch (error) {
    throw new Error(
      `Failed to parse YAML frontmatter in ${sourceFilePath}: ${error instanceof Error ? error.message : String(error)}`,
      { cause: error },
    );
  }

  if (parsedRaw === null || parsedRaw === undefined) {
    return {
      rawFrontmatterBlock,
      frontmatter: {},
      body,
      bodyStartLine,
    };
  }

  const parsed = handbookFrontmatterSchema.safeParse(parsedRaw);
  if (!parsed.success) {
    const details = parsed.error.issues
      .map((issue) => `${issue.path.join(".") || "<root>"}: ${issue.message}`)
      .join("; ");
    throw new Error(
      `Invalid handbook frontmatter in ${sourceFilePath}: ${details}`,
    );
  }

  return {
    rawFrontmatterBlock,
    frontmatter: parsed.data,
    body,
    bodyStartLine,
  };
}

function parseLocaleFilename(
  relativeFilePath: string,
  localePrefixes: Readonly<Record<string, string>>,
): { readonly slug: string; readonly locale: string } {
  const posixPath = toPosixPath(relativeFilePath);
  const locales = Object.keys(localePrefixes).toSorted(
    (left, right) => right.length - left.length,
  );
  for (const locale of locales) {
    const suffix = `.${locale}.md`;
    if (posixPath.endsWith(suffix)) {
      const slug = posixPath.slice(0, -suffix.length);
      return { slug: normalizeSlug(slug, relativeFilePath), locale };
    }
  }
  throw new Error(
    `Handbook source "${relativeFilePath}" must end with a registered locale suffix (${locales.map((locale) => `.${locale}.md`).join(", ")})`,
  );
}

async function discoverLocalSources(
  pagesDir: string,
  localePrefixes: Readonly<Record<string, string>>,
): Promise<readonly HandbookSourceEntry[]> {
  const entries: HandbookSourceEntry[] = [];

  async function walk(currentDir: string): Promise<void> {
    const dirents = await readdir(currentDir, { withFileTypes: true });
    const sorted = [...dirents].toSorted((left, right) =>
      left.name < right.name ? -1 : left.name > right.name ? 1 : 0,
    );
    for (const dirent of sorted) {
      if (dirent.name.startsWith(".")) {
        continue;
      }
      const fullPath = join(currentDir, dirent.name);
      if (dirent.isDirectory()) {
        await walk(fullPath);
        continue;
      }
      if (!dirent.isFile() || !dirent.name.endsWith(".md")) {
        continue;
      }
      const relPath = relative(pagesDir, fullPath);
      const { slug, locale } = parseLocaleFilename(relPath, localePrefixes);
      const content = await readFile(fullPath, "utf8");
      entries.push({
        slug,
        locale,
        filePath: fullPath,
        content,
      });
    }
  }

  await walk(pagesDir);
  return entries;
}

async function discoverPublicAssets(
  publicDir: string,
): Promise<
  readonly { readonly relativePath: string; readonly content: Uint8Array }[]
> {
  try {
    const stats = await stat(publicDir);
    if (!stats.isDirectory()) {
      return [];
    }
  } catch {
    return [];
  }

  const assets: {
    readonly relativePath: string;
    readonly content: Uint8Array;
  }[] = [];

  async function walk(currentDir: string): Promise<void> {
    const dirents = await readdir(currentDir, { withFileTypes: true });
    const sorted = [...dirents].toSorted((left, right) =>
      left.name < right.name ? -1 : left.name > right.name ? 1 : 0,
    );
    for (const dirent of sorted) {
      if (dirent.name.startsWith(".")) {
        continue;
      }
      const fullPath = join(currentDir, dirent.name);
      if (dirent.isDirectory()) {
        await walk(fullPath);
        continue;
      }
      if (!dirent.isFile()) {
        continue;
      }
      const relPath = normalizeRelativePosixPath(
        relative(publicDir, fullPath),
        "handbook public asset path",
        fullPath,
      );
      assets.push({
        relativePath: relPath,
        content: await readFile(fullPath),
      });
    }
  }

  await walk(publicDir);
  return assets;
}

function slugifyHeading(headingText: string): string {
  return headingText
    .trim()
    .toLowerCase()
    .replaceAll(/`([^`]+)`/gu, "$1")
    .replaceAll(/[^\p{L}\p{N}\s-]/gu, "")
    .trim()
    .replaceAll(/\s+/gu, "-")
    .replaceAll(/-+/gu, "-");
}

function forEachUnfencedLine(
  body: string,
  visitor: (line: string, lineIndex: number) => void,
): void {
  const lines = body.split(/\r?\n/u);
  let activeFenceChar: string | undefined;
  let activeFenceLength = 0;

  for (let index = 0; index < lines.length; index += 1) {
    const line = lines[index]!;
    const trimmed = line.trimStart();
    if (activeFenceChar === undefined) {
      const openMatch = /^(`{3,}|~{3,})/u.exec(trimmed);
      if (openMatch !== null) {
        activeFenceChar = openMatch[1]![0];
        activeFenceLength = openMatch[1]!.length;
        continue;
      }
      visitor(line, index);
    } else {
      const closePattern = new RegExp(
        `^${activeFenceChar}{${String(activeFenceLength)},}\\s*$`,
        "u",
      );
      if (closePattern.test(trimmed)) {
        activeFenceChar = undefined;
        activeFenceLength = 0;
      }
    }
  }
}

function extractHeadingAnchors(body: string): ReadonlySet<string> {
  const anchors = new Set<string>();
  const slugCounts = new Map<string, number>();

  forEachUnfencedLine(body, (line) => {
    const headingMatch = /^#{1,6}\s+(.+?)\s*#*$/u.exec(line);
    if (headingMatch === null) {
      return;
    }
    let rawHeading = headingMatch[1]!.trim();
    const explicitMatch = /\s*\{#([A-Za-z0-9_-]+)\}\s*$/u.exec(rawHeading);
    if (explicitMatch !== null) {
      anchors.add(explicitMatch[1]!);
      rawHeading = rawHeading.slice(0, explicitMatch.index).trim();
    }
    const baseSlug = slugifyHeading(rawHeading);
    if (baseSlug.length === 0) {
      return;
    }
    const count = slugCounts.get(baseSlug) ?? 0;
    slugCounts.set(baseSlug, count + 1);
    anchors.add(count === 0 ? baseSlug : `${baseSlug}-${String(count)}`);
  });

  return anchors;
}

function extractFirstHeading(body: string): string | undefined {
  let heading: string | undefined;
  forEachUnfencedLine(body, (line) => {
    if (heading !== undefined) {
      return;
    }
    const match = /^#\s+(.+?)\s*#*$/u.exec(line);
    if (match !== null) {
      heading = match[1]!.replace(/\s*\{#[A-Za-z0-9_-]+\}\s*$/u, "").trim();
    }
  });
  return heading;
}

function escapeMarkdownTableCell(value: string): string {
  return value.replaceAll("|", "\\|").replaceAll(/\r?\n/gu, " ");
}

function renderMarkdownTable(
  headers: readonly string[],
  rows: readonly (readonly string[])[],
): string {
  const headerLine = `| ${headers.map(escapeMarkdownTableCell).join(" | ")} |`;
  const separatorLine = `| ${headers.map(() => "---").join(" | ")} |`;
  const bodyLines = rows.map(
    (cells) => `| ${cells.map(escapeMarkdownTableCell).join(" | ")} |`,
  );
  return [headerLine, separatorLine, ...bodyLines].join("\n");
}

function formatCompatibilityTable(
  config: CompatibilityTableFrontmatter,
  rows: readonly CompatibilityFactRow[],
): string {
  const { columns, labels } = config;
  const headers = [
    columns.mechanism,
    columns.publicApi,
    columns.formatRequirements,
    columns.targetViolation,
    columns.roundTrip,
    columns.staticPreview,
    columns.engineEvidence,
  ];

  if (rows.length === 0) {
    return renderMarkdownTable(headers, [
      [labels.pending, "—", "—", "—", "—", "—", "—"],
    ]);
  }

  const renderedRows = rows.map((row) => {
    const mechanismCell =
      row.noteRoute !== undefined
        ? `[\`${row.key}\`](${row.noteRoute})`
        : `\`${row.key}\``;
    const publicApiCell =
      row.publicSymbols.length > 0
        ? row.publicSymbols.map((symbol) => `\`${symbol}\``).join(", ")
        : "—";
    const formatParts = [
      `\`${row.formatBaseline}\``,
      ...row.extensions.map((extension) => `\`${extension}\``),
    ];
    const formatRequirementsCell = formatParts.join(" + ");
    const targetViolationCell =
      row.targetViolationCode !== undefined
        ? `\`${row.targetViolationCode}\``
        : "—";
    const roundTripParts: string[] = [];
    if (row.roundTripVerified) {
      roundTripParts.push(labels.verified);
    }
    if (row.codegenTargets.length > 0) {
      roundTripParts.push(
        row.codegenTargets.map((target) => `\`${target}\``).join(" / "),
      );
    }
    const roundTripCell =
      roundTripParts.length > 0 ? roundTripParts.join(" · ") : "—";
    const staticPreviewCell =
      row.role === "show" ? labels.notApplicable : labels.verified;
    const engineEvidenceCell =
      row.engineEvidence === undefined || row.engineEvidence.length === 0
        ? labels.notTested
        : row.engineEvidence
            .map((evidence) => {
              const summary = `${evidence.app} ${evidence.version} (${evidence.os}; ${evidence.fonts}): ${evidence.summary}`;
              return evidence.evidenceRoute !== undefined
                ? `[${summary}](${evidence.evidenceRoute})`
                : summary;
            })
            .join("; ");

    return [
      mechanismCell,
      publicApiCell,
      formatRequirementsCell,
      targetViolationCell,
      roundTripCell,
      staticPreviewCell,
      engineEvidenceCell,
    ];
  });

  return renderMarkdownTable(headers, renderedRows);
}

async function validateCompatibilityRowReferences(
  rows: readonly CompatibilityFactRow[],
  packageRoot: string,
  pagesByRoute: ReadonlyMap<
    string,
    { readonly anchors: ReadonlySet<string>; readonly sourcePath: string }
  >,
  consumerSourcePath: string,
): Promise<void> {
  for (const row of rows) {
    if (row.testPath !== undefined) {
      const normalizedTestPath = normalizeRelativePosixPath(
        row.testPath,
        `testPath for mechanism "${row.key}"`,
        consumerSourcePath,
      );
      const resolvedTestPath = resolve(packageRoot, normalizedTestPath);
      try {
        const stats = await stat(resolvedTestPath);
        if (!stats.isFile()) {
          throw new Error(
            `Compatibility mechanism "${row.key}" references non-file testPath "${row.testPath}" (resolved to ${resolvedTestPath})`,
          );
        }
      } catch (error) {
        if (
          error instanceof Error &&
          error.message.includes("references non-file testPath")
        ) {
          throw error;
        }
        throw new Error(
          `Compatibility mechanism "${row.key}" references missing testPath "${row.testPath}" (expected at ${resolvedTestPath})`,
          { cause: error },
        );
      }
    }

    if (row.noteRoute !== undefined) {
      const [rawRoutePath, anchor] = row.noteRoute.split("#", 2);
      const routePath =
        rawRoutePath !== undefined && rawRoutePath.length > 0
          ? rawRoutePath
          : "/";
      const targetPage = pagesByRoute.get(routePath);
      if (targetPage === undefined) {
        throw new Error(
          `Compatibility mechanism "${row.key}" references unknown noteRoute "${row.noteRoute}" from ${consumerSourcePath}`,
        );
      }
      if (
        anchor !== undefined &&
        anchor.length > 0 &&
        !targetPage.anchors.has(anchor)
      ) {
        throw new Error(
          `Compatibility mechanism "${row.key}" references missing anchor "#${anchor}" in "${routePath}" (${targetPage.sourcePath})`,
        );
      }
    }
  }
}

function expandSlotsInBody(
  body: string,
  bodyStartLine: number,
  sourceFilePath: string,
  frontmatter: HandbookFrontmatter,
  compatibilityRows: readonly CompatibilityFactRow[],
): { readonly expandedBody: string; readonly usedCompatibilityTable: boolean } {
  const lines = body.split(/\r?\n/u);
  const outputLines: string[] = [];
  let activeFenceChar: string | undefined;
  let activeFenceLength = 0;
  let usedCompatibilityTable = false;

  for (let index = 0; index < lines.length; index += 1) {
    const line = lines[index]!;
    const trimmed = line.trimStart();

    if (activeFenceChar === undefined) {
      const openMatch = /^(`{3,}|~{3,})/u.exec(trimmed);
      if (openMatch !== null) {
        activeFenceChar = openMatch[1]![0];
        activeFenceLength = openMatch[1]!.length;
        outputLines.push(line);
        continue;
      }

      const slotPattern = /<!--\s*@([^\s>]+)\s*-->/gu;
      let match = slotPattern.exec(line);
      if (match === null) {
        outputLines.push(line);
        continue;
      }

      let replacedLine = line;
      while (match !== null) {
        const slotName = match[1]!;
        const lineNumber = bodyStartLine + index;
        if (slotName !== "compatibility-table") {
          throw new Error(
            `Unknown handbook slot "@${slotName}" in ${sourceFilePath}:${String(lineNumber)}`,
          );
        }
        if (frontmatter.compatibilityTable === undefined) {
          throw new Error(
            `Handbook slot "@compatibility-table" in ${sourceFilePath}:${String(lineNumber)} requires a "compatibilityTable" definition in YAML frontmatter`,
          );
        }
        usedCompatibilityTable = true;
        const renderedTable = formatCompatibilityTable(
          frontmatter.compatibilityTable,
          compatibilityRows,
        );
        replacedLine = replacedLine.replace(match[0], renderedTable);
        match = slotPattern.exec(line);
      }
      outputLines.push(replacedLine);
    } else {
      const closePattern = new RegExp(
        `^${activeFenceChar}{${String(activeFenceLength)},}\\s*$`,
        "u",
      );
      if (closePattern.test(trimmed)) {
        activeFenceChar = undefined;
        activeFenceLength = 0;
      }
      outputLines.push(line);
    }
  }

  return {
    expandedBody: outputLines.join("\n"),
    usedCompatibilityTable,
  };
}

function contentDigest(bytes: Uint8Array): string {
  return createHash("sha256").update(bytes).digest("hex");
}

async function syncOutputDirectory(
  directory: string,
  expectedFiles: ReadonlyMap<string, Uint8Array>,
  clean: boolean,
): Promise<void> {
  if (clean) {
    await rm(directory, { recursive: true, force: true });
  }
  await mkdir(directory, { recursive: true });

  // Remove stale generated files so deleted source pages never linger in dev or build.
  async function pruneStale(currentDir: string): Promise<boolean> {
    const dirents = await readdir(currentDir, { withFileTypes: true });
    let hasRemainingEntries = false;
    for (const dirent of dirents) {
      const fullPath = join(currentDir, dirent.name);
      if (dirent.isDirectory()) {
        const childHasEntries = await pruneStale(fullPath);
        if (!childHasEntries) {
          await rm(fullPath, { recursive: true, force: true });
        } else {
          hasRemainingEntries = true;
        }
        continue;
      }
      const relKey = toPosixPath(relative(directory, fullPath));
      if (!expectedFiles.has(relKey)) {
        await rm(fullPath, { force: true });
      } else {
        hasRemainingEntries = true;
      }
    }
    return hasRemainingEntries;
  }

  await pruneStale(directory);

  for (const [relKey, nextBytes] of expectedFiles) {
    const targetPath = join(directory, relKey);
    await mkdir(dirname(targetPath), { recursive: true });
    let shouldWrite = true;
    try {
      const existingBytes = await readFile(targetPath);
      if (contentDigest(existingBytes) === contentDigest(nextBytes)) {
        shouldWrite = false;
      }
    } catch {
      shouldWrite = true;
    }
    if (shouldWrite) {
      await writeFile(targetPath, nextBytes);
    }
  }
}

/**
 * Assembles localized handbook source pages and optional cross-package sources
 * into plain Markdown files under `.build/pages` for VitePress consumption.
 *
 * All prose, table headers, and status labels come from the Markdown source
 * files themselves; this assembler only validates routes, slots, and references.
 */
export async function prepareHandbook(
  options: PrepareHandbookOptions = {},
): Promise<PreparedHandbook> {
  const packageRoot = resolve(options.packageRoot ?? packageRootDefault);
  const pagesDir = resolve(
    options.pagesDir ?? join(packageRoot, "handbook/pages"),
  );
  const publicDir = resolve(
    options.publicDir ?? join(packageRoot, "handbook/public"),
  );
  const buildPagesDir = resolve(
    options.buildPagesDir ?? join(packageRoot, "handbook/.build/pages"),
  );
  const defaultLocale = options.defaultLocale ?? DEFAULT_HANDBOOK_LOCALE;
  const localePrefixes = options.localePrefixes ?? HANDBOOK_LOCALE_PREFIXES;
  const clean = options.clean ?? false;

  const validatedRows = (options.compatibilityRows ?? []).map((row) =>
    compatibilityFactRowSchema.parse(row),
  );

  const localSources = await discoverLocalSources(pagesDir, localePrefixes);
  const allSources: HandbookSourceEntry[] = [...localSources];

  for (const extraSource of options.extraSources ?? []) {
    if (!(extraSource.locale in localePrefixes)) {
      throw new Error(
        `Unsupported handbook locale "${extraSource.locale}" in ${extraSource.filePath}`,
      );
    }
    allSources.push({
      ...extraSource,
      slug: normalizeSlug(extraSource.slug, extraSource.filePath),
    });
  }

  const seenRouteKeys = new Map<string, HandbookSourceEntry>();
  const parsedEntries: {
    readonly source: HandbookSourceEntry;
    readonly outputRelativePath: string;
    readonly route: string;
    readonly rawFrontmatterBlock: string;
    readonly frontmatter: HandbookFrontmatter;
    readonly body: string;
    readonly bodyStartLine: number;
    readonly anchors: ReadonlySet<string>;
  }[] = [];

  for (const source of allSources) {
    const routeKey = `${source.locale}:${source.slug}`;
    const existing = seenRouteKeys.get(routeKey);
    if (existing !== undefined) {
      throw new Error(
        `Duplicate handbook route (${source.locale}, "${source.slug}") claimed by both ${existing.filePath} and ${source.filePath}`,
      );
    }
    seenRouteKeys.set(routeKey, source);

    const localePrefix = localePrefixes[source.locale];
    if (localePrefix === undefined) {
      throw new Error(
        `Unsupported handbook locale "${source.locale}" in ${source.filePath}`,
      );
    }

    const outputRelativePath =
      localePrefix.length > 0
        ? `${localePrefix}/${source.slug}.md`
        : `${source.slug}.md`;
    const route = routeFromOutputRelativePath(outputRelativePath);
    const { rawFrontmatterBlock, frontmatter, body, bodyStartLine } =
      splitFrontmatter(source.content, source.filePath);

    parsedEntries.push({
      source,
      outputRelativePath,
      route,
      rawFrontmatterBlock,
      frontmatter,
      body,
      bodyStartLine,
      anchors: extractHeadingAnchors(body),
    });
  }

  const pagesByRoute = new Map(
    parsedEntries.map((entry) => [
      entry.route,
      { anchors: entry.anchors, sourcePath: entry.source.filePath },
    ]),
  );

  const expectedFiles = new Map<string, Uint8Array>();
  const preparedPages: PreparedHandbookPage[] = [];

  for (const entry of parsedEntries) {
    // VitePress checks Markdown links, while home cards and actions live in frontmatter.
    const { hero, features } = entry.frontmatter;
    for (const { link } of [...(hero?.actions ?? []), ...(features ?? [])]) {
      if (link?.startsWith("/") && !link.startsWith("//")) {
        const route = link.split(/[?#]/u, 1)[0]!.replace(/\.(?:html|md)$/u, "");
        if (!pagesByRoute.has(route) && !pagesByRoute.has(route + "/")) {
          throw new Error(
            `Handbook link "${link}" has no target page in ${entry.source.filePath}`,
          );
        }
      }
    }
    const { expandedBody, usedCompatibilityTable } = expandSlotsInBody(
      entry.body,
      entry.bodyStartLine,
      entry.source.filePath,
      entry.frontmatter,
      validatedRows,
    );

    if (usedCompatibilityTable) {
      await validateCompatibilityRowReferences(
        validatedRows,
        packageRoot,
        pagesByRoute,
        entry.source.filePath,
      );
    }

    const relativeSourcePath = toPosixPath(
      relative(packageRoot, entry.source.filePath),
    );
    const generatedMarker = `<!-- generated: source=${relativeSourcePath} -->`;
    const publicMarkdown =
      entry.rawFrontmatterBlock.length > 0
        ? `${entry.rawFrontmatterBlock}${expandedBody}`
        : expandedBody;
    const vitepressMarkdown =
      entry.rawFrontmatterBlock.length > 0
        ? `${entry.rawFrontmatterBlock}${generatedMarker}\n${expandedBody}`
        : `${generatedMarker}\n${expandedBody}`;

    expectedFiles.set(
      entry.outputRelativePath,
      Buffer.from(vitepressMarkdown, "utf8"),
    );

    if (entry.source.assets !== undefined) {
      const pageOutputDir = posix.dirname(entry.outputRelativePath);
      for (const asset of entry.source.assets) {
        const normalizedAssetPath = normalizeRelativePosixPath(
          asset.relativePath,
          "handbook asset path",
          entry.source.filePath,
        );
        const targetAssetKey =
          pageOutputDir === "."
            ? normalizedAssetPath
            : posix.join(pageOutputDir, normalizedAssetPath);
        if (expectedFiles.has(targetAssetKey)) {
          throw new Error(
            `Duplicate handbook asset path "${targetAssetKey}" from ${entry.source.filePath}`,
          );
        }
        expectedFiles.set(targetAssetKey, asset.content);
      }
    }

    const title =
      entry.frontmatter.title ??
      extractFirstHeading(expandedBody) ??
      entry.source.slug;

    preparedPages.push({
      locale: entry.source.locale,
      slug: entry.source.slug,
      route: entry.route,
      outputRelativePath: entry.outputRelativePath,
      outputPath: join(buildPagesDir, entry.outputRelativePath),
      sourcePath: entry.source.filePath,
      title,
      ...(entry.frontmatter.description !== undefined && {
        description: entry.frontmatter.description,
      }),
      ...(entry.frontmatter.section !== undefined && {
        section: entry.frontmatter.section,
      }),
      ...(entry.frontmatter.order !== undefined && {
        order: entry.frontmatter.order,
      }),
      ...(entry.frontmatter.llmsSections !== undefined && {
        llmsSections: entry.frontmatter.llmsSections,
      }),
      publicMarkdown,
    });
  }

  const publicAssetEntries = await discoverPublicAssets(publicDir);
  for (const asset of publicAssetEntries) {
    const targetPublicKey = posix.join("public", asset.relativePath);
    if (expectedFiles.has(targetPublicKey)) {
      throw new Error(
        `Handbook public asset "${asset.relativePath}" collides with generated file "${targetPublicKey}"`,
      );
    }
    expectedFiles.set(targetPublicKey, asset.content);
  }

  await syncOutputDirectory(buildPagesDir, expectedFiles, clean);

  return {
    defaultLocale,
    buildPagesDir,
    pages: preparedPages.toSorted((left, right) =>
      left.outputRelativePath < right.outputRelativePath
        ? -1
        : left.outputRelativePath > right.outputRelativePath
          ? 1
          : 0,
    ),
  };
}

function normalizeBasePath(base: string): string {
  const withLeading = base.startsWith("/") ? base : `/${base}`;
  return withLeading.endsWith("/") ? withLeading : `${withLeading}/`;
}

function comparePagesInSection(
  left: PreparedHandbookPage,
  right: PreparedHandbookPage,
): number {
  const leftOrder = left.order ?? Number.MAX_SAFE_INTEGER;
  const rightOrder = right.order ?? Number.MAX_SAFE_INTEGER;
  if (leftOrder !== rightOrder) {
    return leftOrder - rightOrder;
  }
  return left.slug < right.slug ? -1 : left.slug > right.slug ? 1 : 0;
}

/**
 * Generates `llms.txt` strictly from the assembled default-locale pages and
 * the root index page's frontmatter section metadata (zero hardcoded prose).
 */
export function renderLlmsTxt(
  prepared: PreparedHandbook,
  base = DEFAULT_HANDBOOK_BASE,
): string {
  const normalizedBase = normalizeBasePath(base);
  const defaultPages = prepared.pages.filter(
    (page) => page.locale === prepared.defaultLocale,
  );
  const homePage = defaultPages.find((page) => page.slug === "index");
  if (homePage === undefined) {
    throw new Error(
      `Cannot generate llms.txt: missing index page for default locale "${prepared.defaultLocale}"`,
    );
  }

  const lines: string[] = [`# ${homePage.title}`, ""];
  if (homePage.description !== undefined) {
    lines.push(`> ${homePage.description}`, "");
  }

  const contentPages = defaultPages.filter((page) => page.slug !== "index");
  const pagesBySection = new Map<string, PreparedHandbookPage[]>();
  for (const page of contentPages) {
    const key = page.section ?? "";
    const bucket = pagesBySection.get(key) ?? [];
    bucket.push(page);
    pagesBySection.set(key, bucket);
  }

  const emittedSections = new Set<string>();
  const declaredSections = homePage.llmsSections ?? [];
  for (const section of declaredSections) {
    const sectionPages = pagesBySection.get(section.key);
    if (sectionPages === undefined || sectionPages.length === 0) {
      continue;
    }
    emittedSections.add(section.key);
    lines.push(`## ${section.title}`, "");
    for (const page of sectionPages.toSorted(comparePagesInSection)) {
      const link = `${normalizedBase}${page.outputRelativePath}`;
      const suffix =
        page.description !== undefined ? `: ${page.description}` : "";
      lines.push(`- [${page.title}](${link})${suffix}`);
    }
    lines.push("");
  }

  const remainingPages = contentPages
    .filter((page) => !emittedSections.has(page.section ?? ""))
    .toSorted(comparePagesInSection);
  for (const page of remainingPages) {
    const link = `${normalizedBase}${page.outputRelativePath}`;
    const suffix =
      page.description !== undefined ? `: ${page.description}` : "";
    lines.push(`- [${page.title}](${link})${suffix}`);
  }
  if (remainingPages.length > 0) {
    lines.push("");
  }

  return `${lines.join("\n").trimEnd()}\n`;
}

/**
 * Writes public same-route `.md` copies and root `llms.txt` into the built
 * static site output directory for direct Agent consumption.
 */
export async function emitHandbookTextArtifacts(
  options: EmitHandbookTextArtifactsOptions,
): Promise<void> {
  const distDir = resolve(options.distDir);
  const llmsTxtContent = renderLlmsTxt(options.prepared, options.base);

  for (const page of options.prepared.pages) {
    const targetPath = join(distDir, page.outputRelativePath);
    await mkdir(dirname(targetPath), { recursive: true });
    await writeFile(targetPath, page.publicMarkdown, "utf8");
  }

  await writeFile(join(distDir, "llms.txt"), llmsTxtContent, "utf8");
}

const mainFile = process.argv[1];
if (
  mainFile !== undefined &&
  pathToFileURL(resolve(mainFile)).href === import.meta.url
) {
  const clean = process.argv.includes("--clean");
  const prepared = await prepareHandbook({ clean });
  process.stdout.write(
    `Prepared ${String(prepared.pages.length)} handbook page(s) in ${prepared.buildPagesDir}\n`,
  );
}
