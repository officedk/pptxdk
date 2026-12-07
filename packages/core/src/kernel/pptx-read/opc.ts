import { FlateErrorCode, strFromU8, unzipSync } from "fflate";
import { z } from "zod";

import {
  ImportError,
  type ImportDiagnostic,
} from "#/kernel/pptx-read/diagnostics.ts";
import {
  CONTENT_TYPES_NS,
  OPC_REL_NS,
  P_NS,
  REL_OFFICE_DOCUMENT,
  STRICT_NS_PREFIX,
} from "#/kernel/pptx-read/namespaces.ts";
import {
  MalformedXmlPartError,
  XmlElementCursor,
  parseXmlPart,
} from "#/kernel/pptx-read/xml-reader.ts";

/** Zod schema for an OPC `<Relationship>` element attributes. */
export const opcRelationshipSchema = z.object({
  Id: z.string().min(1),
  Type: z.string().min(1),
  Target: z.string().min(1),
  TargetMode: z.enum(["Internal", "External"]).default("Internal"),
});
export type OpcRelationship = z.infer<typeof opcRelationshipSchema>;

export type ParsedRelationshipEntry = OpcRelationship & {
  readonly xpath: string;
};

function trimTrailingSlashes(pathValue: string): string {
  let end = pathValue.length;
  while (end > 0 && pathValue.charCodeAt(end - 1) === 47) end -= 1;
  return pathValue.slice(0, end);
}

function posixDirname(pathValue: string): string {
  if (pathValue.length === 0) return ".";
  let end = pathValue.length;
  while (end > 0 && pathValue.charCodeAt(end - 1) === 47) end -= 1;
  if (end === 0) return "/";
  const slash = pathValue.lastIndexOf("/", end - 1);
  if (slash < 0) return ".";
  if (slash === 0) return "/";
  let dirEnd = slash;
  while (dirEnd > 0 && pathValue.charCodeAt(dirEnd - 1) === 47) dirEnd -= 1;
  return dirEnd === 0 ? "/" : pathValue.slice(0, dirEnd);
}

function posixBasename(pathValue: string): string {
  const trimmed = trimTrailingSlashes(pathValue);
  if (trimmed.length === 0) return "";
  const slash = trimmed.lastIndexOf("/");
  return slash < 0 ? trimmed : trimmed.slice(slash + 1);
}

function posixExtname(pathValue: string): string {
  const base = posixBasename(pathValue);
  const dot = base.lastIndexOf(".");
  return dot <= 0 ? "" : base.slice(dot);
}

function posixNormalize(pathValue: string): string {
  if (pathValue.length === 0) return ".";
  const isAbsolute = pathValue.startsWith("/");
  const trailingSlash = pathValue.endsWith("/");
  const stack: string[] = [];
  for (const segment of pathValue.split("/")) {
    if (segment === "" || segment === ".") continue;
    if (segment === "..") {
      if (stack.length > 0 && stack[stack.length - 1] !== "..") {
        stack.pop();
      } else if (!isAbsolute) {
        stack.push("..");
      }
    } else {
      stack.push(segment);
    }
  }
  if (stack.length === 0) {
    return isAbsolute ? "/" : trailingSlash ? "./" : ".";
  }
  const body = stack.join("/");
  const result = isAbsolute ? `/${body}` : body;
  return trailingSlash ? `${result}/` : result;
}

/** Computes the OPC relationships part path for a given source part (or `""` for package root). */
export function relsPathFor(partPath: string): string {
  if (partPath === "") return "_rels/.rels";
  const dir = posixDirname(partPath);
  const base = posixBasename(partPath);
  return dir === "." ? `_rels/${base}.rels` : `${dir}/_rels/${base}.rels`;
}

/** Resolves a relative or root-anchored OPC target against its owning part path. */
export function resolvePartPath(
  sourcePartPath: string,
  target: string,
): string | undefined {
  const normalizedTarget = target.replace(/\\/gu, "/");
  if (normalizedTarget === "") return undefined;
  const baseDir =
    sourcePartPath === "" || sourcePartPath === "_rels/.rels"
      ? ""
      : posixDirname(sourcePartPath);
  const joined = normalizedTarget.startsWith("/")
    ? normalizedTarget.slice(1)
    : baseDir === "" || baseDir === "."
      ? normalizedTarget
      : `${baseDir}/${normalizedTarget}`;
  const normalized = posixNormalize(joined);
  if (
    normalized === "." ||
    normalized === ".." ||
    normalized.startsWith("../") ||
    normalized.startsWith("/")
  ) {
    return undefined;
  }
  return normalized;
}

/** Parses and validates all `<Relationship>` entries in an OPC `.rels` XML part. */
export function parseRelationshipsXml(
  relsPartPath: string,
  xmlText: string,
): {
  readonly entries: readonly ParsedRelationshipEntry[];
  readonly diagnostics: readonly ImportDiagnostic[];
} {
  const root = parseXmlPart(relsPartPath, xmlText);
  if (
    (root.namespaceURI ?? "") !== OPC_REL_NS ||
    (root.localName ?? root.tagName) !== "Relationships"
  ) {
    throw new MalformedXmlPartError(
      relsPartPath,
      `Expected OPC Relationships root, got ${root.namespaceURI ?? ""}:${root.localName ?? root.tagName}`,
    );
  }
  const cursor = XmlElementCursor.createRoot(
    root,
    relsPartPath,
    "/Relationships",
  );
  const entries: ParsedRelationshipEntry[] = [];
  const diagnostics: ImportDiagnostic[] = [];
  for (const relCursor of cursor.children(OPC_REL_NS, "Relationship")) {
    const raw = relCursor.attrsObject(["Id", "Type", "Target", "TargetMode"]);
    const parsed = opcRelationshipSchema.safeParse(raw);
    if (!parsed.success) {
      diagnostics.push({
        code: "broken-relationship",
        category: "corrupt-input",
        disposition: "omitted",
        location: { part: relsPartPath, xpath: relCursor.xpath },
        relationshipId: raw["Id"] ?? "",
      });
      continue;
    }
    entries.push({
      ...parsed.data,
      xpath: relCursor.xpath,
    });
  }
  return { entries, diagnostics };
}

export type PptxPackage = {
  readonly presentationPath: string;
  readonly presentationRoot: XmlElementCursor;
  readonly presentationRels: readonly ParsedRelationshipEntry[];
  readonly relDiagnostics: readonly ImportDiagnostic[];
  hasPart(partPath: string): boolean;
  readContentType(partPath: string): string | undefined;
  readTextPart(partPath: string): string | undefined;
  readDetachedBytes(partPath: string): Uint8Array | undefined;
  readRelationships(partPath: string): {
    readonly entries: readonly ParsedRelationshipEntry[];
    readonly diagnostics: readonly ImportDiagnostic[];
  };
};

function detectStrictBaselineIssue(
  part: string,
  entries: readonly ParsedRelationshipEntry[],
): ImportError | undefined {
  for (const entry of entries) {
    if (entry.Type.startsWith(STRICT_NS_PREFIX)) {
      return new ImportError(
        {
          code: "unsupported-format-baseline",
          category: "unsupported",
          disposition: "aborted",
          baseline: "ISO/IEC 29500 Strict",
          detectedNamespace: entry.Type,
          location: { part, xpath: entry.xpath },
        },
        `Unsupported ISO/IEC 29500 Strict OOXML relationship (${entry.Type}) in ${part}`,
      );
    }
  }
  return undefined;
}

// fflate's synchronous reader throws unbranded Errors. Pair its format codes with
// their reader messages because the host decoder may throw its own numeric codes.
const archiveFormatMessages = new Map<number, string>([
  [FlateErrorCode.UnexpectedEOF, "unexpected EOF"],
  [FlateErrorCode.InvalidBlockType, "invalid block type"],
  [FlateErrorCode.InvalidLengthLiteral, "invalid length/literal"],
  [FlateErrorCode.InvalidDistance, "invalid distance"],
  [FlateErrorCode.InvalidUTF8, "invalid UTF-8 data"],
  [FlateErrorCode.InvalidZipData, "invalid zip data"],
]);

function archiveError(error: Error): ImportError {
  return new ImportError(
    {
      code: "corrupt-archive",
      category: "corrupt-input",
      disposition: "aborted",
    },
    `Failed to unzip PPTX archive: ${error.message}`,
  );
}

const ZIP_EOCD_MIN_SIZE = 22;
const ZIP_EOCD_MAX_COMMENT = 0xffff;
const ZIP_EOCD_SIG = 0x06054b50;
const ZIP_CD_HEADER_SIG = 0x02014b50;
const ZIP_LOCAL_HEADER_SIG = 0x04034b50;
const ZIP64_SENTINEL_U16 = 0xffff;
const ZIP64_SENTINEL_U32 = 0xffffffff;

/**
 * Slices off leading prefix bytes (such as a prepended older archive) when the
 * trailing standard EOCD, shifted central directory, and local file header
 * signatures all close cleanly at a positive offset `delta`.
 */
function slicePrefixedZipArchive(bytes: Uint8Array): Uint8Array {
  if (bytes.byteLength < ZIP_EOCD_MIN_SIZE) return bytes;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const minOffset = Math.max(
    0,
    bytes.byteLength - ZIP_EOCD_MIN_SIZE - ZIP_EOCD_MAX_COMMENT,
  );
  let eocdOffset = -1;
  for (let i = bytes.byteLength - ZIP_EOCD_MIN_SIZE; i >= minOffset; i -= 1) {
    if (view.getUint32(i, true) !== ZIP_EOCD_SIG) continue;
    const commentLength = view.getUint16(i + 20, true);
    if (i + ZIP_EOCD_MIN_SIZE + commentLength === bytes.byteLength) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset < 0) return bytes;

  const diskNumber = view.getUint16(eocdOffset + 4, true);
  const cdDisk = view.getUint16(eocdOffset + 6, true);
  const cdSize = view.getUint32(eocdOffset + 12, true);
  const cdOffset = view.getUint32(eocdOffset + 16, true);
  if (
    diskNumber === ZIP64_SENTINEL_U16 ||
    cdDisk === ZIP64_SENTINEL_U16 ||
    cdSize === ZIP64_SENTINEL_U32 ||
    cdOffset === ZIP64_SENTINEL_U32
  ) {
    return bytes;
  }

  const actualCdOffset = eocdOffset - cdSize;
  const delta = actualCdOffset - cdOffset;
  if (
    actualCdOffset < 0 ||
    actualCdOffset + 4 > eocdOffset ||
    delta <= 0 ||
    delta + 4 > actualCdOffset
  ) {
    return bytes;
  }
  if (
    cdOffset + 4 <= eocdOffset &&
    view.getUint32(cdOffset, true) === ZIP_CD_HEADER_SIG
  ) {
    return bytes;
  }
  if (view.getUint32(actualCdOffset, true) !== ZIP_CD_HEADER_SIG) {
    return bytes;
  }
  if (view.getUint32(delta, true) !== ZIP_LOCAL_HEADER_SIG) {
    return bytes;
  }
  return bytes.subarray(delta);
}

/**
 * Decompresses a snapshot of the caller's bytes in memory, validates OPC entry points,
 * rejects ISO/IEC 29500 Strict OOXML with structured diagnostics, and loads `presentation.xml`.
 */
export function openPptxPackage(
  input: Uint8Array,
  signal?: AbortSignal,
): PptxPackage {
  if (signal?.aborted) throw signal.reason;
  if (!(input instanceof Uint8Array)) {
    throw archiveError(new TypeError("PPTX input must be a Uint8Array"));
  }
  const snapshot = new Uint8Array(input);
  const archiveSlice = slicePrefixedZipArchive(snapshot);
  let entries: Record<string, Uint8Array>;
  try {
    // A worker would inherit Node flags such as --input-type=module from the caller.
    entries = unzipSync(archiveSlice);
  } catch (error) {
    if (
      error instanceof Error &&
      error.constructor === Error &&
      "code" in error &&
      typeof error.code === "number" &&
      (archiveFormatMessages.get(error.code) === error.message ||
        (error.code === FlateErrorCode.UnknownCompressionMethod &&
          /^unknown compression type \d+$/u.test(error.message)))
    ) {
      throw archiveError(error);
    }
    throw error;
  }
  if (signal?.aborted) throw signal.reason;
  return openPackageEntries(entries);
}

function readContentTypes(bytes: Uint8Array | undefined) {
  const overrides = new Map<string, string>();
  const defaults = new Map<string, string>();
  if (bytes !== undefined) {
    try {
      const root = parseXmlPart("[Content_Types].xml", strFromU8(bytes));
      for (const item of Array.from(
        root.getElementsByTagNameNS(CONTENT_TYPES_NS, "Override"),
      )) {
        const part = item.getAttribute("PartName");
        const contentType = item.getAttribute("ContentType");
        if (part?.startsWith("/") && contentType)
          overrides.set(part.slice(1), contentType);
      }
      for (const item of Array.from(
        root.getElementsByTagNameNS(CONTENT_TYPES_NS, "Default"),
      )) {
        const extension = item.getAttribute("Extension");
        const contentType = item.getAttribute("ContentType");
        if (extension && contentType)
          defaults.set(extension.toLowerCase(), contentType);
      }
    } catch (error) {
      if (!(error instanceof MalformedXmlPartError)) throw error;
    }
  }
  return { overrides, defaults };
}

function openPackageEntries(
  rawEntries: Readonly<Record<string, Uint8Array>>,
): PptxPackage {
  // Detach every entry from any shared buffer slice immediately so callers may mutate or zero input.
  const entries = new Map<string, Uint8Array>();
  for (const [name, bytes] of Object.entries(rawEntries)) {
    entries.set(name.replace(/^\/+/u, ""), new Uint8Array(bytes));
  }

  const rootRelsPath = "_rels/.rels";
  const rootRelsBytes = entries.get(rootRelsPath);
  if (rootRelsBytes === undefined) {
    throw new ImportError(
      {
        code: "missing-entry",
        category: "corrupt-input",
        disposition: "aborted",
        location: { part: rootRelsPath },
        expectedRelationshipType: REL_OFFICE_DOCUMENT,
      },
      "Missing package entry relationships (_rels/.rels)",
    );
  }

  let rootRels: readonly ParsedRelationshipEntry[];
  try {
    rootRels = parseRelationshipsXml(
      rootRelsPath,
      strFromU8(rootRelsBytes),
    ).entries;
  } catch (error) {
    throw new ImportError(
      {
        code: "malformed-xml",
        category: "corrupt-input",
        disposition: "aborted",
        location: { part: rootRelsPath },
        ...(error instanceof Error ? { detail: error.message } : {}),
      },
      `Malformed XML in ${rootRelsPath}`,
    );
  }

  const strictFromRels = detectStrictBaselineIssue(rootRelsPath, rootRels);
  if (strictFromRels !== undefined) {
    throw strictFromRels;
  }

  const officeDocRel = rootRels.find(
    (entry) => entry.Type === REL_OFFICE_DOCUMENT,
  );
  if (officeDocRel === undefined) {
    throw new ImportError(
      {
        code: "missing-entry",
        category: "corrupt-input",
        disposition: "aborted",
        location: { part: rootRelsPath },
        expectedRelationshipType: REL_OFFICE_DOCUMENT,
      },
      "Missing Transitional officeDocument relationship in _rels/.rels",
    );
  }

  const presentationPath =
    officeDocRel.TargetMode === "External"
      ? undefined
      : resolvePartPath("", officeDocRel.Target);
  if (presentationPath === undefined) {
    throw new ImportError(
      {
        code: "broken-entry-relationship",
        category: "corrupt-input",
        disposition: "aborted",
        location: { part: rootRelsPath, xpath: officeDocRel.xpath },
        relationshipId: officeDocRel.Id,
        target: officeDocRel.Target,
      },
      `Invalid officeDocument relationship target ${officeDocRel.Target}`,
    );
  }

  const presentationBytes = entries.get(presentationPath);
  if (presentationBytes === undefined) {
    throw new ImportError(
      {
        code: "broken-entry-relationship",
        category: "corrupt-input",
        disposition: "aborted",
        location: { part: rootRelsPath, xpath: officeDocRel.xpath },
        relationshipId: officeDocRel.Id,
        target: presentationPath,
      },
      `Missing presentation part ${presentationPath} referenced by ${officeDocRel.Id}`,
    );
  }

  let presElement: ReturnType<typeof parseXmlPart>;
  try {
    presElement = parseXmlPart(presentationPath, strFromU8(presentationBytes));
  } catch (error) {
    throw new ImportError(
      {
        code: "malformed-xml",
        category: "corrupt-input",
        disposition: "aborted",
        location: { part: presentationPath },
        ...(error instanceof Error ? { detail: error.message } : {}),
      },
      `Malformed XML in ${presentationPath}`,
    );
  }

  const presNs = presElement.namespaceURI ?? "";
  const presLocal = presElement.localName ?? presElement.tagName;
  if (presNs.startsWith(STRICT_NS_PREFIX)) {
    throw new ImportError(
      {
        code: "unsupported-format-baseline",
        category: "unsupported",
        disposition: "aborted",
        baseline: "ISO/IEC 29500 Strict",
        detectedNamespace: presNs,
        location: { part: presentationPath, xpath: `/${presLocal}` },
      },
      `Unsupported ISO/IEC 29500 Strict presentation namespace ${presNs}`,
    );
  }
  if (presNs !== P_NS || presLocal !== "presentation") {
    throw new ImportError(
      {
        code: "invalid-presentation-root",
        category: "corrupt-input",
        disposition: "aborted",
        location: { part: presentationPath, xpath: `/${presLocal}` },
        namespaceUri: presNs,
        localName: presLocal,
      },
      `Expected Transitional PresentationML root element, got ${presNs}:${presLocal}`,
    );
  }

  const presentationRoot = XmlElementCursor.createRoot(
    presElement,
    presentationPath,
    "/p:presentation",
  );

  const readRelationships = (partPath: string) => {
    const relsPart = relsPathFor(partPath);
    const bytes = entries.get(relsPart);
    if (bytes === undefined) {
      return { entries: [], diagnostics: [] };
    }
    try {
      return parseRelationshipsXml(relsPart, strFromU8(bytes));
    } catch {
      return {
        entries: [],
        diagnostics: [
          {
            code: "corrupt-part" as const,
            category: "corrupt-input" as const,
            disposition: "omitted" as const,
            location: { part: relsPart },
          },
        ],
      };
    }
  };

  const presRels = readRelationships(presentationPath);
  let contentTypes: ReturnType<typeof readContentTypes> | undefined;

  return {
    presentationPath,
    presentationRoot,
    presentationRels: presRels.entries,
    relDiagnostics: presRels.diagnostics,
    hasPart(partPath: string): boolean {
      return entries.has(partPath);
    },
    readContentType(partPath: string): string | undefined {
      contentTypes ??= readContentTypes(entries.get("[Content_Types].xml"));
      const extension = posixExtname(partPath).slice(1).toLowerCase();
      return (
        contentTypes.overrides.get(partPath) ??
        contentTypes.defaults.get(extension)
      );
    },
    readTextPart(partPath: string): string | undefined {
      const bytes = entries.get(partPath);
      return bytes === undefined ? undefined : strFromU8(bytes);
    },
    readDetachedBytes(partPath: string): Uint8Array | undefined {
      const bytes = entries.get(partPath);
      return bytes === undefined ? undefined : new Uint8Array(bytes);
    },
    readRelationships,
  };
}
