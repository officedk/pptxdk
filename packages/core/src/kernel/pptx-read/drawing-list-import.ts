import { z } from "zod";

import {
  maximumParagraphIndentEmu,
  placeholderLevelStyleSchema,
  type PlaceholderLevelStyle,
} from "#/kernel/placeholders.ts";

import type { ImportDiagnostic, ImportLocation } from "./diagnostics.ts";
import { A_NS, emuToPx } from "./namespaces.ts";
import {
  cascadeOoxmlTextDecoration,
  type OoxmlTextDecoration,
  normalizeBulletCharacter,
  ooxmlAutoNumStartAtSchema,
  ooxmlBoolSchema,
  ooxmlIntSchema,
  ooxmlLineSpacingPercentSchema,
  ooxmlLineSpacingPointsSchema,
  ooxmlListLevelSchema,
  ooxmlNonNegativeIntSchema,
  ooxmlParagraphSpacingPointsSchema,
  ooxmlWritableExtentEmuSchema,
  ooxmlWritableInt32CoordEmuSchema,
} from "./xml-fragments.ts";
import { XmlElementCursor } from "./xml-reader.ts";

const alignments = {
  l: "left",
  ctr: "center",
  r: "right",
  just: "justify",
} as const;

export type DrawingParagraphProperties = {
  readonly style: PlaceholderLevelStyle;
  readonly decoration?: OoxmlTextDecoration;
  readonly level?: number;
  readonly buNone?: boolean;
  readonly spacingAfterPercent?: {
    readonly val: number;
    readonly xpath: string;
  };
};

function readAttribute<T>(
  cursor: XmlElementCursor,
  name: string,
  schema: z.ZodType<T>,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
  required = false,
): T | undefined {
  const raw = cursor.attr(name);
  if (raw === undefined && !required) return undefined;
  const parsed = schema.safeParse(raw);
  if (parsed.success) return parsed.data;
  diagnostics.push({
    code: "invalid-xml-value",
    category: "corrupt-input",
    disposition: "omitted",
    location: { ...location, xpath: `${cursor.xpath}/@${name}` },
    attributeOrElement: `@${name}`,
    rawValue: raw ?? "",
  });
  return undefined;
}

/** Reads the paragraph geometry shared by chart text and regular DrawingML text. */
export function readDrawingParagraphLayout(
  pPr: XmlElementCursor,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
): Pick<PlaceholderLevelStyle, "align" | "lineHeight" | "spacingAfter"> {
  const alignValue = readAttribute(
    pPr,
    "algn",
    z.enum(["l", "ctr", "r", "just"]),
    location,
    diagnostics,
  );
  const align = alignValue === undefined ? undefined : alignments[alignValue];
  const line = pPr.child(A_NS, "lnSpc");
  const linePoints = line?.child(A_NS, "spcPts");
  const linePercent = line?.child(A_NS, "spcPct");
  let lineHeight: PlaceholderLevelStyle["lineHeight"];
  if (linePoints !== undefined) {
    const points = readAttribute(
      linePoints,
      "val",
      ooxmlLineSpacingPointsSchema,
      location,
      diagnostics,
      true,
    );
    if (points !== undefined) lineHeight = `${points / 100}pt`;
  } else if (linePercent !== undefined) {
    const percent = readAttribute(
      linePercent,
      "val",
      ooxmlLineSpacingPercentSchema,
      location,
      diagnostics,
      true,
    );
    if (percent !== undefined) lineHeight = `${percent / 1000}%`;
  }

  const after = pPr.child(A_NS, "spcAft");
  const afterPoints = after?.child(A_NS, "spcPts");
  const pointsAfter =
    afterPoints === undefined
      ? undefined
      : readAttribute(
          afterPoints,
          "val",
          ooxmlParagraphSpacingPointsSchema,
          location,
          diagnostics,
          true,
        );
  return {
    ...(align === undefined ? {} : { align }),
    ...(lineHeight === undefined ? {} : { lineHeight }),
    ...(pointsAfter === undefined ? {} : { spacingAfter: pointsAfter / 75 }),
  };
}

export function readDrawingParagraphProperties(
  pPr: XmlElementCursor,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
  readRun: (
    cursor: XmlElementCursor,
  ) => Pick<DrawingParagraphProperties, "style" | "decoration">,
  options?: { readonly placeholder?: boolean; readonly listStyle?: boolean },
): DrawingParagraphProperties {
  const attr = <T>(name: string, schema: z.ZodType<T>): T | undefined =>
    readAttribute(pPr, name, schema, location, diagnostics);
  const layout = readDrawingParagraphLayout(pPr, location, diagnostics);
  const level = attr("lvl", ooxmlListLevelSchema);
  const marginEmu = attr(
    "marL",
    ooxmlWritableExtentEmuSchema.refine(
      (value) => value <= maximumParagraphIndentEmu,
    ),
  );
  const indentEmu = attr(
    "indent",
    ooxmlWritableInt32CoordEmuSchema.refine(
      (value) => Math.abs(value) <= maximumParagraphIndentEmu,
    ),
  );
  if (options?.listStyle && !options.placeholder) {
    const reportUnsupported = (name: string): void => {
      diagnostics.push({
        code: "unsupported-mechanism",
        category: "unsupported",
        disposition: "omitted",
        location: { ...location, xpath: `${pPr.xpath}/@${name}` },
        namespaceUri: A_NS,
        localName: name,
        mechanismHint: "list-style",
      });
    };
    for (const [name, defaultValue] of [
      ["rtl", false],
      ["eaLnBrk", true],
      ["latinLnBrk", true],
      ["hangingPunct", false],
    ] as const) {
      const value = attr(name, ooxmlBoolSchema);
      if (value !== undefined && value !== defaultValue)
        reportUnsupported(name);
    }
    const fontAlignment = attr(
      "fontAlgn",
      z.enum(["auto", "t", "ctr", "base", "b"]),
    );
    if (fontAlignment !== undefined && fontAlignment !== "base")
      reportUnsupported("fontAlgn");
    // ST_Coordinate32 includes signed EMUs and universal measures.
    const tabSize = attr(
      "defTabSz",
      z.union([
        ooxmlIntSchema.refine(
          (value) => value >= -2_147_483_648 && value <= 2_147_483_647,
        ),
        z.string().regex(/^-?[0-9]+(?:\.[0-9]+)?(?:mm|cm|in|pt|pc|pi)$/u),
      ]),
    );
    if (tabSize !== undefined) reportUnsupported("defTabSz");
  } else {
    attr("rtl", ooxmlBoolSchema);
    pPr.attrsObject([
      "fontAlgn",
      "eaLnBrk",
      "latinLnBrk",
      "hangingPunct",
      "defTabSz",
    ]);
  }

  const spacingBeforeNode = pPr.child(A_NS, "spcBef");
  const beforePoints = spacingBeforeNode?.child(A_NS, "spcPts");
  if (!options?.listStyle || options.placeholder)
    spacingBeforeNode?.child(A_NS, "spcPct")?.consumeAttr("val");
  const before =
    beforePoints === undefined
      ? undefined
      : readAttribute(
          beforePoints,
          "val",
          ooxmlParagraphSpacingPointsSchema,
          location,
          diagnostics,
          true,
        );
  if (
    beforePoints !== undefined &&
    options?.listStyle &&
    !options.placeholder
  ) {
    diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      location: { ...location, xpath: spacingBeforeNode!.xpath },
      namespaceUri: A_NS,
      localName: "spcBef",
      mechanismHint: "paragraph-spacing-before",
    });
  }

  const afterPercent = pPr.child(A_NS, "spcAft")?.child(A_NS, "spcPct");
  const percentAfter =
    afterPercent === undefined
      ? undefined
      : readAttribute(
          afterPercent,
          "val",
          ooxmlNonNegativeIntSchema,
          location,
          diagnostics,
          true,
        );

  const buNone = pPr.child(A_NS, "buNone") !== undefined;
  pPr
    .child(A_NS, "buFont")
    ?.attrsObject(["typeface", "pitchFamily", "charset", "panose"]);
  const buChar = pPr.child(A_NS, "buChar");
  const buAutoNum = pPr.child(A_NS, "buAutoNum");
  let list: PlaceholderLevelStyle["list"];
  if (buChar !== undefined) {
    const raw = buChar.attr("char");
    const normalized = normalizeBulletCharacter(raw);
    if (normalized.recovered) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "recovered",
        location: { ...location, xpath: buChar.xpath },
        attributeOrElement: "a:buChar/@char",
        rawValue: raw ?? "",
      });
    }
    list = { type: "bullet", character: normalized.character };
  } else if (buAutoNum !== undefined) {
    const type = readAttribute(
      buAutoNum,
      "type",
      z.string().min(1),
      location,
      diagnostics,
      !options?.placeholder,
    );
    const startAt = readAttribute(
      buAutoNum,
      "startAt",
      ooxmlAutoNumStartAtSchema,
      location,
      diagnostics,
    );
    if (type !== undefined || options?.placeholder) {
      if (
        type !== undefined &&
        type !== "arabicPeriod" &&
        !options?.placeholder
      ) {
        diagnostics.push({
          code: "unsupported-mechanism",
          category: "unsupported",
          disposition: "omitted",
          location: { ...location, xpath: buAutoNum.xpath },
          namespaceUri: A_NS,
          localName: "buAutoNum",
          mechanismHint: type,
        });
      }
      list = {
        type: "number",
        style: "arabicPeriod",
        ...(startAt === undefined ? {} : { startAt }),
      };
    }
  }

  const defRPr = pPr.child(A_NS, "defRPr");
  const run = defRPr === undefined ? undefined : readRun(defRPr);
  const style: PlaceholderLevelStyle = {
    ...run?.style,
    ...layout,
    ...(before === undefined || !options?.placeholder
      ? {}
      : { spacingBefore: before / 75 }),
    ...(marginEmu === undefined ? {} : { marginLeft: emuToPx(marginEmu) }),
    ...(indentEmu === undefined ? {} : { indent: emuToPx(indentEmu) }),
    ...(list === undefined ? {} : { list }),
  };
  const valid = placeholderLevelStyleSchema.safeParse(style);
  const sanitized = valid.success
    ? valid.data
    : Object.fromEntries(
        Object.entries(style).filter(
          ([key, value]) =>
            placeholderLevelStyleSchema.safeParse({ [key]: value }).success,
        ),
      );
  return {
    style: sanitized,
    ...(run?.decoration === undefined ? {} : { decoration: run.decoration }),
    ...(level === undefined ? {} : { level }),
    ...(buNone ? { buNone } : {}),
    ...(layout.spacingAfter === undefined &&
    afterPercent !== undefined &&
    percentAfter !== undefined
      ? {
          spacingAfterPercent: { val: percentAfter, xpath: afterPercent.xpath },
        }
      : {}),
  };
}

/** Reads defaults and level-specific properties with scoped diagnostics for unsupported list XML. */
export function readDrawingListStyles(
  container: XmlElementCursor | undefined,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
  readRun: (
    cursor: XmlElementCursor,
  ) => Pick<DrawingParagraphProperties, "style" | "decoration">,
  placeholder = false,
): readonly DrawingParagraphProperties[] | undefined {
  if (container === undefined) return undefined;
  const list = XmlElementCursor.createRoot(
    container.element,
    container.part,
    container.xpath,
  );
  const read = (name: string): DrawingParagraphProperties | undefined => {
    const properties = list.child(A_NS, name);
    return properties === undefined
      ? undefined
      : readDrawingParagraphProperties(
          properties,
          location,
          diagnostics,
          readRun,
          { placeholder, listStyle: true },
        );
  };
  const defaults = read("defPPr");
  const levels = Array.from({ length: 9 }, (_, level) =>
    cascadeDrawingParagraphProperties(
      defaults,
      read(`lvl${level + 1}pPr`),
      level,
    ),
  );
  container.suppressUnconsumed();
  for (const item of list.collectUnconsumed()) {
    diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      location: { ...location, ...item.location },
      namespaceUri: item.namespaceUri,
      localName: item.localName,
      mechanismHint: "list-style",
    });
  }
  return levels.some(
    (level) =>
      level.decoration !== undefined ||
      Object.keys(level.style).length > 0 ||
      level.buNone ||
      level.spacingAfterPercent !== undefined,
  )
    ? levels
    : undefined;
}

/** Applies a paragraph property layer, including explicit clearing of an inherited list. */
export function cascadeDrawingParagraphProperties(
  base: DrawingParagraphProperties | undefined,
  local: DrawingParagraphProperties | undefined,
  level: number,
): DrawingParagraphProperties {
  const {
    list: _baseList,
    spacingAfter: _baseSpacing,
    ...baseStyle
  } = base?.style ?? {};
  const {
    list: _localList,
    spacingAfter: _localSpacing,
    ...localStyle
  } = local?.style ?? {};
  const list = local?.buNone
    ? undefined
    : (local?.style.list ?? base?.style.list);
  const buNone =
    local?.buNone ??
    (local?.style.list === undefined ? base?.buNone : undefined);
  const spacing =
    local?.style.spacingAfter !== undefined ||
    local?.spacingAfterPercent !== undefined
      ? local
      : base;
  const spacingAfter = spacing?.style.spacingAfter;
  const spacingAfterPercent = spacing?.spacingAfterPercent;
  return {
    style: {
      ...baseStyle,
      ...localStyle,
      ...(list === undefined
        ? {}
        : { list: { ...list, ...(level === 0 ? {} : { level }) } }),
      ...(spacingAfter === undefined ? {} : { spacingAfter }),
    },
    ...(base?.decoration === undefined && local?.decoration === undefined
      ? {}
      : {
          decoration: cascadeOoxmlTextDecoration(
            base?.decoration,
            local?.decoration,
          ),
        }),
    ...(buNone ? { buNone } : {}),
    ...(spacingAfterPercent === undefined ? {} : { spacingAfterPercent }),
  };
}
