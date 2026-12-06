import { z } from "zod";

import { footerPlaceholderStyleSchema } from "#/kernel/author-schemas.ts";
import {
  dateTimeFormatSchema,
  type DateTimeFormat,
} from "#/kernel/date-time-format.ts";
import {
  createSlideLayoutNode,
  createSlideMasterNode,
  type CommonNode,
  type DeckContainer,
  type SlideLayoutContainer,
} from "#/kernel/document.ts";
import {
  allocatePlaceholderAuthorKeys,
  geometrySchema,
  layoutPlaceholderSpecSchema,
  masterPlaceholderRoleSchema,
  masterTextStyleCategoryForRole,
  matchLayoutPlaceholderKey,
  matchMasterPlaceholderSpec,
  masterPlaceholderSpecSchema,
  masterTextStylesSchema,
  placeholderLevelStyleSchema,
  placeholderOrientSchema,
  placeholderSizeSchema,
  placeholderStyleSchema,
  schemeColorNameSchema,
  slideLayoutTypeSchema,
  dateTimeFooterPlaceholderSpecSchema,
  type ColorMap,
  type FooterPlaceholders,
  type ColorMapOverride,
  type ColorValue,
  type ContentPlaceholderRole,
  type Geometry,
  type HeaderFooter,
  type LayoutPlaceholderSpec,
  type MasterPlaceholderMap,
  type MasterPlaceholderSpec,
  type MasterTextStyles,
  type NativeColorSlot,
  type PlaceholderLevelStyle,
  type PlaceholderListStyles,
  type PlaceholderMap,
  type PlaceholderStyle,
  type SchemeColorName,
  type SlideLayoutCoreProps,
  type SlideMasterCoreProps,
  type Theme,
  type ThemeColor,
} from "#/kernel/index.ts";
import { readAlternateContent } from "#/kernel/pptx-read/alternate-content.ts";
import type {
  ImportDiagnostic,
  ImportLocation,
} from "#/kernel/pptx-read/diagnostics.ts";
import {
  cascadeDrawingParagraphProperties,
  readDrawingListStyles,
  readDrawingParagraphProperties,
  type DrawingParagraphProperties,
} from "#/kernel/pptx-read/drawing-list-import.ts";
import { readRunFontSlots } from "#/kernel/pptx-read/fonts.ts";
import type {
  DeferredSlideLink,
  OmittedSlideObjectInfo,
  PlaceholderVisualReader,
  PlaceholderTextLevelReader,
  PlaceholderTextLevels,
  ScopeConnectorResolutionContext,
  ShapeTreeImportContext,
  ShapeTreeImportHandler,
  SlideImportHandler,
} from "#/kernel/pptx-read/mechanism.ts";
import {
  inferModernMediaKind,
  mediaPictureKind,
  type MediaKind,
} from "#/kernel/pptx-read/media.ts";
import {
  A_NS,
  P_NS,
  REL_SLIDE_LAYOUT,
  REL_SLIDE_MASTER,
  REL_THEME,
  R_NS,
  XML_NS,
  emuToPx,
} from "#/kernel/pptx-read/namespaces.ts";
import {
  resolvePartPath,
  type ParsedRelationshipEntry,
  type PptxPackage,
} from "#/kernel/pptx-read/opc.ts";
import {
  inspectUnsupportedGraphicFrame,
  peekShapeTreeObjectIdentity,
  type RelationshipIndex,
} from "#/kernel/pptx-read/resources.ts";
import {
  allocateScopedAuthorId,
  appendUnconsumedDiagnostics,
  consumeIdentityShapeTreeBoilerplate,
} from "#/kernel/pptx-read/shape-tree.ts";
import {
  isNonDefaultColorMap,
  readColorMapElement,
  readColorMapOverride,
  readPartThemeOverride,
  readThemePart,
} from "#/kernel/pptx-read/themes.ts";
import {
  readPlaceholderSpPrVisuals,
  readRunFillAndStroke,
} from "#/kernel/pptx-read/visual.ts";
import {
  cascadeOoxmlTextDecoration,
  projectOoxmlTextDecoration,
  reportOoxmlTextDecorationLoss,
  hexRgb6Schema,
  ooxmlBoolSchema,
  ooxmlIntSchema,
  ooxmlNonNegativeIntSchema,
  ooxmlPlaceholderRoleSchema,
  ooxmlWritableExtentEmuSchema,
  readOoxmlBoxInsets,
  readOoxmlRunAttrStyles,
} from "#/kernel/pptx-read/xml-fragments.ts";
import {
  XmlElementCursor,
  parseXmlPart,
} from "#/kernel/pptx-read/xml-reader.ts";

const minimumMasterLayoutId = 2_147_483_648;
const maximumMasterLayoutId = 4_294_967_295;

const slideMasterAttrsSchema = z.object({
  preserve: ooxmlBoolSchema.optional(),
});

const slideLayoutAttrsSchema = z.object({
  type: slideLayoutTypeSchema.optional(),
  preserve: ooxmlBoolSchema.optional(),
  matchingName: z.string().optional(),
  userDrawn: ooxmlBoolSchema.optional(),
  showMasterSp: ooxmlBoolSchema.optional(),
  showMasterPhAnim: ooxmlBoolSchema.optional(),
});

const headerFooterAttrsSchema = z.object({
  sldNum: ooxmlBoolSchema.optional(),
  hdr: ooxmlBoolSchema.optional(),
  ftr: ooxmlBoolSchema.optional(),
  dt: ooxmlBoolSchema.optional(),
});

function readHeaderFooterElement(
  parentCursor: XmlElementCursor,
  partPath: string,
  diagnostics: ImportDiagnostic[],
): HeaderFooter | undefined {
  const hf = parentCursor.child(P_NS, "hf");
  if (hf === undefined) return undefined;
  const raw = hf.attrsObject(["sldNum", "hdr", "ftr", "dt"]);
  const parsed = headerFooterAttrsSchema.safeParse(raw);
  if (!parsed.success) {
    diagnostics.push({
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part: partPath, xpath: hf.xpath },
      attributeOrElement: "p:hf",
      rawValue: JSON.stringify(raw),
    });
    return undefined;
  }
  const result: HeaderFooter = {
    ...(parsed.data.dt === undefined ? {} : { dateTime: parsed.data.dt }),
    ...(parsed.data.ftr === undefined ? {} : { footer: parsed.data.ftr }),
    ...(parsed.data.hdr === undefined ? {} : { header: parsed.data.hdr }),
    ...(parsed.data.sldNum === undefined
      ? {}
      : { slideNumber: parsed.data.sldNum }),
  };
  return Object.keys(result).length === 0 ? {} : result;
}

const defaultColorMap: Readonly<Record<string, NativeColorSlot>> = {
  bg1: "lt1",
  tx1: "dk1",
  bg2: "lt2",
  tx2: "dk2",
  accent1: "accent1",
  accent2: "accent2",
  accent3: "accent3",
  accent4: "accent4",
  accent5: "accent5",
  accent6: "accent6",
  hlink: "hlink",
  folHlink: "folHlink",
};

function readColorModifierVal(
  colorCursor: XmlElementCursor,
  localName: "alpha" | "lumMod" | "lumOff" | "tint",
): number | undefined {
  const mod = colorCursor.child(A_NS, localName);
  if (mod === undefined) return undefined;
  const parsed = ooxmlNonNegativeIntSchema.safeParse(mod.attr("val"));
  return parsed.success ? Math.min(1, parsed.data / 100_000) : undefined;
}

function readStyleColor(
  containerCursor: XmlElementCursor,
  _clrMap?: Readonly<Record<string, NativeColorSlot>>,
): ColorValue | undefined {
  const srgb = containerCursor.child(A_NS, "srgbClr");
  const scheme =
    srgb === undefined ? containerCursor.child(A_NS, "schemeClr") : undefined;
  const colorCursor = srgb ?? scheme;
  if (colorCursor === undefined) return undefined;

  let baseColor: ThemeColor | undefined;
  if (srgb !== undefined) {
    const parsed = hexRgb6Schema.safeParse(srgb.attr("val"));
    if (!parsed.success) return undefined;
    baseColor = `#${parsed.data.toUpperCase()}`;
  } else if (scheme !== undefined) {
    const parsedScheme = schemeColorNameSchema.safeParse(scheme.attr("val"));
    const slot: SchemeColorName | undefined = parsedScheme.success
      ? parsedScheme.data
      : undefined;
    if (slot === undefined) return undefined;
    const rawLumMod = readColorModifierVal(colorCursor, "lumMod");
    const rawLumOff = readColorModifierVal(colorCursor, "lumOff");
    const tint = readColorModifierVal(colorCursor, "tint");
    const lumMod =
      rawLumMod ??
      (rawLumOff === undefined && tint !== undefined ? tint : undefined);
    const lumOff =
      rawLumOff ??
      (rawLumMod === undefined && tint !== undefined ? 1 - tint : undefined);
    baseColor =
      lumMod !== undefined
        ? {
            slot,
            lumMod,
            ...(lumOff === undefined ? {} : { lumOff }),
          }
        : slot;
  }
  if (baseColor === undefined) return undefined;
  const alpha = readColorModifierVal(colorCursor, "alpha");
  return alpha !== undefined ? { color: baseColor, alpha } : baseColor;
}

function readDefRPr(
  rPr: XmlElementCursor,
  clrMap: Readonly<Record<string, NativeColorSlot>>,
  partPath: string,
  diagnostics: ImportDiagnostic[],
): DrawingParagraphProperties {
  const attrStyles = readOoxmlRunAttrStyles({
    rPrCursor: rPr,
    location: { part: partPath },
    diagnostics,
    allowBaseline: false,
    diagnoseUnsupportedEnums: false,
  });

  const { color, textStroke } = readRunFillAndStroke(
    rPr,
    { part: partPath },
    diagnostics,
    (solidFill) => readStyleColor(solidFill, clrMap),
  );
  rPr.ignoreEmptyChild(A_NS, "noFill");

  let textShadow: PlaceholderLevelStyle["textShadow"];
  const effectLst = rPr.child(A_NS, "effectLst");
  if (effectLst !== undefined) {
    const outerShdw = effectLst.child(A_NS, "outerShdw");
    if (outerShdw !== undefined) {
      const shdwAttrs = outerShdw.attrsObject([
        "blurRad",
        "dist",
        "dir",
        "algn",
        "rotWithShape",
      ]);
      const blurParsed =
        shdwAttrs["blurRad"] === undefined
          ? undefined
          : ooxmlWritableExtentEmuSchema.safeParse(shdwAttrs["blurRad"]);
      const distParsed =
        shdwAttrs["dist"] === undefined
          ? undefined
          : ooxmlWritableExtentEmuSchema.safeParse(shdwAttrs["dist"]);
      const dirParsed =
        shdwAttrs["dir"] === undefined
          ? undefined
          : ooxmlIntSchema.safeParse(shdwAttrs["dir"]);
      if (
        (blurParsed !== undefined && !blurParsed.success) ||
        (distParsed !== undefined && !distParsed.success) ||
        (dirParsed !== undefined && !dirParsed.success)
      ) {
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "omitted",
          location: { part: partPath, xpath: outerShdw.xpath },
          attributeOrElement: "a:outerShdw",
          rawValue: JSON.stringify(shdwAttrs),
        });
        outerShdw.suppressUnconsumed();
      } else {
        const shdwColor = readStyleColor(outerShdw, clrMap);
        textShadow = {
          ...(shdwColor === undefined ? {} : { color: shdwColor }),
          blur: blurParsed?.success ? emuToPx(blurParsed.data) : 0,
          distance: distParsed?.success ? emuToPx(distParsed.data) : 0,
          angle: dirParsed?.success ? dirParsed.data / 60_000 : 0,
        };
      }
    } else if (effectLst.element.children.length === 0) {
      textShadow = "none";
    }
  }

  const { fontFamily, eastAsianFontFamily } = readRunFontSlots(rPr);
  return {
    ...(attrStyles.decoration === undefined
      ? {}
      : { decoration: attrStyles.decoration }),
    style: {
      ...(fontFamily === undefined ? {} : { fontFamily }),
      ...(eastAsianFontFamily === undefined ? {} : { eastAsianFontFamily }),
      ...(attrStyles.fontSize === undefined
        ? {}
        : { fontSize: attrStyles.fontSize }),
      ...(attrStyles.fontWeight === undefined
        ? {}
        : { fontWeight: attrStyles.fontWeight }),
      ...(attrStyles.fontStyle === undefined
        ? {}
        : { fontStyle: attrStyles.fontStyle }),
      ...(color === undefined ? {} : { color }),
      ...(attrStyles.letterSpacing === undefined
        ? {}
        : { letterSpacing: attrStyles.letterSpacing }),
      ...(attrStyles.textTransform === undefined
        ? {}
        : { textTransform: attrStyles.textTransform }),
      ...(textShadow === undefined ? {} : { textShadow }),
      ...(textStroke === undefined ? {} : { textStroke }),
      ...(attrStyles.lang === undefined ? {} : { lang: attrStyles.lang }),
    },
  };
}

function sanitizeObjectBySchema<T extends Record<string, unknown>>(
  candidate: Record<string, unknown>,
  fullSchema: z.ZodType<T>,
  singleFieldValidate: (key: string, value: unknown) => boolean,
): T | undefined {
  const direct = fullSchema.safeParse(candidate);
  if (direct.success) return direct.data;
  const cleaned: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(candidate)) {
    if (value === undefined) continue;
    if (singleFieldValidate(key, value)) {
      cleaned[key] = value;
    }
  }
  const reparsed = fullSchema.safeParse(cleaned);
  return reparsed.success ? reparsed.data : undefined;
}

function readPlaceholderListStyles(
  container: XmlElementCursor | undefined,
  clrMap: Readonly<Record<string, NativeColorSlot>>,
  partPath: string,
  diagnostics: ImportDiagnostic[],
  inherited: PlaceholderTextLevels = [],
): {
  styles?: PlaceholderListStyles;
  nativeLevels: PlaceholderTextLevels;
} {
  const parsed = readDrawingListStyles(
    container,
    { part: partPath },
    diagnostics,
    (cursor) => readDefRPr(cursor, clrMap, partPath, diagnostics),
    true,
  );
  if (parsed === undefined) return { nativeLevels: inherited };
  const levels: Record<number, PlaceholderLevelStyle> = {};
  const nativeLevels = parsed.map((level, index) => {
    const parent = inherited[index];
    const decoration = cascadeOoxmlTextDecoration(
      parent?.decoration,
      level.decoration,
    );
    const style =
      level.decoration === undefined
        ? level.style
        : {
            ...level.style,
            textDecoration: projectOoxmlTextDecoration(decoration),
          };
    if (Object.keys(style).length > 0) levels[index + 1] = style;
    return {
      decoration,
      buNone:
        level.buNone ?? (level.style.list === undefined && parent?.buNone),
    };
  });
  return {
    ...(Object.keys(levels).length === 0 ? {} : { styles: levels }),
    nativeLevels,
  };
}

function readMasterTextStyles(
  txStyles: XmlElementCursor | undefined,
  clrMap: Readonly<Record<string, NativeColorSlot>>,
  partPath: string,
  diagnostics: ImportDiagnostic[],
): { styles?: MasterTextStyles; nativeLevels: PlaceholderTextLevelReader } {
  const read = (category: keyof MasterTextStyles) =>
    readPlaceholderListStyles(
      txStyles?.child(P_NS, category),
      clrMap,
      partPath,
      diagnostics,
    );
  const title = read("titleStyle");
  const body = read("bodyStyle");
  const other = read("otherStyle");
  const titleStyle = title.styles;
  const bodyStyle = body.styles;
  const otherStyle = other.styles;
  const categories = {
    titleStyle: title.nativeLevels,
    bodyStyle: body.nativeLevels,
    otherStyle: other.nativeLevels,
  };
  const nativeLevels: PlaceholderTextLevelReader = (ref) =>
    categories[masterTextStyleCategoryForRole(ref.type)];
  const candidate: MasterTextStyles = {
    ...(titleStyle === undefined ? {} : { titleStyle }),
    ...(bodyStyle === undefined ? {} : { bodyStyle }),
    ...(otherStyle === undefined ? {} : { otherStyle }),
  };
  const parsed = masterTextStylesSchema.safeParse(candidate);
  return {
    nativeLevels,
    ...(parsed.success && Object.keys(candidate).length > 0
      ? { styles: parsed.data }
      : {}),
  };
}

function directPlaceholderChild(el: XmlElementCursor["element"]): boolean {
  for (let child = el.firstChild; child !== null; child = child.nextSibling) {
    if (child.nodeType !== 1) continue;
    const childEl = child as XmlElementCursor["element"];
    if (
      (childEl.namespaceURI ?? "") === P_NS &&
      (childEl.localName ?? childEl.tagName) === "nvSpPr"
    ) {
      for (let nv = childEl.firstChild; nv !== null; nv = nv.nextSibling) {
        if (nv.nodeType !== 1) continue;
        const nvEl = nv as XmlElementCursor["element"];
        if (
          (nvEl.namespaceURI ?? "") === P_NS &&
          (nvEl.localName ?? nvEl.tagName) === "nvPr"
        ) {
          for (let ph = nvEl.firstChild; ph !== null; ph = ph.nextSibling) {
            if (ph.nodeType !== 1) continue;
            const phEl = ph as XmlElementCursor["element"];
            if (
              (phEl.namespaceURI ?? "") === P_NS &&
              (phEl.localName ?? phEl.tagName) === "ph"
            ) {
              return true;
            }
          }
        }
      }
    }
  }
  return false;
}

/**
 * Reads master or layout placeholders. The schema selects the accepted roles and types the returned
 * map, so master reads admit only the 6 desktop-PowerPoint master roles and layout reads carry
 * `LayoutPlaceholderSpec` entries.
 */
function readPlaceholderSpList<
  Spec extends LayoutPlaceholderSpec<ContentPlaceholderRole>,
>(
  spTree: XmlElementCursor | undefined,
  clrMap: Readonly<Record<string, NativeColorSlot>>,
  master: CommonNode | undefined,
  readsFooterPlaceholders: boolean,
  pkg: PptxPackage,
  partPath: string,
  diagnostics: ImportDiagnostic[],
  inheritedTextLevels: PlaceholderTextLevelReader,
  specSchema: z.ZodType<Spec>,
  readPlaceholderVisuals?: PlaceholderVisualReader,
  omittedSpids?: Map<number, OmittedSlideObjectInfo>,
): {
  readonly nativeLevels: PlaceholderTextLevelReader;
  readonly placeholders?: Readonly<Record<string, Spec>>;
  readonly footerPlaceholders?: FooterPlaceholders;
  readonly placeholderKeyBySpid: ReadonlyMap<number, string>;
} {
  const placeholderKeyBySpid = new Map<number, string>();
  if (spTree === undefined)
    return { placeholderKeyBySpid, nativeLevels: inheritedTextLevels };
  const isMaster = master === undefined;
  const masterProps = master?.props;
  const masterPlaceholders = masterProps?.["placeholders"] as
    | MasterPlaceholderMap
    | undefined;
  const masterDateTime = (
    masterProps?.["footerPlaceholders"] as FooterPlaceholders | undefined
  )?.dateTime;
  const rawSpecs: Spec[] = [];
  let footerPlaceholders: FooterPlaceholders | undefined;
  const textLevelsBySpec = new Map<
    LayoutPlaceholderSpec<ContentPlaceholderRole>,
    PlaceholderTextLevels
  >();
  const rawSpids: (number | undefined)[] = [];
  for (const sp of spTree.matchingChildren(
    (el) =>
      (el.namespaceURI ?? "") === P_NS &&
      (el.localName ?? el.tagName) === "sp" &&
      directPlaceholderChild(el),
  )) {
    const nvSpPr = sp.child(P_NS, "nvSpPr");
    const cNvPr = nvSpPr?.child(P_NS, "cNvPr");
    const rawId = cNvPr?.attr("id");
    const parsedSpid = ooxmlNonNegativeIntSchema.safeParse(rawId);
    const spid =
      parsedSpid.success && parsedSpid.data > 0 ? parsedSpid.data : undefined;
    const rawName = cNvPr?.attr("name");
    const name =
      rawName !== undefined && rawName.trim() !== "" ? rawName : undefined;
    const nvPr = nvSpPr?.child(P_NS, "nvPr");
    const ph = nvPr?.child(P_NS, "ph");
    if (ph === undefined) continue;

    const rawType = ph.attr("type");
    let phType: ContentPlaceholderRole;
    if (isMaster) {
      const masterTypeRes = masterPlaceholderRoleSchema.safeParse(rawType);
      if (!masterTypeRes.success) {
        // Desktop PowerPoint refuses to open slide masters with non-master placeholder roles
        // or an omitted type attribute; omit the invalid slot on import so rebuilds stay openable.
        sp.suppressUnconsumed();
        nvSpPr?.suppressUnconsumed();
        cNvPr?.suppressUnconsumed();
        nvPr?.suppressUnconsumed();
        ph.suppressUnconsumed();
        if (omittedSpids !== undefined && spid !== undefined) {
          omittedSpids.set(spid, {
            ...(name === undefined ? {} : { objectName: name }),
            reason: "corrupt",
          });
        }
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "omitted",
          location: {
            part: partPath,
            xpath: ph.xpath,
            ...(spid === undefined ? {} : { objectId: spid }),
            ...(name === undefined ? {} : { objectName: name }),
          },
          attributeOrElement: "p:ph/@type",
          ...(rawType === undefined ? {} : { rawValue: rawType }),
        });
        continue;
      }
      phType = masterTypeRes.data;
    } else {
      const typeRes = ooxmlPlaceholderRoleSchema.safeParse(rawType);
      // PowerPoint accepts `hdr` on notes/handout masters but rejects it on slide layouts.
      // Recover layout headers as generic objects so rebuilt packages stay openable.
      phType = typeRes.success && typeRes.data !== "hdr" ? typeRes.data : "obj";
      if (rawType === "hdr") {
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "recovered",
          location: { part: partPath, xpath: ph.xpath },
          attributeOrElement: "p:ph/@type",
          rawValue: rawType,
        });
      }
    }
    const backgroundFillDiagnostic = readShapeUseBgFill(sp, undefined);
    if (backgroundFillDiagnostic !== undefined)
      diagnostics.push(backgroundFillDiagnostic);
    const cNvSpPr = nvSpPr?.child(P_NS, "cNvSpPr");
    if (cNvSpPr !== undefined) {
      cNvSpPr.consumeAttr("txBox");
      const spLocks = cNvSpPr.child(A_NS, "spLocks");
      spLocks?.consumeAttr("noGrp");
    }
    const idxParsed = ooxmlNonNegativeIntSchema.safeParse(ph.attr("idx"));
    const idx = idxParsed.success ? idxParsed.data : undefined;
    const sizeParsed = placeholderSizeSchema.safeParse(ph.attr("sz"));
    const orientParsed = placeholderOrientSchema.safeParse(ph.attr("orient"));
    const customPromptParsed = ooxmlBoolSchema.safeParse(
      ph.attr("hasCustomPrompt"),
    );

    let geometry: Geometry | undefined;
    const styleProps: Record<string, unknown> = {};
    const spPr = sp.child(P_NS, "spPr");
    if (spPr !== undefined) {
      const phLocation: ImportLocation = {
        part: partPath,
        xpath: spPr.xpath,
        ...(spid === undefined ? {} : { objectId: spid }),
        ...(name === undefined ? {} : { objectName: name }),
      };
      const importedSpPr = (
        readPlaceholderVisuals ?? readPlaceholderSpPrVisuals
      )({
        spPr,
        pkg,
        location: phLocation,
        diagnostics,
      });
      geometry = importedSpPr.geometry;
      if (importedSpPr.style !== undefined) {
        Object.assign(styleProps, importedSpPr.style);
      }
    }
    let textLevels = inheritedTextLevels({
      type: phType,
      ...(idx === undefined ? {} : { idx }),
    });
    let listStyles: PlaceholderListStyles | undefined;
    let promptText: string | undefined;
    let dateTimeFormat: DateTimeFormat | undefined;
    let dateFieldStyle: Partial<PlaceholderLevelStyle> | undefined;
    const txBody = sp.child(P_NS, "txBody");
    const bodyPr = txBody?.child(A_NS, "bodyPr");
    const bodyAttrs =
      bodyPr?.attrsObject([
        "wrap",
        "rtlCol",
        "lIns",
        "tIns",
        "rIns",
        "bIns",
        "anchor",
        "anchorCtr",
        "numCol",
        "spcCol",
      ]) ?? {};
    const isFooter = phType === "dt" || phType === "ftr" || phType === "sldNum";
    const inheritsFooterInsets =
      isFooter &&
      (matchMasterPlaceholderSpec(masterPlaceholders, phType) !== undefined ||
        (phType === "dt" && masterDateTime !== undefined));
    Object.assign(
      styleProps,
      readOoxmlBoxInsets({
        rawAttrs: bodyAttrs,
        useDrawingDefaults: isMaster || (isFooter && !inheritsFooterInsets),
        preserveZeroInsets: !isMaster,
        attrNames: { left: "lIns", top: "tIns", right: "rIns", bottom: "bIns" },
        elementXpath: bodyPr?.xpath ?? sp.xpath,
        location: {
          part: partPath,
          ...(spid === undefined ? {} : { objectId: spid }),
          ...(name === undefined ? {} : { objectName: name }),
        },
        diagnostics,
      }),
    );
    if (txBody !== undefined) {
      if (bodyPr !== undefined) {
        if (bodyAttrs["wrap"] === "none") styleProps["textWrap"] = "nowrap";
        else if (bodyAttrs["wrap"] === "square")
          styleProps["textWrap"] = "normal";
        if (bodyAttrs["anchor"] === "t") styleProps["verticalAlign"] = "top";
        else if (bodyAttrs["anchor"] === "ctr")
          styleProps["verticalAlign"] = "middle";
        else if (bodyAttrs["anchor"] === "b")
          styleProps["verticalAlign"] = "bottom";
        bodyPr.ignoreEmptyChild(A_NS, "noAutofit");
        bodyPr.ignoreEmptyChild(A_NS, "spAutoFit");
        const normAutofit = bodyPr.child(A_NS, "normAutofit");
        normAutofit?.consumeAttr("fontScale");
        normAutofit?.consumeAttr("lnSpcReduction");
      }

      const lstStyle = txBody.child(A_NS, "lstStyle");
      const list = readPlaceholderListStyles(
        lstStyle,
        clrMap,
        partPath,
        diagnostics,
        textLevels,
      );
      listStyles = list.styles;
      textLevels = list.nativeLevels;

      const promptParagraphs: string[] = [];
      let promptLvl1Fallback: DrawingParagraphProperties | undefined;
      for (const p of txBody.children(A_NS, "p")) {
        const pPr = p.child(A_NS, "pPr");
        const pStyle =
          pPr === undefined
            ? undefined
            : readDrawingParagraphProperties(
                pPr,
                { part: partPath },
                diagnostics,
                (cursor) => readDefRPr(cursor, clrMap, partPath, diagnostics),
                { placeholder: true },
              );
        const promptDecoration = cascadeOoxmlTextDecoration(
          textLevels[pStyle?.level ?? 0]?.decoration,
          pStyle?.decoration,
        );
        const runTexts: string[] = [];
        for (const r of p.children(A_NS, "r")) {
          const rPr = r.child(A_NS, "rPr");
          const rStyle =
            rPr === undefined
              ? undefined
              : readDefRPr(rPr, clrMap, partPath, diagnostics);
          if (
            promptLvl1Fallback === undefined &&
            (pStyle !== undefined || rStyle !== undefined)
          ) {
            promptLvl1Fallback = cascadeDrawingParagraphProperties(
              pStyle,
              rStyle,
              0,
            );
          }
          const t = r.child(A_NS, "t");
          if (t !== undefined) {
            t.consumeAttr("space", XML_NS);
            if (t.textContent.length > 0)
              reportOoxmlTextDecorationLoss(
                cascadeOoxmlTextDecoration(
                  promptDecoration,
                  rStyle?.decoration,
                ),
                { part: partPath, xpath: r.xpath },
                diagnostics,
              );
            runTexts.push(t.textContent);
          }
        }
        for (const fld of p.children(A_NS, "fld")) {
          fld.consumeAttr("id");
          const fieldType = fld.attr("type");
          const format = dateTimeFormatSchema.safeParse(fieldType);
          const isDateField =
            readsFooterPlaceholders &&
            phType === "dt" &&
            format.success &&
            dateTimeFormat === undefined &&
            footerPlaceholders?.dateTime === undefined;
          if (!isDateField && fieldType !== "slidenum") {
            diagnostics.push({
              code: "unsupported-mechanism",
              category: "unsupported",
              disposition: "omitted",
              location: { part: partPath, xpath: fld.xpath },
              namespaceUri: A_NS,
              localName: "fld",
              mechanismHint: `text-field:${fieldType ?? "unknown"}`,
            });
          }
          const rPr = fld.child(A_NS, "rPr");
          const rStyle =
            rPr === undefined
              ? undefined
              : readDefRPr(rPr, clrMap, partPath, diagnostics);
          if (
            promptLvl1Fallback === undefined &&
            (pStyle !== undefined || rStyle !== undefined)
          ) {
            promptLvl1Fallback = cascadeDrawingParagraphProperties(
              pStyle,
              rStyle,
              0,
            );
          }
          if (isDateField || fieldType === "slidenum")
            reportOoxmlTextDecorationLoss(
              cascadeOoxmlTextDecoration(promptDecoration, rStyle?.decoration),
              { part: partPath, xpath: fld.xpath },
              diagnostics,
            );
          if (isDateField) {
            dateTimeFormat = format.data;
            const field = cascadeDrawingParagraphProperties(pStyle, rStyle, 0);
            dateFieldStyle = {
              ...field.style,
              ...(field.decoration === undefined
                ? {}
                : {
                    textDecoration: projectOoxmlTextDecoration(
                      cascadeOoxmlTextDecoration(
                        textLevels[0]?.decoration,
                        field.decoration,
                      ),
                    ),
                  }),
            };
          }
          fld.ignoreEmptyChild(A_NS, "pPr");
          const t = fld.child(A_NS, "t");
          if (t !== undefined) {
            t.consumeAttr("space", XML_NS);
            if (fieldType === "slidenum") runTexts.push(t.textContent);
          }
        }
        const endPara = p.child(A_NS, "endParaRPr");
        if (endPara !== undefined) {
          const endStyle = readDefRPr(endPara, clrMap, partPath, diagnostics);
          if (
            promptLvl1Fallback === undefined &&
            (pStyle !== undefined ||
              Object.keys(endStyle.style).length > 0 ||
              endStyle.decoration !== undefined)
          ) {
            promptLvl1Fallback = cascadeDrawingParagraphProperties(
              pStyle,
              endStyle,
              0,
            );
          }
        }
        if (runTexts.length > 0) promptParagraphs.push(runTexts.join(""));
      }
      if (promptParagraphs.length > 0) {
        promptText = promptParagraphs.join("\n");
      }
      if (listStyles === undefined && promptLvl1Fallback !== undefined) {
        const { style, decoration } = promptLvl1Fallback;
        const effective = cascadeOoxmlTextDecoration(
          textLevels[0]?.decoration,
          decoration,
        );
        const level = sanitizeObjectBySchema<PlaceholderLevelStyle>(
          {
            ...style,
            ...(decoration === undefined
              ? {}
              : { textDecoration: projectOoxmlTextDecoration(effective) }),
          },
          placeholderLevelStyleSchema,
          (key, value) =>
            placeholderLevelStyleSchema.safeParse({ [key]: value }).success,
        );
        if (level !== undefined && Object.keys(level).length > 0) {
          listStyles = { 1: level };
        }
        textLevels = [
          {
            decoration: effective,
            buNone:
              promptLvl1Fallback.buNone ??
              (style.list === undefined && textLevels[0]?.buNone),
          },
          ...textLevels.slice(1),
        ];
      }
    }

    const rawStyle =
      Object.keys(styleProps).length === 0
        ? undefined
        : sanitizeObjectBySchema<PlaceholderStyle>(
            styleProps,
            placeholderStyleSchema,
            (key, value) =>
              placeholderStyleSchema.safeParse({ [key]: value }).success,
          );
    const style =
      rawStyle !== undefined && Object.keys(rawStyle).length > 0
        ? rawStyle
        : undefined;
    if (
      dateTimeFormat !== undefined &&
      footerPlaceholders?.dateTime === undefined
    ) {
      const dateSlot = dateTimeFooterPlaceholderSpecSchema.safeParse({
        format: dateTimeFormat,
        size: sizeParsed.success ? sizeParsed.data : undefined,
        idx,
        style: sanitizeObjectBySchema(
          { ...style, ...listStyles?.[1], ...dateFieldStyle },
          footerPlaceholderStyleSchema,
          (key, value) =>
            footerPlaceholderStyleSchema.safeParse({ [key]: value }).success,
        ),
        // Only slides with a realized footer shape display an imported owner slot.
        visible: false,
      });
      if (dateSlot.success) {
        footerPlaceholders = { dateTime: dateSlot.data };
        continue;
      }
    }
    const candidate: LayoutPlaceholderSpec<ContentPlaceholderRole> = {
      type: phType,
      ...(idx === undefined ? {} : { idx }),
      ...(sizeParsed.success ? { size: sizeParsed.data } : {}),
      ...(orientParsed.success ? { orient: orientParsed.data } : {}),
      ...(customPromptParsed.success && customPromptParsed.data
        ? { hasCustomPrompt: true }
        : {}),
      ...(name === undefined ? {} : { name }),
      ...(geometry !== undefined && geometrySchema.safeParse(geometry).success
        ? { geometry }
        : {}),
      ...(style === undefined ? {} : { style }),
      ...(listStyles === undefined ? {} : { listStyles }),
      ...(promptText === undefined ? {} : { promptText }),
    };
    const validated = specSchema.safeParse(candidate);
    if (validated.success) {
      textLevelsBySpec.set(validated.data, textLevels);
      rawSpecs.push(validated.data);
      rawSpids.push(spid);
      continue;
    }
    diagnostics.push({
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "recovered",
      location: {
        part: partPath,
        xpath: sp.xpath,
        ...(spid === undefined ? {} : { objectId: spid }),
        ...(name === undefined ? {} : { objectName: name }),
      },
      attributeOrElement: "p:sp",
    });
    const sanitizedSpec = sanitizeObjectBySchema<Spec>(
      candidate,
      specSchema,
      (key, value) =>
        specSchema.safeParse({ type: phType, [key]: value }).success,
    );
    if (sanitizedSpec !== undefined) {
      textLevelsBySpec.set(sanitizedSpec, textLevels);
      rawSpecs.push(sanitizedSpec);
      rawSpids.push(spid);
    }
  }
  const footerSlots =
    footerPlaceholders === undefined ? {} : { footerPlaceholders };
  if (rawSpecs.length === 0)
    return {
      placeholderKeyBySpid,
      nativeLevels: inheritedTextLevels,
      ...footerSlots,
    };
  const keys = allocatePlaceholderAuthorKeys(rawSpecs);
  const map: Record<string, Spec> = {};
  for (let i = 0; i < rawSpecs.length; i += 1) {
    const key = keys[i]!;
    map[key] = rawSpecs[i]!;
    const spid = rawSpids[i];
    if (spid !== undefined) {
      placeholderKeyBySpid.set(spid, key);
    }
  }
  return {
    nativeLevels: (ref) => {
      const key = isMaster ? undefined : matchLayoutPlaceholderKey(map, ref);
      const spec = isMaster
        ? matchMasterPlaceholderSpec(
            map as Readonly<Record<string, MasterPlaceholderSpec>>,
            ref.type,
          )
        : key === undefined
          ? undefined
          : map[key];
      return (
        (spec === undefined ? undefined : textLevelsBySpec.get(spec)) ??
        inheritedTextLevels(ref)
      );
    },
    placeholders: Object.freeze(map),
    placeholderKeyBySpid,
    ...footerSlots,
  };
}

/** Allocates a deterministic unique author id within `used`, disambiguating collisions with `-2`, `-3`, ... */
function validateMasterLayoutNumericId(
  rawId: string | undefined,
  part: string,
  xpath: string,
  diagnostics: ImportDiagnostic[],
): void {
  if (rawId === undefined) return;
  const parsed = ooxmlNonNegativeIntSchema.safeParse(rawId);
  if (
    !parsed.success ||
    parsed.data < minimumMasterLayoutId ||
    parsed.data > maximumMasterLayoutId
  ) {
    diagnostics.push({
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "recovered",
      location: { part, xpath: `${xpath}/@id` },
      attributeOrElement: "@id",
      rawValue: rawId,
    });
  }
}

const p14Namespace = "http://schemas.microsoft.com/office/powerpoint/2010/main";
const creationIdExtensionUri = "{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}";

/** Consumes benign PowerPoint `<p:cSld>/<p:extLst>` creationId metadata without altering author models. */
export function consumeCommonSlideCreationId(cSld: XmlElementCursor): void {
  const extLst = cSld.child(P_NS, "extLst");
  if (extLst === undefined) return;
  for (const ext of extLst.children(P_NS, "ext")) {
    if (ext.attr("uri") !== creationIdExtensionUri) continue;
    const creationId = ext.child(p14Namespace, "creationId");
    if (creationId !== undefined) {
      creationId.consumeAttr("val");
    }
  }
}

function stripSlideIndexFromDiagnostics(
  entries: readonly ImportDiagnostic[] | undefined,
): ImportDiagnostic[] {
  if (entries === undefined || entries.length === 0) return [];
  return entries.map((entry) => {
    const { slideIndex: _ignored, ...locationRest } = entry.location;
    return {
      ...entry,
      location: locationRest,
    };
  });
}

const supportedShapeTreeNamespaces = new Set<string>([P_NS, A_NS, R_NS]);

function matchShapeTreeHandler(
  cursor: XmlElementCursor,
  handlers: readonly ShapeTreeImportHandler[],
  groupMember = false,
  mediaKind?: MediaKind | "media",
): ShapeTreeImportHandler | undefined {
  return handlers.find(
    (handler) =>
      cursor.namespaceUri === P_NS &&
      (!groupMember || handler.groupMember !== undefined) &&
      (handler.localName === cursor.localName ||
        handler.alternateLocalNames?.includes(
          cursor.localName as ShapeTreeImportHandler["localName"],
        ) === true) &&
      (groupMember && typeof handler.groupMember === "function"
        ? handler.groupMember(cursor)
        : handler.matches === undefined || handler.matches(cursor, mediaKind)),
  );
}

/** Consumes the background fill flag independently of the editable shape it belongs to. */
function readShapeUseBgFill(
  cursor: XmlElementCursor,
  slideIndex: number | undefined,
): ImportDiagnostic | undefined {
  if (cursor.namespaceUri !== P_NS || cursor.localName !== "sp")
    return undefined;
  const rawValue = cursor.attr("useBgFill");
  if (rawValue === undefined) return undefined;
  const parsed = ooxmlBoolSchema.safeParse(rawValue);
  if (parsed.success && !parsed.data) return undefined;

  const location: ImportLocation = {
    part: cursor.part,
    xpath: `${cursor.xpath}/@useBgFill`,
    ...(slideIndex === undefined ? {} : { slideIndex }),
    ...peekShapeTreeObjectIdentity(cursor.element),
  };
  if (!parsed.success) {
    return {
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "recovered",
      location,
      attributeOrElement: "@useBgFill",
      rawValue,
    };
  }
  return {
    code: "unsupported-mechanism",
    category: "unsupported",
    disposition: "omitted",
    location,
    namespaceUri: P_NS,
    localName: "useBgFill",
    mechanismHint: "useBgFill",
  };
}

function readSingleShapeTreeItem(
  itemCursor: XmlElementCursor,
  pkg: PptxPackage,
  partPath: string,
  slideIndex: number | undefined,
  relIndex: RelationshipIndex,
  shapeTreeHandlers: readonly ShapeTreeImportHandler[],
  registerDeferredSlideLink: (link: DeferredSlideLink) => void,
  diagnostics: ImportDiagnostic[],
  containerNode?: CommonNode,
  layoutPlaceholders?: PlaceholderMap,
  clrMap?: Readonly<Record<string, NativeColorSlot>>,
  registerImportedObject?: (spid: number, node: CommonNode) => void,
  omittedSpids?: Map<number, OmittedSlideObjectInfo>,
  masterPlaceholders?: MasterPlaceholderMap,
  registerDeferredConnector?: (
    resolve: (ctx: ScopeConnectorResolutionContext) => void,
  ) => void,
  scopeObjectsBySpid?: Map<number, CommonNode>,
  usedAuthorIds?: Set<string>,
  masterTextStyles?: MasterTextStyles,
  slideDimensions?: { readonly width: number; readonly height: number },
  claimedPlaceholderKeys?: Set<string>,
  mediaTiming?: ShapeTreeImportContext["mediaTiming"],
  placeholderTextLevels?: PlaceholderTextLevelReader,
  parentContainer?: CommonNode,
): CommonNode | undefined {
  const backgroundFillDiagnostic = readShapeUseBgFill(itemCursor, slideIndex);
  if (backgroundFillDiagnostic !== undefined)
    diagnostics.push(backgroundFillDiagnostic);
  const identity = peekShapeTreeObjectIdentity(itemCursor.element);
  const markerKind = mediaPictureKind(itemCursor.element);
  const mediaKind =
    markerKind === "media"
      ? (inferModernMediaKind(
          itemCursor.element,
          pkg,
          partPath,
          relIndex.byId,
          identity.objectId === undefined
            ? undefined
            : mediaTiming?.get(identity.objectId)?.kind,
        ) ?? markerKind)
      : markerKind;
  const match =
    mediaKind !== undefined && slideIndex === undefined
      ? undefined
      : matchShapeTreeHandler(itemCursor, shapeTreeHandlers, false, mediaKind);
  if (match === undefined) {
    if (omittedSpids !== undefined && identity.objectId !== undefined) {
      omittedSpids.set(identity.objectId, {
        ...(identity.objectName === undefined
          ? {}
          : { objectName: identity.objectName }),
        reason: "unsupported",
      });
    }
    const frameInfo =
      itemCursor.namespaceUri === P_NS &&
      itemCursor.localName === "graphicFrame"
        ? inspectUnsupportedGraphicFrame(
            itemCursor,
            partPath,
            relIndex.byId,
            relIndex.entries,
          )
        : undefined;
    diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      location: {
        part: partPath,
        xpath: itemCursor.xpath,
        ...(slideIndex === undefined ? {} : { slideIndex }),
        ...identity,
      },
      namespaceUri: itemCursor.namespaceUri,
      localName: itemCursor.localName,
      ...(mediaKind !== undefined
        ? { mechanismHint: mediaKind }
        : frameInfo?.mechanismHint === undefined
          ? {}
          : { mechanismHint: frameInfo.mechanismHint }),
      ...(frameInfo === undefined || frameInfo.cascaded.length === 0
        ? {}
        : { cascaded: frameInfo.cascaded }),
    });
    itemCursor.suppressUnconsumed();
    return undefined;
  }
  const outcome = match.read({
    cursor: itemCursor,
    readGroupMember: (context) => {
      const memberHandler = matchShapeTreeHandler(
        context.cursor,
        shapeTreeHandlers,
        true,
      );
      if (memberHandler === undefined) return undefined;
      const backgroundFillDiagnostic = readShapeUseBgFill(
        context.cursor,
        slideIndex,
      );
      const member = memberHandler.read(context);
      return backgroundFillDiagnostic === undefined
        ? member
        : {
            ...member,
            diagnostics: [
              backgroundFillDiagnostic,
              ...(member.diagnostics ?? []),
            ],
          };
    },
    part: partPath,
    slideIndex: slideIndex ?? 0,
    package: pkg,
    ...(containerNode === undefined ? {} : { containerNode }),
    ...(parentContainer === undefined ? {} : { parentContainer }),
    ...(mediaTiming === undefined ? {} : { mediaTiming }),
    ...(placeholderTextLevels === undefined ? {} : { placeholderTextLevels }),
    relationships: relIndex.byId,
    relationshipEntries: relIndex.entries,
    registerDeferredSlideLink,
    ...(registerImportedObject === undefined ? {} : { registerImportedObject }),
    ...(registerDeferredConnector === undefined
      ? {}
      : { registerDeferredConnector }),
    ...(layoutPlaceholders === undefined ? {} : { layoutPlaceholders }),
    ...(masterPlaceholders === undefined ? {} : { masterPlaceholders }),
    ...(masterTextStyles === undefined ? {} : { masterTextStyles }),
    ...(slideDimensions === undefined ? {} : { slideDimensions }),
    ...(claimedPlaceholderKeys === undefined ? {} : { claimedPlaceholderKeys }),
    ...(clrMap === undefined ? {} : { clrMap }),
  });
  if (outcome.diagnostics !== undefined) {
    diagnostics.push(
      ...(slideIndex === undefined
        ? stripSlideIndexFromDiagnostics(outcome.diagnostics)
        : outcome.diagnostics),
    );
  }
  if (outcome.node === undefined) {
    if (omittedSpids !== undefined && identity.objectId !== undefined) {
      omittedSpids.set(identity.objectId, {
        ...(identity.objectName === undefined
          ? {}
          : { objectName: identity.objectName }),
        reason: "corrupt",
      });
    }
    itemCursor.suppressUnconsumed();
    return undefined;
  }
  if (identity.objectId !== undefined) {
    registerImportedObject?.(identity.objectId, outcome.node);
    scopeObjectsBySpid?.set(identity.objectId, outcome.node);
  }
  const authorId = outcome.node.props["id"];
  if (typeof authorId === "string" && authorId.length > 0) {
    usedAuthorIds?.add(authorId);
  }
  return outcome.node;
}

/** Shared `<p:spTree>` child reader for slides, slide layouts, and slide masters. */
export function readShapeTreeItems(args: {
  readonly spTree: XmlElementCursor;
  readonly pkg: PptxPackage;
  readonly partPath: string;
  readonly slideIndex: number | undefined;
  readonly relIndex: RelationshipIndex;
  readonly shapeTreeHandlers: readonly ShapeTreeImportHandler[];
  readonly registerDeferredSlideLink: (link: DeferredSlideLink) => void;
  readonly appendNode: (node: CommonNode) => void;
  readonly diagnostics: ImportDiagnostic[];
  readonly containerNode?: CommonNode;
  readonly parentContainer?: CommonNode;
  readonly layoutPlaceholders?: PlaceholderMap;
  readonly masterPlaceholders?: MasterPlaceholderMap;
  readonly masterTextStyles?: MasterTextStyles;
  readonly slideDimensions?: {
    readonly width: number;
    readonly height: number;
  };
  readonly claimedPlaceholderKeys?: Set<string>;
  readonly clrMap?: Readonly<Record<string, NativeColorSlot>>;
  readonly registerImportedObject?: (spid: number, node: CommonNode) => void;
  readonly omittedSpids?: Map<number, OmittedSlideObjectInfo>;
  readonly mediaTiming?: ShapeTreeImportContext["mediaTiming"];
  readonly placeholderTextLevels?: PlaceholderTextLevelReader;
}): void {
  const {
    spTree,
    pkg,
    partPath,
    slideIndex,
    relIndex,
    shapeTreeHandlers,
    registerDeferredSlideLink,
    appendNode,
    diagnostics,
    containerNode,
    parentContainer,
    layoutPlaceholders,
    masterPlaceholders,
    masterTextStyles,
    slideDimensions,
    claimedPlaceholderKeys,
    clrMap,
    registerImportedObject,
    omittedSpids,
    mediaTiming,
    placeholderTextLevels,
  } = args;
  consumeIdentityShapeTreeBoilerplate(spTree);
  const scopeObjectsBySpid = new Map<number, CommonNode>();
  const usedAuthorIds = new Set<string>();
  const deferredConnectors: Array<
    (ctx: ScopeConnectorResolutionContext) => void
  > = [];
  const registerDeferredConnector = (
    resolve: (ctx: ScopeConnectorResolutionContext) => void,
  ): void => {
    deferredConnectors.push(resolve);
  };
  for (const itemCursor of spTree.remainingElementChildren()) {
    if (
      itemCursor.namespaceUri === MC_NS_IMPORT_PLACEHOLDER &&
      itemCursor.localName === "AlternateContent"
    ) {
      const selection = readAlternateContent(itemCursor, (ns) =>
        supportedShapeTreeNamespaces.has(ns),
      );
      if (selection.branch === "choice") {
        for (const childCursor of selection.children) {
          const node = readSingleShapeTreeItem(
            childCursor,
            pkg,
            partPath,
            slideIndex,
            relIndex,
            shapeTreeHandlers,
            registerDeferredSlideLink,
            diagnostics,
            containerNode,
            layoutPlaceholders,
            clrMap,
            registerImportedObject,
            omittedSpids,
            masterPlaceholders,
            registerDeferredConnector,
            scopeObjectsBySpid,
            usedAuthorIds,
            masterTextStyles,
            slideDimensions,
            claimedPlaceholderKeys,
            mediaTiming,
            placeholderTextLevels,
            parentContainer,
          );
          if (node !== undefined) appendNode(node);
        }
      } else if (
        selection.branch === "fallback" &&
        selection.children.length > 0
      ) {
        let adoptedFallback = false;
        for (const childCursor of selection.children) {
          const identity = peekShapeTreeObjectIdentity(childCursor.element);
          const node = readSingleShapeTreeItem(
            childCursor,
            pkg,
            partPath,
            slideIndex,
            relIndex,
            shapeTreeHandlers,
            registerDeferredSlideLink,
            diagnostics,
            containerNode,
            layoutPlaceholders,
            clrMap,
            registerImportedObject,
            omittedSpids,
            masterPlaceholders,
            registerDeferredConnector,
            scopeObjectsBySpid,
            usedAuthorIds,
            masterTextStyles,
            slideDimensions,
            claimedPlaceholderKeys,
            mediaTiming,
            placeholderTextLevels,
            parentContainer,
          );
          if (node !== undefined) {
            adoptedFallback = true;
            appendNode(node);
            diagnostics.push({
              code: "compatibility-fallback",
              category: "unsupported",
              disposition: "fallback",
              location: {
                part: partPath,
                xpath: itemCursor.xpath,
                ...(slideIndex === undefined ? {} : { slideIndex }),
                ...identity,
              },
              preferredMechanism: selection.preferredMechanism,
              selectedFallback: node.kind,
              loss: {
                lost: "native-mechanism",
                retainedAs: node.kind,
              },
            });
          }
        }
        if (!adoptedFallback) {
          itemCursor.suppressUnconsumed();
        }
      } else {
        diagnostics.push({
          code: "unsupported-mechanism",
          category: "unsupported",
          disposition: "omitted",
          location: {
            part: partPath,
            xpath: itemCursor.xpath,
            ...(slideIndex === undefined ? {} : { slideIndex }),
          },
          namespaceUri: itemCursor.namespaceUri,
          localName: itemCursor.localName,
          mechanismHint: selection.preferredMechanism,
        });
        itemCursor.suppressUnconsumed();
      }
      continue;
    }

    const node = readSingleShapeTreeItem(
      itemCursor,
      pkg,
      partPath,
      slideIndex,
      relIndex,
      shapeTreeHandlers,
      registerDeferredSlideLink,
      diagnostics,
      containerNode,
      layoutPlaceholders,
      clrMap,
      registerImportedObject,
      omittedSpids,
      masterPlaceholders,
      registerDeferredConnector,
      scopeObjectsBySpid,
      usedAuthorIds,
      masterTextStyles,
      slideDimensions,
      claimedPlaceholderKeys,
      mediaTiming,
      placeholderTextLevels,
      parentContainer,
    );
    if (node !== undefined) appendNode(node);
  }
  if (deferredConnectors.length > 0) {
    const scopeContext: ScopeConnectorResolutionContext = {
      scopeObjectsBySpid,
      omittedSpids: omittedSpids ?? new Map(),
      usedAuthorIds,
      diagnostics,
    };
    for (const resolveConnector of deferredConnectors) {
      resolveConnector(scopeContext);
    }
  }
}

const MC_NS_IMPORT_PLACEHOLDER =
  "http://schemas.openxmlformats.org/markup-compatibility/2006";

function readSlideLayoutPart(
  pkg: PptxPackage,
  layoutPartPath: string,
  ownerMasterPartPath: string,
  masterNode: CommonNode,
  layoutOrder: number,
  usedLayoutIds: Set<string>,
  masterClrMap: Readonly<Record<string, NativeColorSlot>>,
  readsFooterPlaceholders: boolean,
  masterLevelSlideHandlers: readonly SlideImportHandler[],
  shapeTreeHandlers: readonly ShapeTreeImportHandler[],
  registerDeferredSlideLink: (link: DeferredSlideLink) => void,
  diagnostics: ImportDiagnostic[],
  masterTextLevels: PlaceholderTextLevelReader,
  textLevelsByLayout: Map<string, PlaceholderTextLevelReader>,
  readPlaceholderVisuals?: PlaceholderVisualReader,
): SlideLayoutContainer | undefined {
  const xmlText = pkg.readTextPart(layoutPartPath);
  if (xmlText === undefined) return undefined;

  let layoutEl: ReturnType<typeof parseXmlPart>;
  try {
    layoutEl = parseXmlPart(layoutPartPath, xmlText);
  } catch {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part: layoutPartPath },
    });
    return undefined;
  }

  if (
    (layoutEl.namespaceURI ?? "") !== P_NS ||
    (layoutEl.localName ?? layoutEl.tagName) !== "sldLayout"
  ) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part: layoutPartPath },
    });
    return undefined;
  }

  const layoutCursor = XmlElementCursor.createRoot(
    layoutEl,
    layoutPartPath,
    "/p:sldLayout",
  );
  const rawAttrs = layoutCursor.attrsObject([
    "type",
    "preserve",
    "matchingName",
    "userDrawn",
    "showMasterSp",
    "showMasterPhAnim",
  ]);
  const parsedAttrs = slideLayoutAttrsSchema.safeParse(rawAttrs);
  let layoutType: SlideLayoutCoreProps["type"];
  let preserve: boolean | undefined;
  let matchingName: string | undefined;
  let userDrawn: boolean | undefined;
  let showMasterShapes: boolean | undefined;
  let showMasterPlaceholderAnimations: boolean | undefined;

  if (parsedAttrs.success) {
    layoutType = parsedAttrs.data.type;
    preserve = parsedAttrs.data.preserve;
    matchingName = parsedAttrs.data.matchingName;
    userDrawn = parsedAttrs.data.userDrawn;
    showMasterShapes = parsedAttrs.data.showMasterSp;
    showMasterPlaceholderAnimations = parsedAttrs.data.showMasterPhAnim;
  } else {
    for (const issue of parsedAttrs.error.issues) {
      const key = String(issue.path[0] ?? "sldLayout");
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "recovered",
        location: {
          part: layoutPartPath,
          xpath: `${layoutCursor.xpath}/@${key}`,
        },
        attributeOrElement: `@${key}`,
        rawValue: rawAttrs[key] ?? "",
      });
    }
    const typeRes = slideLayoutTypeSchema.safeParse(rawAttrs["type"]);
    if (typeRes.success) layoutType = typeRes.data;
    const preserveRes = ooxmlBoolSchema.safeParse(rawAttrs["preserve"]);
    if (preserveRes.success) preserve = preserveRes.data;
    if (rawAttrs["matchingName"] !== undefined) {
      matchingName = rawAttrs["matchingName"];
    }
    const userDrawnRes = ooxmlBoolSchema.safeParse(rawAttrs["userDrawn"]);
    if (userDrawnRes.success) userDrawn = userDrawnRes.data;
    const showSpRes = ooxmlBoolSchema.safeParse(rawAttrs["showMasterSp"]);
    if (showSpRes.success) showMasterShapes = showSpRes.data;
    const showPhAnimRes = ooxmlBoolSchema.safeParse(
      rawAttrs["showMasterPhAnim"],
    );
    if (showPhAnimRes.success) {
      showMasterPlaceholderAnimations = showPhAnimRes.data;
    }
  }

  const cSld = layoutCursor.child(P_NS, "cSld");
  let layoutName: string | undefined;
  if (cSld === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part: layoutPartPath, xpath: layoutCursor.xpath },
    });
    return undefined;
  }
  layoutName = cSld.attr("name");
  consumeCommonSlideCreationId(cSld);
  const spTree = cSld.child(P_NS, "spTree");
  let placeholders: PlaceholderMap | undefined;
  let footerPlaceholders: FooterPlaceholders | undefined;
  let layoutPlaceholderKeyBySpid: ReadonlyMap<number, string> | undefined;
  let layoutTextLevels = masterTextLevels;
  if (spTree !== undefined) {
    consumeIdentityShapeTreeBoilerplate(spTree);
    const placeholderRead = readPlaceholderSpList(
      spTree,
      masterClrMap,
      masterNode,
      readsFooterPlaceholders,
      pkg,
      layoutPartPath,
      diagnostics,
      masterTextLevels,
      layoutPlaceholderSpecSchema,
      readPlaceholderVisuals,
    );
    layoutTextLevels = placeholderRead.nativeLevels;
    placeholders = placeholderRead.placeholders;
    layoutPlaceholderKeyBySpid = placeholderRead.placeholderKeyBySpid;
    footerPlaceholders = placeholderRead.footerPlaceholders;
  }
  const clrMapOvr = layoutCursor.child(P_NS, "clrMapOvr");
  let colorMapOverride: ColorMapOverride | undefined;
  if (clrMapOvr !== undefined) {
    const parsedOvr = readColorMapOverride(
      clrMapOvr,
      layoutPartPath,
      undefined,
      diagnostics,
    );
    if (parsedOvr !== undefined && parsedOvr !== "master") {
      colorMapOverride = parsedOvr;
    }
  }
  const layoutHeaderFooter = readHeaderFooterElement(
    layoutCursor,
    layoutPartPath,
    diagnostics,
  );

  const layoutRels = pkg.readRelationships(layoutPartPath);
  diagnostics.push(...layoutRels.diagnostics);
  const backMasterRel = layoutRels.entries.find(
    (entry) =>
      entry.Type === REL_SLIDE_MASTER && entry.TargetMode !== "External",
  );
  if (backMasterRel !== undefined) {
    const resolvedMaster = resolvePartPath(
      layoutPartPath,
      backMasterRel.Target,
    );
    if (resolvedMaster !== ownerMasterPartPath) {
      diagnostics.push({
        code: "broken-relationship",
        category: "corrupt-input",
        disposition: "omitted",
        location: { part: layoutPartPath, xpath: backMasterRel.xpath },
        relationshipId: backMasterRel.Id,
      });
    }
  }

  const themeOverride = readPartThemeOverride(
    pkg,
    layoutRels.entries,
    { part: layoutPartPath },
    diagnostics,
  );

  const layoutId = allocateScopedAuthorId(
    layoutName,
    usedLayoutIds,
    `layout-${layoutOrder}`,
  );
  const props: SlideLayoutCoreProps & {
    readonly headerFooter?: HeaderFooter;
    readonly footerPlaceholders?: FooterPlaceholders;
  } = {
    id: layoutId,
    ...(layoutName === undefined ? {} : { name: layoutName }),
    ...(layoutType === undefined ? {} : { type: layoutType }),
    ...(preserve === undefined ? {} : { preserve }),
    ...(matchingName === undefined ? {} : { matchingName }),
    ...(userDrawn === undefined ? {} : { userDrawn }),
    ...(showMasterShapes === undefined ? {} : { showMasterShapes }),
    ...(showMasterPlaceholderAnimations === undefined
      ? {}
      : { showMasterPlaceholderAnimations }),
    ...(placeholders === undefined ? {} : { placeholders }),
    ...(colorMapOverride === undefined ? {} : { colorMapOverride }),
    ...(themeOverride === undefined ? {} : { themeOverride }),
    ...(footerPlaceholders === undefined ? {} : { footerPlaceholders }),
    ...(layoutHeaderFooter === undefined
      ? {}
      : { headerFooter: layoutHeaderFooter }),
  };
  const layoutNode = createSlideLayoutNode(props);
  const layoutObjectBySpid = new Map<number, CommonNode>();
  const layoutOmittedSpids = new Map<number, OmittedSlideObjectInfo>();
  if (spTree !== undefined && shapeTreeHandlers.length > 0) {
    const relIndex: RelationshipIndex = {
      entries: layoutRels.entries,
      byId: new Map(layoutRels.entries.map((entry) => [entry.Id, entry])),
      diagnostics: [],
    };
    readShapeTreeItems({
      spTree,
      pkg,
      partPath: layoutPartPath,
      slideIndex: undefined,
      relIndex,
      shapeTreeHandlers,
      registerDeferredSlideLink,
      registerImportedObject: (spid, node) => {
        layoutObjectBySpid.set(spid, node);
      },
      omittedSpids: layoutOmittedSpids,
      appendNode: (node) => layoutNode.append(node),
      diagnostics,
      containerNode: layoutNode,
      parentContainer: masterNode,
      clrMap: masterClrMap,
    });
  }

  for (const slideHandler of masterLevelSlideHandlers) {
    if (
      slideHandler.matches !== undefined &&
      !slideHandler.matches(layoutCursor)
    ) {
      continue;
    }
    const outcome = slideHandler.read({
      slideCursor: layoutCursor,
      slideNode: layoutNode,
      part: layoutPartPath,
      ...(slideHandler.slot === "transition" ? {} : { slideIndex: 0 }),
      package: pkg,
      objectBySpid: layoutObjectBySpid,
      omittedSpids: layoutOmittedSpids,
      ...(layoutPlaceholderKeyBySpid === undefined
        ? {}
        : { placeholderKeyBySpid: layoutPlaceholderKeyBySpid }),
    });
    diagnostics.push(...stripSlideIndexFromDiagnostics(outcome.diagnostics));
  }

  appendUnconsumedDiagnostics(layoutCursor, undefined, diagnostics);
  textLevelsByLayout.set(layoutPartPath, layoutTextLevels);
  return layoutNode;
}

function readSlideMasterPart(
  pkg: PptxPackage,
  masterPartPath: string,
  masterOrder: number,
  usedDeckIds: Set<string>,
  themesByPartPath: Map<string, Theme>,
  layoutNodeByPartPath: Map<string, SlideLayoutContainer>,
  clrMapByLayoutPartPath: Map<
    string,
    Readonly<Record<string, NativeColorSlot>>
  >,
  readsFooterPlaceholders: boolean,
  masterLevelSlideHandlers: readonly SlideImportHandler[],
  shapeTreeHandlers: readonly ShapeTreeImportHandler[],
  registerDeferredSlideLink: (link: DeferredSlideLink) => void,
  diagnostics: ImportDiagnostic[],
  textLevelsByLayout: Map<string, PlaceholderTextLevelReader>,
  readPlaceholderVisuals?: PlaceholderVisualReader,
) {
  const xmlText = pkg.readTextPart(masterPartPath);
  if (xmlText === undefined) return undefined;

  let masterEl: ReturnType<typeof parseXmlPart>;
  try {
    masterEl = parseXmlPart(masterPartPath, xmlText);
  } catch {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part: masterPartPath },
    });
    return undefined;
  }

  if (
    (masterEl.namespaceURI ?? "") !== P_NS ||
    (masterEl.localName ?? masterEl.tagName) !== "sldMaster"
  ) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part: masterPartPath },
    });
    return undefined;
  }

  const masterCursor = XmlElementCursor.createRoot(
    masterEl,
    masterPartPath,
    "/p:sldMaster",
  );
  const rawAttrs = masterCursor.attrsObject(["preserve"]);
  const parsedAttrs = slideMasterAttrsSchema.safeParse(rawAttrs);
  let preserve: boolean | undefined;
  if (!parsedAttrs.success) {
    diagnostics.push({
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "recovered",
      location: {
        part: masterPartPath,
        xpath: `${masterCursor.xpath}/@preserve`,
      },
      attributeOrElement: "@preserve",
      rawValue: rawAttrs["preserve"] ?? "",
    });
  } else {
    preserve = parsedAttrs.data.preserve;
  }

  const cSld = masterCursor.child(P_NS, "cSld");
  if (cSld === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part: masterPartPath, xpath: masterCursor.xpath },
    });
    return undefined;
  }
  const masterName = cSld.attr("name");
  consumeCommonSlideCreationId(cSld);
  const clrMap = masterCursor.child(P_NS, "clrMap");
  let colorMap: ColorMap | undefined;
  let masterClrMap: Readonly<Record<string, NativeColorSlot>> = defaultColorMap;
  if (clrMap !== undefined) {
    const parsedMap = readColorMapElement(
      clrMap,
      masterPartPath,
      undefined,
      diagnostics,
    );
    masterClrMap = parsedMap;
    if (isNonDefaultColorMap(parsedMap)) {
      colorMap = parsedMap;
    }
  }

  const spTree = cSld.child(P_NS, "spTree");
  const masterText = readMasterTextStyles(
    masterCursor.child(P_NS, "txStyles"),
    masterClrMap,
    masterPartPath,
    diagnostics,
  );
  const textStyles = masterText.styles;
  let masterTextLevels = masterText.nativeLevels;
  let masterPlaceholders: MasterPlaceholderMap | undefined;
  let footerPlaceholders: FooterPlaceholders | undefined;
  let masterPlaceholderKeyBySpid: ReadonlyMap<number, string> | undefined;
  const masterOmittedSpids = new Map<number, OmittedSlideObjectInfo>();
  if (spTree !== undefined) {
    consumeIdentityShapeTreeBoilerplate(spTree);
    const placeholderRead = readPlaceholderSpList(
      spTree,
      masterClrMap,
      undefined,
      readsFooterPlaceholders,
      pkg,
      masterPartPath,
      diagnostics,
      masterTextLevels,
      masterPlaceholderSpecSchema,
      readPlaceholderVisuals,
      masterOmittedSpids,
    );
    masterTextLevels = placeholderRead.nativeLevels;
    masterPlaceholders = placeholderRead.placeholders;
    masterPlaceholderKeyBySpid = placeholderRead.placeholderKeyBySpid;
    footerPlaceholders = placeholderRead.footerPlaceholders;
  }

  const masterHeaderFooter = readHeaderFooterElement(
    masterCursor,
    masterPartPath,
    diagnostics,
  );

  const masterRels = pkg.readRelationships(masterPartPath);
  diagnostics.push(...masterRels.diagnostics);
  const masterRelById = new Map<string, ParsedRelationshipEntry>();
  for (const rel of masterRels.entries) {
    masterRelById.set(rel.Id, rel);
  }

  let masterTheme: Theme | undefined;
  const themeRel = masterRels.entries.find(
    (entry) => entry.Type === REL_THEME && entry.TargetMode !== "External",
  );
  if (themeRel !== undefined) {
    const themePartPath = resolvePartPath(masterPartPath, themeRel.Target);
    if (themePartPath === undefined || !pkg.hasPart(themePartPath)) {
      diagnostics.push({
        code: "missing-target-part",
        category: "corrupt-input",
        disposition: "omitted",
        location: { part: masterPartPath, xpath: themeRel.xpath },
        relationshipId: themeRel.Id,
        targetPart: themePartPath ?? themeRel.Target,
      });
    } else {
      masterTheme = readThemePart(
        pkg,
        themePartPath,
        themesByPartPath,
        diagnostics,
      );
    }
  }

  const masterId = allocateScopedAuthorId(
    masterName,
    usedDeckIds,
    `master-${masterOrder}`,
  );
  const masterProps: SlideMasterCoreProps & {
    readonly headerFooter?: HeaderFooter;
    readonly footerPlaceholders?: FooterPlaceholders;
  } = {
    id: masterId,
    ...(masterName === undefined ? {} : { name: masterName }),
    ...(preserve === undefined ? {} : { preserve }),
    ...(masterPlaceholders === undefined
      ? {}
      : { placeholders: masterPlaceholders }),
    ...(textStyles === undefined ? {} : { textStyles }),
    ...(masterTheme === undefined ? {} : { theme: masterTheme }),
    ...(colorMap === undefined ? {} : { colorMap }),
    ...(footerPlaceholders === undefined ? {} : { footerPlaceholders }),
    ...(masterHeaderFooter === undefined
      ? {}
      : { headerFooter: masterHeaderFooter }),
  };
  const masterNode = createSlideMasterNode(masterProps);
  const masterObjectBySpid = new Map<number, CommonNode>();
  if (spTree !== undefined && shapeTreeHandlers.length > 0) {
    readShapeTreeItems({
      spTree,
      pkg,
      partPath: masterPartPath,
      slideIndex: undefined,
      relIndex: {
        entries: masterRels.entries,
        byId: masterRelById,
        diagnostics: [],
      },
      shapeTreeHandlers,
      registerDeferredSlideLink,
      registerImportedObject: (spid, node) => {
        masterObjectBySpid.set(spid, node);
      },
      omittedSpids: masterOmittedSpids,
      appendNode: (node) => masterNode.append(node),
      diagnostics,
      containerNode: masterNode,
      clrMap: masterClrMap,
    });
  }
  for (const slideHandler of masterLevelSlideHandlers) {
    if (
      slideHandler.matches !== undefined &&
      !slideHandler.matches(masterCursor)
    ) {
      continue;
    }
    const outcome = slideHandler.read({
      slideCursor: masterCursor,
      slideNode: masterNode,
      part: masterPartPath,
      ...(slideHandler.slot === "transition" ? {} : { slideIndex: 0 }),
      package: pkg,
      objectBySpid: masterObjectBySpid,
      omittedSpids: masterOmittedSpids,
      ...(masterPlaceholderKeyBySpid === undefined
        ? {}
        : { placeholderKeyBySpid: masterPlaceholderKeyBySpid }),
    });
    diagnostics.push(...stripSlideIndexFromDiagnostics(outcome.diagnostics));
  }

  const usedLayoutIds = new Set<string>();
  const sldLayoutIdLst = masterCursor.child(P_NS, "sldLayoutIdLst");
  if (sldLayoutIdLst !== undefined) {
    const layoutIdEntries = sldLayoutIdLst.children(P_NS, "sldLayoutId");
    for (let index = 0; index < layoutIdEntries.length; index += 1) {
      const layoutIdCursor = layoutIdEntries[index]!;
      validateMasterLayoutNumericId(
        layoutIdCursor.attr("id"),
        masterPartPath,
        layoutIdCursor.xpath,
        diagnostics,
      );
      const rId = layoutIdCursor.attr("id", R_NS);
      if (rId === undefined) {
        diagnostics.push({
          code: "broken-relationship",
          category: "corrupt-input",
          disposition: "omitted",
          location: { part: masterPartPath, xpath: layoutIdCursor.xpath },
          relationshipId: "",
        });
        continue;
      }
      const rel = masterRelById.get(rId);
      if (
        rel === undefined ||
        rel.Type !== REL_SLIDE_LAYOUT ||
        rel.TargetMode === "External"
      ) {
        diagnostics.push({
          code: "broken-relationship",
          category: "corrupt-input",
          disposition: "omitted",
          location: { part: masterPartPath, xpath: layoutIdCursor.xpath },
          relationshipId: rId,
        });
        continue;
      }
      const layoutPart = resolvePartPath(masterPartPath, rel.Target);
      if (layoutPart === undefined || !pkg.hasPart(layoutPart)) {
        diagnostics.push({
          code: "missing-target-part",
          category: "corrupt-input",
          disposition: "omitted",
          location: { part: masterPartPath, xpath: layoutIdCursor.xpath },
          relationshipId: rId,
          targetPart: layoutPart ?? rel.Target,
        });
        continue;
      }
      const layoutNode = readSlideLayoutPart(
        pkg,
        layoutPart,
        masterPartPath,
        masterNode,
        index + 1,
        usedLayoutIds,
        masterClrMap,
        readsFooterPlaceholders,
        masterLevelSlideHandlers,
        shapeTreeHandlers,
        registerDeferredSlideLink,
        diagnostics,
        masterTextLevels,
        textLevelsByLayout,
        readPlaceholderVisuals,
      );
      if (layoutNode !== undefined) {
        masterNode.append(layoutNode);
        layoutNodeByPartPath.set(layoutPart, layoutNode);
        clrMapByLayoutPartPath.set(layoutPart, masterClrMap);
      }
    }
  }

  appendUnconsumedDiagnostics(masterCursor, undefined, diagnostics);
  return masterNode;
}

/**
 * Traverses `<p:sldMasterIdLst>` and `<p:sldLayoutIdLst>` relationships to reconstruct explicit
 * `SlideMaster` and `SlideLayout` ownership (including idle layouts) onto `deckNode`.
 */
export function importMastersAndLayouts(
  presCursor: XmlElementCursor,
  pkg: PptxPackage,
  presRelById: ReadonlyMap<string, ParsedRelationshipEntry>,
  deckNode: DeckContainer,
  usedDeckIds: Set<string>,
  diagnostics: ImportDiagnostic[],
  slideHandlers: readonly SlideImportHandler[] = [],
  shapeTreeHandlers: readonly ShapeTreeImportHandler[] = [],
  registerDeferredSlideLink: (link: DeferredSlideLink) => void = () => {},
  clrMapByLayoutPartPath: Map<
    string,
    Readonly<Record<string, NativeColorSlot>>
  > = new Map(),
  readPlaceholderVisuals?: PlaceholderVisualReader,
  readsFooterPlaceholders = false,
  textLevelsByLayout = new Map<string, PlaceholderTextLevelReader>(),
): ReadonlyMap<string, SlideLayoutContainer> {
  const masterLevelSlideHandlers = slideHandlers.filter(
    (handler) =>
      handler.slot === "background" ||
      handler.slot === "header-footer" ||
      handler.slot === "transition" ||
      handler.slot === "timing",
  );
  const layoutNodeByPartPath = new Map<string, SlideLayoutContainer>();
  const themesByPartPath = new Map<string, Theme>();
  const masterIdLst = presCursor.child(P_NS, "sldMasterIdLst");
  if (masterIdLst === undefined) {
    return layoutNodeByPartPath;
  }
  const masterIdEntries = masterIdLst.children(P_NS, "sldMasterId");
  for (let index = 0; index < masterIdEntries.length; index += 1) {
    const masterIdCursor = masterIdEntries[index]!;
    validateMasterLayoutNumericId(
      masterIdCursor.attr("id"),
      pkg.presentationPath,
      masterIdCursor.xpath,
      diagnostics,
    );
    const rId = masterIdCursor.attr("id", R_NS);
    if (rId === undefined) {
      diagnostics.push({
        code: "broken-relationship",
        category: "corrupt-input",
        disposition: "omitted",
        location: { part: pkg.presentationPath, xpath: masterIdCursor.xpath },
        relationshipId: "",
      });
      continue;
    }
    const rel = presRelById.get(rId);
    if (
      rel === undefined ||
      rel.Type !== REL_SLIDE_MASTER ||
      rel.TargetMode === "External"
    ) {
      diagnostics.push({
        code: "broken-relationship",
        category: "corrupt-input",
        disposition: "omitted",
        location: { part: pkg.presentationPath, xpath: masterIdCursor.xpath },
        relationshipId: rId,
      });
      continue;
    }
    const masterPart = resolvePartPath(pkg.presentationPath, rel.Target);
    if (masterPart === undefined || !pkg.hasPart(masterPart)) {
      diagnostics.push({
        code: "missing-target-part",
        category: "corrupt-input",
        disposition: "omitted",
        location: { part: pkg.presentationPath, xpath: masterIdCursor.xpath },
        relationshipId: rId,
        targetPart: masterPart ?? rel.Target,
      });
      continue;
    }
    const masterNode = readSlideMasterPart(
      pkg,
      masterPart,
      index + 1,
      usedDeckIds,
      themesByPartPath,
      layoutNodeByPartPath,
      clrMapByLayoutPartPath,
      readsFooterPlaceholders,
      masterLevelSlideHandlers,
      shapeTreeHandlers,
      registerDeferredSlideLink,
      diagnostics,
      textLevelsByLayout,
      readPlaceholderVisuals,
    );
    if (masterNode !== undefined) {
      deckNode.append(masterNode);
    }
  }
  return layoutNodeByPartPath;
}

export {
  allocateScopedAuthorId,
  appendUnconsumedDiagnostics,
  consumeIdentityShapeTreeBoilerplate,
};
