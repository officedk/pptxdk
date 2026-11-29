import {
  populateRichTextNode,
  readRichTextBody,
  type ImportedParagraph,
  type ImportedRichTextBody,
} from "#/capabilities/shared/rich-text-import.ts";
export { textFieldSlideNumImportHandler } from "#/capabilities/shared/rich-text-import.ts";
import { z } from "zod";

import type { Geometry } from "#/capabilities/shared/geometry.ts";
import { readNonVisualCommonProperties } from "#/capabilities/shared/identity.ts";
import {
  attachDeferredSlideLink,
  consumeNonPlaceholderNvPr,
  hasPlaceholderElement,
} from "#/capabilities/shared/identity.ts";
import {
  directElementChild,
  directPlaceholderElement,
  emitPlaceholderUnbindDiagnostic,
  isPlaceholderSpElement,
  materializeUnboundVisualStyle,
  readNvPrPlaceholder,
  resolvePlaceholderImportClaim,
  resolveUnboundPlaceholderBox,
  stripPlaceholderClearSentinels,
} from "#/capabilities/shared/placeholder-import.ts";
import {
  resolvePlaceholderBaseTextStyle,
  resolvePlaceholderLevelTextStyle,
} from "#/capabilities/shared/style-inheritance.ts";
import {
  createTextNode,
  type TextDeclarationProps,
} from "#/capabilities/shared/text-declaration.ts";
import {
  paragraphStyleKeys,
  paragraphStyleSchema,
  textBoxStyleSchema,
  type ParagraphStyle,
} from "#/capabilities/shared/text-schemas.ts";
import {
  hasVisibleBoxStyle,
  readSpPrAppearance,
  readSpPrVisuals,
  type LineEndStyle,
} from "#/capabilities/shared/visual.ts";
import {
  placeholderStyleSchema,
  type NativePlaceholderRef,
  type VisualStyle,
} from "#/kernel/capability.ts";
import {
  A_NS,
  EMU_PER_PX,
  extentEmuFragmentSchema,
  offsetEmuFragmentSchema,
  ooxmlBoolSchema,
  P_NS,
  transformAttributesFragmentSchema,
  emuToPx,
  type ImportDiagnostic,
  type ImportLocation,
  type ShapeTreeImportContext,
  type ShapeTreeImportHandler,
  type ShapeTreeImportOutcome,
  type XmlElementCursor,
} from "#/kernel/pptx-read/index.ts";

const NonVisualSpPrFlagsSchema = z.object({
  txBox: ooxmlBoolSchema.optional(),
});

const footerPlaceholderRoles = new Set<string>(["dt", "ftr", "sldNum"]);

/** Side-effect-free predicate distinguishing `<p:sp>` text boxes (`txBox="1"`) from shapes and placeholders. */
function isTextBoxSpElement(cursor: XmlElementCursor): boolean {
  if (hasPlaceholderElement(cursor)) return false;
  const nvSpPr = directElementChild(cursor.element, P_NS, "nvSpPr");
  if (nvSpPr === undefined) return false;
  const cNvSpPr = directElementChild(nvSpPr, P_NS, "cNvSpPr");
  if (cNvSpPr === undefined) return false;
  const txBox = cNvSpPr.getAttribute("txBox");
  return txBox === "1" || txBox === "true";
}

export { isPlaceholderSpElement };

/** Side-effect-free predicate matching non-footer populated `<p:sp>` placeholder elements. */
export function isTextPlaceholderSpElement(cursor: XmlElementCursor): boolean {
  const ph = directPlaceholderElement(cursor, "nvSpPr");
  if (ph === undefined) return false;
  if (directElementChild(cursor.element, P_NS, "txBody") === undefined) {
    return false;
  }
  const rawType = ph.getAttribute("type");
  const role = rawType === null || rawType === "" ? "obj" : rawType;
  return !footerPlaceholderRoles.has(role);
}

function textBoxVisualStyle(
  appearanceStyle: VisualStyle,
  borderArrows: LineEndStyle | undefined,
  geometry: Geometry | undefined,
  boxSize: { readonly width: number; readonly height: number } | undefined,
  rotate: number | undefined,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
): NonNullable<TextDeclarationProps["style"]> {
  const { border: rawBorder, ...restVisualStyle } = appearanceStyle;
  const border: NonNullable<TextDeclarationProps["style"]>["border"] =
    rawBorder;
  const hasHeadArrow = borderArrows?.startArrow !== undefined;
  const hasTailArrow = borderArrows?.endArrow !== undefined;
  if (hasHeadArrow || hasTailArrow) {
    diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      location,
      namespaceUri: A_NS,
      localName: hasHeadArrow ? "headEnd" : "tailEnd",
      mechanismHint: "textbox-line-arrow",
    });
  }

  let borderRadius: number | undefined;
  if (geometry === "roundRect") {
    if (boxSize !== undefined) {
      borderRadius =
        (16667 / 100_000) * Math.min(boxSize.width, boxSize.height);
    }
  } else if (typeof geometry === "object" && geometry.type === "preset") {
    if (geometry.name === "roundRect") {
      if (boxSize !== undefined) {
        const adj = geometry.adjust?.["adj"] ?? 16667;
        if (adj > 0) {
          borderRadius =
            (adj / 100_000) * Math.min(boxSize.width, boxSize.height);
        }
      }
    } else if (geometry.name !== "rect") {
      diagnostics.push({
        code: "unsupported-mechanism",
        category: "unsupported",
        disposition: "omitted",
        location,
        namespaceUri: A_NS,
        localName: "prstGeom",
        mechanismHint: `textbox-preset:${geometry.name}`,
      });
    }
  } else if (typeof geometry === "object" && geometry.type === "custom") {
    diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      location,
      namespaceUri: A_NS,
      localName: "custGeom",
      mechanismHint: "textbox-custGeom",
    });
  }

  return {
    ...restVisualStyle,
    ...(border === undefined ? {} : { border }),
    ...(borderRadius === undefined ? {} : { borderRadius }),
    ...(rotate === undefined ? {} : { rotate }),
  };
}

function flattenImportedTextBody(
  imported: ImportedRichTextBody | undefined,
  visualStyle: NonNullable<TextDeclarationProps["style"]>,
): {
  readonly boxStyle: NonNullable<TextDeclarationProps["style"]>;
  readonly singleText?: string;
  readonly paragraphsToPopulate?: readonly ImportedParagraph[];
} {
  const importedParagraphs = imported?.importedParagraphs ?? [];
  const singleParagraph =
    importedParagraphs.length === 1 ? importedParagraphs[0] : undefined;
  const singleTextRun =
    singleParagraph !== undefined &&
    singleParagraph.style.list === undefined &&
    singleParagraph.runs.length === 1 &&
    singleParagraph.runs[0]!.kind === "text" &&
    singleParagraph.runs[0]!.style.baselineShift === undefined
      ? singleParagraph.runs[0]
      : undefined;
  const singleEmptyParagraph =
    singleParagraph !== undefined &&
    singleParagraph.style.list === undefined &&
    singleParagraph.runs.length === 0;

  const flatParagraphStyle: Omit<ParagraphStyle, "list"> | undefined =
    (singleTextRun === undefined && !singleEmptyParagraph) ||
    singleParagraph === undefined
      ? undefined
      : (() => {
          const { list: _list, ...rest } = singleParagraph.style;
          return rest;
        })();

  const { baselineShift: _baselineShift, ...hoistableRunStyle } =
    singleTextRun === undefined ? {} : singleTextRun.style;

  const boxStyle: NonNullable<TextDeclarationProps["style"]> = {
    ...imported?.boxStyle,
    ...visualStyle,
    ...flatParagraphStyle,
    ...hoistableRunStyle,
  };

  if (singleTextRun !== undefined) {
    return { boxStyle, singleText: singleTextRun.text };
  }
  if (!singleEmptyParagraph && importedParagraphs.length > 0) {
    return { boxStyle, paragraphsToPopulate: importedParagraphs };
  }
  return { boxStyle };
}

/**
 * Reads a Transitional `<p:sp>` text box (`<p:cNvSpPr txBox="1"/>` without `<p:ph>`) into an editable `TextNode`.
 */
export function readTextBoxSp(
  context: ShapeTreeImportContext,
): ShapeTreeImportOutcome {
  const { cursor, part, slideIndex, package: pkg } = context;
  const diagnostics: ImportDiagnostic[] = [];

  const nvSpPr = cursor.child(P_NS, "nvSpPr");
  if (nvSpPr === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part, xpath: cursor.xpath, slideIndex },
    });
    return { diagnostics };
  }

  const cNvPr = nvSpPr.child(P_NS, "cNvPr");
  const { objectId, objectName, link, deferredSlideLink } =
    readNonVisualCommonProperties(cNvPr, context, diagnostics);
  cNvPr?.ignoreEmptyChild(A_NS, "extLst");

  const cNvSpPr = nvSpPr.child(P_NS, "cNvSpPr");
  if (cNvSpPr !== undefined) {
    const rawFlags = cNvSpPr.attrsObject(["txBox"]);
    NonVisualSpPrFlagsSchema.safeParse(rawFlags);
    const spLocks = cNvSpPr.child(A_NS, "spLocks");
    spLocks?.attrsObject([
      "noGrp",
      "noRot",
      "noChangeAspect",
      "noMove",
      "noResize",
      "noSelect",
    ]);
  }
  consumeNonPlaceholderNvPr(nvSpPr);

  const location: ImportLocation = {
    part,
    slideIndex,
    ...(objectId === undefined ? {} : { objectId }),
    ...(objectName === undefined ? {} : { objectName }),
  };

  const spPr = cursor.child(P_NS, "spPr");
  const txBody = cursor.child(P_NS, "txBody");
  if (spPr === undefined || txBody === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { ...location, xpath: cursor.xpath },
    });
    return { diagnostics };
  }

  const visuals = readSpPrVisuals(spPr, pkg, location, diagnostics);
  if (visuals === undefined) {
    return { diagnostics };
  }

  const rawVisualStyle = textBoxVisualStyle(
    visuals.style,
    visuals.borderArrows,
    visuals.geometry,
    { width: visuals.transform.width, height: visuals.transform.height },
    visuals.transform.rotate,
    location,
    diagnostics,
  );
  // Free text boxes are transparent and borderless by default; strip default <a:noFill/> / <a:ln><a:noFill/></a:ln>.
  const {
    background: rawBg,
    border: rawBorder,
    ...restFreeVisuals
  } = rawVisualStyle;
  const visualStyle: NonNullable<TextDeclarationProps["style"]> = {
    ...restFreeVisuals,
    ...(rawBg === undefined || rawBg === "none" ? {} : { background: rawBg }),
    ...(rawBorder === undefined || rawBorder === "none"
      ? {}
      : { border: rawBorder }),
  };

  const imported = readRichTextBody(txBody, part, slideIndex, diagnostics);
  const { boxStyle, singleText, paragraphsToPopulate } =
    flattenImportedTextBody(imported, visualStyle);

  const props: TextDeclarationProps = {
    ...(objectName === undefined ? {} : { name: objectName }),
    ...(link === undefined ? {} : { link }),
    style: {
      position: "absolute",
      left: visuals.transform.x,
      top: visuals.transform.y,
      width: visuals.transform.width,
      height: visuals.transform.height,
      ...boxStyle,
    },
  };

  const node = createTextNode(props);
  if (singleText !== undefined) {
    node.content(singleText);
  } else if (paragraphsToPopulate !== undefined) {
    populateRichTextNode(node, paragraphsToPopulate);
  }

  attachDeferredSlideLink(node, deferredSlideLink, context);
  return { node, diagnostics };
}

/**
 * Reads a Transitional `<p:sp>` bound placeholder (`<p:nvPr><p:ph .../></p:nvPr>`)
 * into a layout-bound `TextNode` preserving differential transforms and styles.
 */
export function readTextPlaceholderSp(
  context: ShapeTreeImportContext,
): ShapeTreeImportOutcome {
  const { cursor, part, slideIndex, package: pkg } = context;
  const diagnostics: ImportDiagnostic[] = [];

  const nvSpPr = cursor.child(P_NS, "nvSpPr");
  if (nvSpPr === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part, xpath: cursor.xpath, slideIndex },
    });
    return { diagnostics };
  }

  const cNvPr = nvSpPr.child(P_NS, "cNvPr");
  const { objectId, objectName, link, deferredSlideLink } =
    readNonVisualCommonProperties(cNvPr, context, diagnostics);
  cNvPr?.ignoreEmptyChild(A_NS, "extLst");

  const cNvSpPr = nvSpPr.child(P_NS, "cNvSpPr");
  if (cNvSpPr !== undefined) {
    cNvSpPr.consumeAttr("txBox");
    const spLocks = cNvSpPr.child(A_NS, "spLocks");
    spLocks?.attrsObject([
      "noGrp",
      "noRot",
      "noChangeAspect",
      "noMove",
      "noResize",
      "noSelect",
    ]);
  }

  const location: ImportLocation = {
    part,
    slideIndex,
    ...(objectId === undefined ? {} : { objectId }),
    ...(objectName === undefined ? {} : { objectName }),
  };

  const nvPr = nvSpPr.child(P_NS, "nvPr");
  const phResult = readNvPrPlaceholder(
    nvPr,
    { ...location, xpath: cursor.xpath },
    diagnostics,
  );
  if (phResult.kind === "none") {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { ...location, xpath: cursor.xpath },
    });
    return { diagnostics };
  }
  if (phResult.kind === "error") {
    return { diagnostics };
  }
  const nativeRef: NativePlaceholderRef = phResult.nativeRef;

  const spPr = cursor.child(P_NS, "spPr");
  if (spPr === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { ...location, xpath: cursor.xpath },
    });
    return { diagnostics };
  }

  let localBox:
    | {
        readonly x: number;
        readonly y: number;
        readonly width: number;
        readonly height: number;
      }
    | undefined;
  let rotate: number | undefined;
  let flipH: boolean | undefined;
  let flipV: boolean | undefined;
  let fallbackUnits = { w: 0, h: 0 };
  const xfrm = spPr.child(A_NS, "xfrm");
  if (xfrm !== undefined) {
    const hasExplicitFlipH = xfrm.element.hasAttribute("flipH");
    const hasExplicitFlipV = xfrm.element.hasAttribute("flipV");
    const rawXfrm = xfrm.attrsObject(["rot", "flipH", "flipV"]);
    const parsedXfrm = transformAttributesFragmentSchema.safeParse(rawXfrm);
    if (parsedXfrm.success) {
      if (parsedXfrm.data.rot !== undefined && parsedXfrm.data.rot !== 0) {
        rotate = parsedXfrm.data.rot / 60_000;
      }
      if (hasExplicitFlipH && parsedXfrm.data.flipH !== undefined) {
        flipH = parsedXfrm.data.flipH;
      }
      if (hasExplicitFlipV && parsedXfrm.data.flipV !== undefined) {
        flipV = parsedXfrm.data.flipV;
      }
    }
    const off = xfrm.child(A_NS, "off");
    const ext = xfrm.child(A_NS, "ext");
    if (off !== undefined && ext !== undefined) {
      const parsedOff = offsetEmuFragmentSchema.safeParse(
        off.attrsObject(["x", "y"]),
      );
      const parsedExt = extentEmuFragmentSchema.safeParse(
        ext.attrsObject(["cx", "cy"]),
      );
      if (!parsedOff.success || !parsedExt.success) {
        // Strip only the invalid local box so bound placeholders inherit layout/master geometry cleanly.
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "recovered",
          location: { ...location, xpath: xfrm.xpath },
          attributeOrElement: "a:xfrm",
        });
      } else {
        fallbackUnits = { w: parsedExt.data.cx, h: parsedExt.data.cy };
        localBox = {
          x: emuToPx(parsedOff.data.x),
          y: emuToPx(parsedOff.data.y),
          width: emuToPx(parsedExt.data.cx),
          height: emuToPx(parsedExt.data.cy),
        };
      }
    }
  }

  const claim = resolvePlaceholderImportClaim({
    context,
    nativeRef,
    objectKind: "text",
  });
  const layoutPlaceholder = claim.layoutPlaceholder;
  const masterPlaceholder = claim.masterPlaceholder;
  const layoutPhWidth =
    typeof layoutPlaceholder?.style?.width === "number"
      ? layoutPlaceholder.style.width
      : undefined;
  const layoutPhHeight =
    typeof layoutPlaceholder?.style?.height === "number"
      ? layoutPlaceholder.style.height
      : undefined;
  const masterPhWidth =
    typeof masterPlaceholder?.style?.width === "number"
      ? masterPlaceholder.style.width
      : undefined;
  const masterPhHeight =
    typeof masterPlaceholder?.style?.height === "number"
      ? masterPlaceholder.style.height
      : undefined;
  const inheritedWidth = layoutPhWidth ?? masterPhWidth;
  const inheritedHeight = layoutPhHeight ?? masterPhHeight;
  const inheritedPlaceholderBox =
    inheritedWidth !== undefined && inheritedHeight !== undefined
      ? { width: inheritedWidth, height: inheritedHeight }
      : undefined;
  const effectiveFallbackUnits =
    localBox === undefined && inheritedPlaceholderBox !== undefined
      ? {
          w: Math.round(inheritedPlaceholderBox.width * EMU_PER_PX),
          h: Math.round(inheritedPlaceholderBox.height * EMU_PER_PX),
        }
      : fallbackUnits;

  const appearance = readSpPrAppearance(
    spPr,
    pkg,
    effectiveFallbackUnits,
    location,
    diagnostics,
    { preservePlaceholderClears: true },
  );
  const visualStyle = textBoxVisualStyle(
    appearance.style,
    appearance.borderArrows,
    appearance.geometry,
    localBox ?? inheritedPlaceholderBox,
    rotate,
    location,
    diagnostics,
  );

  const txBody = cursor.child(P_NS, "txBody");
  const imported =
    txBody === undefined
      ? undefined
      : readRichTextBody(txBody, part, slideIndex, diagnostics, undefined, {
          allowShadowNone: true,
        });

  if (!claim.bound) {
    const resolvedBox = resolveUnboundPlaceholderBox({
      inheritanceContext: claim.inheritanceContext,
      ...(localBox === undefined ? {} : { localBox }),
      requireHeight: false,
    });
    if (resolvedBox === undefined) {
      emitPlaceholderUnbindDiagnostic({
        diagnostics,
        location: { ...location, xpath: cursor.xpath },
        retainedAs: "omitted",
      });
      return { diagnostics };
    }

    const freeVisualStyle = materializeUnboundVisualStyle({
      inheritanceContext: claim.inheritanceContext,
      localVisualStyle: {
        ...visualStyle,
        ...(flipH === undefined ? {} : { flipH }),
        ...(flipV === undefined ? {} : { flipV }),
      },
      ...(appearance.geometry === undefined
        ? {}
        : { localGeometry: appearance.geometry }),
      boxSize: {
        width: resolvedBox.width,
        height: resolvedBox.height ?? 100,
      },
    });
    const hasText = imported?.importedParagraphs.some(({ runs }) =>
      runs.some((run) => run.kind === "slide-number" || run.text.length > 0),
    );
    if (!hasText && !hasVisibleBoxStyle(freeVisualStyle)) {
      emitPlaceholderUnbindDiagnostic({
        diagnostics,
        location: { ...location, xpath: cursor.xpath },
        retainedAs: "omitted",
      });
      return { diagnostics };
    }
    const baseTextStyle = stripPlaceholderClearSentinels({
      ...resolvePlaceholderBaseTextStyle(
        claim.inheritanceContext,
        imported?.boxStyle,
      ),
    });

    const pickParagraphStyle = (
      source: Readonly<Record<string, unknown>>,
    ): ParagraphStyle => {
      const picked: Record<string, unknown> = {};
      for (const [k, v] of Object.entries(source)) {
        if (v !== undefined && paragraphStyleKeys.has(k)) {
          picked[k] = v;
        }
      }
      const cleaned = stripPlaceholderClearSentinels(picked);
      const parsed = paragraphStyleSchema.safeParse(cleaned);
      return parsed.success ? parsed.data : {};
    };

    const importedParagraphs = imported?.importedParagraphs ?? [];
    const p0 =
      importedParagraphs.length === 1 ? importedParagraphs[0]! : undefined;
    const p0LevelRaw =
      p0 === undefined
        ? undefined
        : resolvePlaceholderLevelTextStyle(
            claim.inheritanceContext,
            p0.level0 ?? 0,
            p0.style,
          );
    const p0Level =
      p0LevelRaw !== undefined && p0?.buNone
        ? { ...p0LevelRaw, list: undefined }
        : p0LevelRaw;

    let freeSingleText: string | undefined;
    let freeParagraphs: readonly ImportedParagraph[] | undefined;
    let extraFlatStyle: Record<string, unknown> = {};

    const singlePlainRun =
      p0 !== undefined &&
      p0.runs.length === 1 &&
      p0.runs[0]!.kind === "text" &&
      p0.runs[0]!.style.baselineShift === undefined
        ? p0.runs[0]!
        : undefined;

    if (
      p0 !== undefined &&
      singlePlainRun !== undefined &&
      p0Level?.list === undefined
    ) {
      const { baselineShift: _b, ...runRest } = singlePlainRun.style;
      extraFlatStyle = {
        ...pickParagraphStyle(p0Level ?? {}),
        ...runRest,
      };
      freeSingleText = singlePlainRun.text;
    } else if (
      p0 !== undefined &&
      p0.runs.length === 0 &&
      p0Level?.list === undefined
    ) {
      extraFlatStyle = pickParagraphStyle(p0Level ?? {});
    } else if (importedParagraphs.length > 0) {
      freeParagraphs = importedParagraphs.map((para) => {
        const rawLvl = resolvePlaceholderLevelTextStyle(
          claim.inheritanceContext,
          para.level0 ?? 0,
          para.style,
        );
        const lvl = para.buNone ? { ...rawLvl, list: undefined } : rawLvl;
        return {
          runs: para.runs,
          style: pickParagraphStyle(lvl),
        };
      });
    }

    const combinedFreeStyle: Record<string, unknown> =
      stripPlaceholderClearSentinels({
        ...baseTextStyle,
        ...extraFlatStyle,
        ...freeVisualStyle,
        position: "absolute",
        left: resolvedBox.x,
        top: resolvedBox.y,
        width: resolvedBox.width,
        ...(resolvedBox.height === undefined
          ? {}
          : { height: resolvedBox.height }),
      });
    const parsedFreeStyle = textBoxStyleSchema.safeParse(combinedFreeStyle);
    let validatedFreeStyle: TextDeclarationProps["style"] | undefined;
    if (parsedFreeStyle.success) {
      validatedFreeStyle = parsedFreeStyle.data;
    } else {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "recovered",
        location: { ...location, xpath: cursor.xpath },
        attributeOrElement: "p:sp",
        rawValue: parsedFreeStyle.error.issues[0]?.message ?? "invalid style",
      });
      validatedFreeStyle = {
        position: "absolute",
        left: resolvedBox.x,
        top: resolvedBox.y,
        width: resolvedBox.width,
        ...(resolvedBox.height === undefined
          ? {}
          : { height: resolvedBox.height }),
      };
    }

    const freeNode = createTextNode({
      ...(objectName === undefined ? {} : { name: objectName }),
      ...(link === undefined ? {} : { link }),
      style: validatedFreeStyle,
    });
    if (freeSingleText !== undefined) {
      freeNode.content(freeSingleText);
    } else if (freeParagraphs !== undefined) {
      populateRichTextNode(freeNode, freeParagraphs);
    }
    attachDeferredSlideLink(freeNode, deferredSlideLink, context);
    emitPlaceholderUnbindDiagnostic({
      diagnostics,
      location: { ...location, xpath: cursor.xpath },
      retainedAs: "text",
    });
    return { node: freeNode, diagnostics };
  }

  const { boxStyle, singleText, paragraphsToPopulate } =
    flattenImportedTextBody(imported, visualStyle);

  const combinedStyle: NonNullable<TextDeclarationProps["style"]> = {
    ...(localBox === undefined
      ? {}
      : {
          position: "absolute",
          left: localBox.x,
          top: localBox.y,
          width: localBox.width,
          height: localBox.height,
        }),
    ...(flipH === undefined ? {} : { flipH }),
    ...(flipV === undefined ? {} : { flipV }),
    ...boxStyle,
  };

  let validatedStyle: TextDeclarationProps["style"] | undefined;
  if (Object.keys(combinedStyle).length > 0) {
    const parsedStyle = placeholderStyleSchema.safeParse(combinedStyle);
    if (parsedStyle.success) {
      validatedStyle = parsedStyle.data;
    } else {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "recovered",
        location: { ...location, xpath: cursor.xpath },
        attributeOrElement: "p:sp",
        rawValue: parsedStyle.error.issues[0]?.message ?? "invalid style",
      });
    }
  }

  const props: TextDeclarationProps = {
    ...(objectName === undefined ? {} : { name: objectName }),
    ...(link === undefined ? {} : { link }),
    placeholder: claim.key,
    ...(validatedStyle === undefined ? {} : { style: validatedStyle }),
  };

  const node = createTextNode(props);
  if (singleText !== undefined) {
    node.content(singleText);
  } else if (paragraphsToPopulate !== undefined) {
    populateRichTextNode(node, paragraphsToPopulate);
  }

  attachDeferredSlideLink(node, deferredSlideLink, context);
  return { node, diagnostics };
}

export const textBoxImportHandler: ShapeTreeImportHandler = {
  target: "shape-tree",
  localName: "sp",
  matches: (cursor) =>
    isTextBoxSpElement(cursor) && !isPlaceholderSpElement(cursor),
  read: readTextBoxSp,
  groupMember: true,
};

export const textPlaceholderImportHandler: ShapeTreeImportHandler = {
  target: "shape-tree",
  localName: "sp",
  matches: isTextPlaceholderSpElement,
  read: readTextPlaceholderSp,
};
