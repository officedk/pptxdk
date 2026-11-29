import { z } from "zod";

import {
  getGeometryConnectionSiteCount,
  type Geometry,
} from "#/capabilities/shared/geometry.ts";
import { readNonVisualCommonProperties } from "#/capabilities/shared/identity.ts";
import {
  attachDeferredSlideLink,
  consumeNonPlaceholderNvPr,
} from "#/capabilities/shared/identity.ts";
import { isLineNormalizedSpElement } from "#/capabilities/shared/line-match.ts";
import {
  readSpPrAppearance,
  type ImportedTransform,
} from "#/capabilities/shared/visual.ts";
import type { ColorValue } from "#/kernel/capability.ts";
import type { CommonNode } from "#/kernel/document.ts";
import {
  A_NS,
  P_NS,
  allocateScopedAuthorId,
  ooxmlNonNegativeIntSchema,
  ooxmlPositiveIntSchema,
  readDrawingColor,
  readTransformXml,
  type ImportDiagnostic,
  type ImportLocation,
  type ScopeConnectorResolutionContext,
  type ShapeTreeImportContext,
  type ShapeTreeImportHandler,
  type ShapeTreeImportOutcome,
} from "#/kernel/pptx-read/index.ts";
import type { BoxCoordinateMapper } from "#/kernel/pptx-read/mechanism.ts";
import type { XmlElementCursor } from "#/kernel/pptx-read/xml-reader.ts";
import { pxToEmu } from "#/kernel/pptx-write/xml.ts";

import {
  createLineNode,
  type LineAdjust,
  type LineDeclarationProps,
  type LineEndpoint,
  type LinePort,
  type LineRouting,
  type LineStrokeValue,
  type LineStyle,
} from "./line-declaration.ts";

export type LineBoxCoordinateMapper = BoxCoordinateMapper;

const connectionAttrSchema = z.object({
  id: ooxmlPositiveIntSchema,
  idx: ooxmlNonNegativeIntSchema,
});

function readStyleLnRefColor(
  parentCursor: XmlElementCursor,
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
): ColorValue | undefined {
  const styleCursor = parentCursor.child(P_NS, "style");
  if (styleCursor === undefined) return undefined;
  const lnRef = styleCursor.child(A_NS, "lnRef");
  let lnColor: ColorValue | undefined;
  if (lnRef !== undefined) {
    const idxStr = lnRef.attr("idx") ?? "0";
    const parsedColor = readDrawingColor(lnRef, location, diagnostics);
    if (idxStr !== "0") {
      lnColor = parsedColor;
    }
  }
  styleCursor.suppressUnconsumed();
  return lnColor;
}

function mapLineGeometry(
  geometry: ReturnType<typeof readSpPrAppearance>["geometry"],
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
): {
  readonly routing: LineRouting;
  readonly adjust?: LineAdjust;
  readonly invertFlipV: boolean;
} {
  if (geometry === undefined) {
    return { routing: "straight", invertFlipV: false };
  }
  if (typeof geometry !== "string" && geometry.type === "custom") {
    diagnostics.push({
      code: "compatibility-fallback",
      category: "unsupported",
      disposition: "fallback",
      location,
      preferredMechanism: "custom-geometry-connector",
      selectedFallback: "line",
      loss: { lost: "native-mechanism", retainedAs: "line" },
    });
    return { routing: "straight", invertFlipV: false };
  }
  const name = typeof geometry === "string" ? geometry : geometry.name;
  const rawAdjust = typeof geometry === "string" ? undefined : geometry.adjust;

  if (name === "line" || name === "straightConnector1") {
    return { routing: "straight", invertFlipV: false };
  }
  if (name === "lineInv") {
    return { routing: "straight", invertFlipV: true };
  }
  if (name.startsWith("bentConnector") || name.startsWith("curvedConnector")) {
    const routing: LineRouting = name.startsWith("bentConnector")
      ? "elbow"
      : "curved";
    if (name.endsWith("2")) {
      return { routing, adjust: {}, invertFlipV: false };
    }
    const adjust: LineAdjust = {
      ...(rawAdjust?.["adj1"] === undefined ? {} : { adj1: rawAdjust["adj1"] }),
      ...(rawAdjust?.["adj2"] === undefined || name.endsWith("3")
        ? {}
        : { adj2: rawAdjust["adj2"] }),
      ...(rawAdjust?.["adj3"] === undefined || !name.endsWith("5")
        ? {}
        : { adj3: rawAdjust["adj3"] }),
    };
    return {
      routing,
      ...(Object.keys(adjust).length === 0 ? {} : { adjust }),
      invertFlipV: false,
    };
  }

  diagnostics.push({
    code: "compatibility-fallback",
    category: "unsupported",
    disposition: "fallback",
    location,
    preferredMechanism: `preset:${name}`,
    selectedFallback: "line",
    loss: { lost: "native-mechanism", retainedAs: "line" },
  });
  return { routing: "straight", invertFlipV: false };
}

function readEndpointRef(
  cNvCxnSpPr: XmlElementCursor,
  tagName: "stCxn" | "endCxn",
  location: ImportLocation,
  diagnostics: ImportDiagnostic[],
): { readonly id: number; readonly idx: number } | undefined {
  const el = cNvCxnSpPr.child(A_NS, tagName);
  if (el === undefined) return undefined;
  const raw = el.attrsObject(["id", "idx"]);
  const parsed = connectionAttrSchema.safeParse(raw);
  if (!parsed.success) {
    diagnostics.push({
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "omitted",
      location: { ...location, xpath: el.xpath },
      attributeOrElement: `a:${tagName}`,
      rawValue: JSON.stringify(raw),
    });
    return undefined;
  }
  return parsed.data;
}

function indexToPort(idx: number): LinePort {
  switch (idx) {
    case 0:
      return "top";
    case 1:
      return "left";
    case 2:
      return "bottom";
    case 3:
      return "right";
    default:
      return idx;
  }
}

function buildLineNodeFromSpPr(args: {
  readonly context: ShapeTreeImportContext;
  readonly spPr: XmlElementCursor;
  readonly lnRefColor: ColorValue | undefined;
  readonly objectId: number | undefined;
  readonly objectName: string | undefined;
  readonly link: LineDeclarationProps["link"] | undefined;
  readonly mapBox?: LineBoxCoordinateMapper;
  readonly diagnostics: ImportDiagnostic[];
}):
  | {
      readonly node: CommonNode;
      readonly mappedBox: {
        readonly x: number;
        readonly y: number;
        readonly width: number;
        readonly height: number;
      };
      readonly flipH: boolean;
      readonly flipV: boolean;
      readonly rotate: number | undefined;
    }
  | undefined {
  const {
    context,
    spPr,
    lnRefColor,
    objectId,
    objectName,
    link,
    mapBox,
    diagnostics,
  } = args;
  const location: ImportLocation = {
    part: context.part,
    slideIndex: context.slideIndex,
    ...(objectId === undefined ? {} : { objectId }),
    ...(objectName === undefined ? {} : { objectName }),
  };

  let transform: ImportedTransform | undefined;
  const xfrmCursor = spPr.child(A_NS, "xfrm");
  if (xfrmCursor !== undefined) {
    transform = readTransformXml(xfrmCursor, location, diagnostics, {
      allowSingleZeroExtent: true,
    });
  } else {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { ...location, xpath: spPr.xpath },
    });
  }
  if (transform === undefined) return undefined;

  const appearance = readSpPrAppearance(
    spPr,
    context.package,
    { w: transform.cxEmu, h: transform.cyEmu },
    location,
    diagnostics,
  );

  const mappedBox = mapBox
    ? mapBox({
        x: transform.x,
        y: transform.y,
        width: transform.width,
        height: transform.height,
      })
    : {
        x: transform.x,
        y: transform.y,
        width: transform.width,
        height: transform.height,
      };

  const { routing, adjust, invertFlipV } = mapLineGeometry(
    appearance.geometry,
    { ...location, xpath: spPr.xpath },
    diagnostics,
  );
  const effectiveFlipH = transform.flipH === true;
  const effectiveFlipV = invertFlipV
    ? transform.flipV !== true
    : transform.flipV === true;

  const rawBorder = appearance.style.border;
  const borderArrows = appearance.borderArrows;
  let stroke: LineStrokeValue | undefined;
  if (rawBorder === "none") {
    stroke = "none";
  } else if (rawBorder !== undefined) {
    stroke = {
      color: rawBorder.color,
      ...(rawBorder.width === undefined ? {} : { width: rawBorder.width }),
      ...(rawBorder.style === undefined ? {} : { style: rawBorder.style }),
      ...(borderArrows?.startArrow === undefined
        ? {}
        : { startArrow: borderArrows.startArrow }),
      ...(borderArrows?.endArrow === undefined
        ? {}
        : { endArrow: borderArrows.endArrow }),
    };
  } else if (lnRefColor !== undefined) {
    stroke = { color: lnRefColor, width: 1, style: "solid" };
  } else {
    stroke = "none";
  }

  const lineStyle: LineStyle = {
    position: "absolute",
    left: mappedBox.x,
    top: mappedBox.y,
    width: mappedBox.width,
    height: mappedBox.height,
    ...(transform.rotate === undefined ? {} : { rotate: transform.rotate }),
    ...(effectiveFlipH ? { flipH: true } : {}),
    ...(effectiveFlipV ? { flipV: true } : {}),
    ...(appearance.style.boxShadow === undefined
      ? {}
      : { boxShadow: appearance.style.boxShadow }),
  };

  const props: LineDeclarationProps = {
    ...(objectName === undefined ? {} : { name: objectName }),
    ...(link === undefined ? {} : { link }),
    ...(routing === "straight" ? {} : { routing }),
    ...(adjust === undefined ? {} : { adjust }),
    stroke,
    style: lineStyle,
  };

  return {
    node: createLineNode(props),
    mappedBox,
    flipH: effectiveFlipH,
    flipV: effectiveFlipV,
    rotate: transform.rotate,
  };
}

/** Imports `<p:cxnSp>` connectors and restores `from`/`to` endpoints when targets resolve in scope. */
export function readLineCxnSp(
  context: ShapeTreeImportContext,
  mapBox?: LineBoxCoordinateMapper,
): ShapeTreeImportOutcome {
  const { cursor, part, slideIndex } = context;
  const diagnostics: ImportDiagnostic[] = [];

  const nvCxnSpPr = cursor.child(P_NS, "nvCxnSpPr");
  if (nvCxnSpPr === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part, xpath: cursor.xpath, slideIndex },
    });
    return { diagnostics };
  }

  const cNvPr = nvCxnSpPr.child(P_NS, "cNvPr");
  const { objectId, objectName, link, deferredSlideLink } =
    readNonVisualCommonProperties(cNvPr, context, diagnostics);

  const location: ImportLocation = {
    part,
    slideIndex,
    ...(objectId === undefined ? {} : { objectId }),
    ...(objectName === undefined ? {} : { objectName }),
  };

  const cNvCxnSpPr = nvCxnSpPr.child(P_NS, "cNvCxnSpPr");
  const stCxn =
    cNvCxnSpPr === undefined
      ? undefined
      : readEndpointRef(cNvCxnSpPr, "stCxn", location, diagnostics);
  const endCxn =
    cNvCxnSpPr === undefined
      ? undefined
      : readEndpointRef(cNvCxnSpPr, "endCxn", location, diagnostics);
  cNvCxnSpPr?.suppressUnconsumed();
  consumeNonPlaceholderNvPr(nvCxnSpPr);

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

  const lnRefColor = readStyleLnRefColor(cursor, location, diagnostics);
  const built = buildLineNodeFromSpPr({
    context,
    spPr,
    lnRefColor,
    objectId,
    objectName,
    link,
    ...(mapBox === undefined ? {} : { mapBox }),
    diagnostics,
  });
  if (built === undefined) {
    return { diagnostics };
  }

  attachDeferredSlideLink(built.node, deferredSlideLink, context);

  if (
    (stCxn !== undefined || endCxn !== undefined) &&
    context.registerDeferredConnector !== undefined
  ) {
    const { node, mappedBox, flipH, flipV, rotate } = built;
    const startPt = {
      x: flipH ? mappedBox.x + mappedBox.width : mappedBox.x,
      y: flipV ? mappedBox.y + mappedBox.height : mappedBox.y,
    };
    const endPt = {
      x: flipH ? mappedBox.x : mappedBox.x + mappedBox.width,
      y: flipV ? mappedBox.y : mappedBox.y + mappedBox.height,
    };

    context.registerDeferredConnector(
      (scopeCtx: ScopeConnectorResolutionContext) => {
        const emitFallbackDiagnostic = (): void => {
          scopeCtx.diagnostics.push({
            code: "compatibility-fallback",
            category: "unsupported",
            disposition: "fallback",
            location: { ...location, xpath: cursor.xpath },
            preferredMechanism: "connector-anchor",
            selectedFallback: "line",
            loss: { lost: "native-mechanism", retainedAs: "line" },
          });
        };

        if (
          (rotate !== undefined && rotate !== 0) ||
          (pxToEmu(mappedBox.width) === 0 && pxToEmu(mappedBox.height) === 0)
        ) {
          emitFallbackDiagnostic();
          return;
        }

        const targetSiteCount = (target: CommonNode): number =>
          target.type === "shape"
            ? getGeometryConnectionSiteCount(
                target.props["geometry"] as Geometry | undefined,
              )
            : 4;

        const resolveImportedSide = (
          cxn: { readonly id: number; readonly idx: number } | undefined,
          fallbackPoint: { readonly x: number; readonly y: number },
        ): LineEndpoint | undefined => {
          if (cxn === undefined) {
            return { x: fallbackPoint.x, y: fallbackPoint.y };
          }
          const target = scopeCtx.scopeObjectsBySpid.get(cxn.id);
          if (target === undefined || target === node) return undefined;
          if (cxn.idx < 0 || cxn.idx >= targetSiteCount(target)) {
            return undefined;
          }
          let targetId =
            typeof target.props["id"] === "string" &&
            target.props["id"].trim().length > 0
              ? target.props["id"]
              : undefined;
          if (targetId === undefined) {
            const targetName =
              typeof target.props["name"] === "string"
                ? target.props["name"]
                : undefined;
            targetId = allocateScopedAuthorId(
              targetName,
              scopeCtx.usedAuthorIds,
              `obj-${cxn.id}`,
            );
            target.set({ id: targetId });
          }
          return {
            id: targetId,
            port: indexToPort(cxn.idx),
          };
        };

        const fromEndpoint = resolveImportedSide(stCxn, startPt);
        const toEndpoint = resolveImportedSide(endCxn, endPt);
        if (fromEndpoint === undefined || toEndpoint === undefined) {
          emitFallbackDiagnostic();
          return;
        }

        node.style({
          position: undefined,
          left: undefined,
          top: undefined,
          width: undefined,
          height: undefined,
          flipH: undefined,
          flipV: undefined,
          rotate: undefined,
        });
        node.set({
          from: fromEndpoint,
          to: toEndpoint,
        });
      },
    );
  }

  return { node: built.node, diagnostics };
}

/** Normalizes no-fill, no-text `line` / `lineInv` / `*Connector*` `<p:sp>` elements into `<Line>`. */
export function readLineSp(
  context: ShapeTreeImportContext,
  mapBox?: LineBoxCoordinateMapper,
): ShapeTreeImportOutcome {
  const { cursor, part, slideIndex } = context;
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
  const cNvSpPr = nvSpPr.child(P_NS, "cNvSpPr");
  cNvSpPr?.consumeAttr("txBox");
  consumeNonPlaceholderNvPr(nvSpPr);

  const location: ImportLocation = {
    part,
    slideIndex,
    ...(objectId === undefined ? {} : { objectId }),
    ...(objectName === undefined ? {} : { objectName }),
  };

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

  const lnRefColor = readStyleLnRefColor(cursor, location, diagnostics);
  const txBody = cursor.child(P_NS, "txBody");
  txBody?.suppressUnconsumed();

  const built = buildLineNodeFromSpPr({
    context,
    spPr,
    lnRefColor,
    objectId,
    objectName,
    link,
    ...(mapBox === undefined ? {} : { mapBox }),
    diagnostics,
  });
  if (built === undefined) {
    return { diagnostics };
  }
  attachDeferredSlideLink(built.node, deferredSlideLink, context);
  return { node: built.node, diagnostics };
}

export const connectorLineImportHandler: ShapeTreeImportHandler = {
  target: "shape-tree",
  localName: "cxnSp",
  read: (context) => readLineCxnSp(context, context.mapBox),
  groupMember: true,
};

export const presetLineShapeImportHandler: ShapeTreeImportHandler = {
  target: "shape-tree",
  localName: "sp",
  matches: isLineNormalizedSpElement,
  read: (context) => readLineSp(context, context.mapBox),
  groupMember: true,
};
