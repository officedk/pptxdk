import { setImmediate } from "node:timers/promises";

import { z } from "zod";

import {
  allocateScopedAuthorId,
  appendUnconsumedDiagnostics,
  consumeCommonSlideCreationId,
  readShapeTreeItems,
  importMastersAndLayouts,
} from "#/import/masters.ts";
import { readMediaTiming } from "#/import/media-timing.ts";
import { inspectNotesAndHandoutMasters } from "#/import/notes-masters.ts";
import type {
  MasterPlaceholderMap,
  MasterTextStyles,
  NativeColorSlot,
  PlaceholderMap,
  RegisteredCapabilityModule,
  SlideCapabilityModule,
} from "#/kernel/capability.ts";
import { createContainerSlotRegistry } from "#/kernel/container-slots.ts";
import {
  type CommonNode,
  type SlideLayoutContainer,
  createDeckNode,
  createSlideNode,
} from "#/kernel/document.ts";
import {
  createMorphScope,
  type ColorMapOverride,
  type MorphKey,
  type ThemeOverride,
} from "#/kernel/index.ts";
import {
  importOptionsSchema,
  type ImportDiagnostic,
  type ImportOptions,
  type ImportReport,
} from "#/kernel/pptx-read/diagnostics.ts";
import type {
  DeckImportHandler,
  DeferredSlideLink,
  PlaceholderDecorationReader,
  ImportMechanismHandler,
  OmittedSlideObjectInfo,
  ShapeTreeImportHandler,
  SlideImportHandler,
} from "#/kernel/pptx-read/mechanism.ts";
import {
  P_NS,
  REL_SLIDE,
  REL_SLIDE_LAYOUT,
  REL_THEME_OVERRIDE,
  R_NS,
  emuToPx,
} from "#/kernel/pptx-read/namespaces.ts";
import {
  openPptxPackage,
  resolvePartPath,
  type ParsedRelationshipEntry,
  type PptxPackage,
} from "#/kernel/pptx-read/opc.ts";
import { buildRelationshipIndex } from "#/kernel/pptx-read/resources.ts";
import {
  readColorMapOverride,
  readThemeOverridePart,
} from "#/kernel/pptx-read/themes.ts";
import {
  extentEmuFragmentSchema,
  ooxmlBoolSchema,
  ooxmlIntSchema,
} from "#/kernel/pptx-read/xml-fragments.ts";
import {
  MalformedXmlPartError,
  XmlElementCursor,
  parseXmlPart,
} from "#/kernel/pptx-read/xml-reader.ts";

export type ImportResult = {
  readonly document: CommonNode;
  readonly report: ImportReport;
};

const defaultSlideWidthPx = 960;
const defaultSlideHeightPx = 540;

const minimumSlideSizeEmu = 914_400;
const maximumSlideSizeEmu = 51_206_400;

const slideSizeFragmentSchema = extentEmuFragmentSchema
  .extend({
    type: z.string().optional(),
  })
  .refine(
    (value) =>
      value.cx >= minimumSlideSizeEmu &&
      value.cx <= maximumSlideSizeEmu &&
      value.cy >= minimumSlideSizeEmu &&
      value.cy <= maximumSlideSizeEmu,
  );

const slideShowAttrSchema = z.object({
  show: ooxmlBoolSchema.optional(),
  showMasterPhAnim: ooxmlBoolSchema.optional(),
  showMasterSp: ooxmlBoolSchema.optional(),
});

type RegisteredImportHandlers = {
  readonly shapeTree: readonly ShapeTreeImportHandler[];
  readonly readsFooterPlaceholders: boolean;
  readonly literalMorphNames: ReadonlySet<string>;
  readonly slide: readonly SlideImportHandler[];
  readonly deck: readonly DeckImportHandler[];
};

const importHandlerTargets = {
  "shape-tree": true,
  slide: true,
  deck: true,
  "text-inline": true,
} satisfies Readonly<Record<ImportMechanismHandler["target"], boolean>>;

function isImportMechanismHandler(
  value: unknown,
): value is ImportMechanismHandler {
  if (typeof value !== "object" || value === null || !("target" in value)) {
    return false;
  }
  const target = (value as { readonly target?: unknown }).target;
  return (
    typeof target === "string" && Object.hasOwn(importHandlerTargets, target)
  );
}

function collectHandlers(
  capabilities: readonly RegisteredCapabilityModule[],
): RegisteredImportHandlers {
  const shapeTree: ShapeTreeImportHandler[] = [];
  const slide: SlideImportHandler[] = [];
  const deck: DeckImportHandler[] = [];
  const slideModules = capabilities.filter(
    (mod): mod is SlideCapabilityModule => "bindSlide" in mod,
  );
  const readsFooterPlaceholders =
    createContainerSlotRegistry(slideModules).owners.master.has(
      "footerPlaceholders",
    );
  const literalMorphNames = new Set<string>();
  for (const mod of capabilities) {
    if (!("mechanisms" in mod) || mod.mechanisms === undefined) continue;
    for (const mechanism of mod.mechanisms) {
      if (!isImportMechanismHandler(mechanism.import)) continue;
      const handler = mechanism.import;
      switch (handler.target) {
        case "shape-tree":
          shapeTree.push(handler);
          if (handler.importsMorphName === false)
            literalMorphNames.add(mod.declaration);
          break;
        case "slide":
          slide.push(handler);
          break;
        case "deck":
          deck.push(handler);
          break;
        case "text-inline":
          // Consumed directly by rich-text paragraph readers inside shape-tree/slide mechanisms.
          break;
        default: {
          const exhaustive: never = handler;
          throw new Error(
            `Unsupported import handler target: ${String(exhaustive)}`,
          );
        }
      }
    }
  }
  return { shapeTree, slide, deck, readsFooterPlaceholders, literalMorphNames };
}

function consumePresentationHeaderBoilerplate(
  presCursor: XmlElementCursor,
): void {
  const notesSz = presCursor.child(P_NS, "notesSz");
  if (notesSz !== undefined) {
    notesSz.consumeAttr("cx");
    notesSz.consumeAttr("cy");
  }
}

function readSlideSize(
  presCursor: XmlElementCursor,
  diagnostics: ImportDiagnostic[],
): { readonly width: number; readonly height: number } {
  const sldSz = presCursor.child(P_NS, "sldSz");
  if (sldSz === undefined) {
    return { width: defaultSlideWidthPx, height: defaultSlideHeightPx };
  }
  const raw = sldSz.attrsObject(["cx", "cy", "type"]);
  const parsed = slideSizeFragmentSchema.safeParse(raw);
  if (!parsed.success) {
    diagnostics.push({
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "recovered",
      location: { part: presCursor.part, xpath: sldSz.xpath },
      attributeOrElement: "p:sldSz",
      rawValue: JSON.stringify(raw),
    });
    return { width: defaultSlideWidthPx, height: defaultSlideHeightPx };
  }
  return {
    width: emuToPx(parsed.data.cx),
    height: emuToPx(parsed.data.cy),
  };
}

function applyNativeMorphToken(
  node: CommonNode,
  slidePartPath: string,
  slideIndex: number,
  morphScope: ReturnType<typeof createMorphScope>,
  morphHandleByToken: Map<string, MorphKey>,
  usedSlideMorphTokens: Set<string>,
  diagnostics: ImportDiagnostic[],
): void {
  const rawName = node.props["name"];
  if (typeof rawName !== "string" || !rawName.startsWith("!!")) return;
  const token = rawName.slice(2);
  if (token.trim() === "") return;
  if (usedSlideMorphTokens.has(token)) {
    diagnostics.push({
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "recovered",
      location: { part: slidePartPath, slideIndex },
      attributeOrElement: "p:cNvPr/@name",
      rawValue: rawName,
    });
    return;
  }
  usedSlideMorphTokens.add(token);
  let handle = morphHandleByToken.get(token);
  if (handle === undefined) {
    handle = morphScope.handle(token);
    morphHandleByToken.set(token, handle);
  }
  node.set({ name: undefined, morphKey: handle });
}
function readSlidePart(
  pkg: PptxPackage,
  slidePartPath: string,
  slideIndex: number,
  usedSlideIds: Set<string>,
  layoutNodeByPartPath: ReadonlyMap<string, SlideLayoutContainer>,
  clrMapByLayoutPartPath: ReadonlyMap<
    string,
    Readonly<Record<string, NativeColorSlot>>
  >,
  decorationsByLayout: ReadonlyMap<string, PlaceholderDecorationReader>,
  handlers: RegisteredImportHandlers,
  registerDeferredSlideLink: (link: DeferredSlideLink) => void,
  morphScope: ReturnType<typeof createMorphScope>,
  morphHandleByToken: Map<string, MorphKey>,
  slideDimensions: { readonly width: number; readonly height: number },
  diagnostics: ImportDiagnostic[],
): { readonly node: CommonNode; readonly slideId: string } | undefined {
  const xmlText = pkg.readTextPart(slidePartPath);
  if (xmlText === undefined) return undefined;

  let slideEl: ReturnType<typeof parseXmlPart>;
  try {
    slideEl = parseXmlPart(slidePartPath, xmlText);
  } catch {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: {
        part: slidePartPath,
        slideIndex,
      },
    });
    return undefined;
  }

  if (
    (slideEl.namespaceURI ?? "") !== P_NS ||
    (slideEl.localName ?? slideEl.tagName) !== "sld"
  ) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part: slidePartPath, slideIndex },
    });
    return undefined;
  }

  const relIndex = buildRelationshipIndex(pkg, slidePartPath);
  diagnostics.push(...relIndex.diagnostics);

  const slideCursor = XmlElementCursor.createRoot(
    slideEl,
    slidePartPath,
    "/p:sld",
  );
  const rawShow = slideCursor.attrsObject([
    "show",
    "showMasterPhAnim",
    "showMasterSp",
  ]);
  const parsedShow = slideShowAttrSchema.safeParse(rawShow);
  let hidden = false;
  let showMasterPlaceholderAnimations: boolean | undefined;
  let showMasterShapes: boolean | undefined;
  if (!parsedShow.success) {
    const singleShow = ooxmlBoolSchema.safeParse(rawShow["show"]);
    if (rawShow["show"] !== undefined) {
      if (!singleShow.success) {
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "recovered",
          location: {
            part: slidePartPath,
            xpath: `${slideCursor.xpath}/@show`,
            slideIndex,
          },
          attributeOrElement: "@show",
          rawValue: rawShow["show"],
        });
      } else if (!singleShow.data) {
        hidden = true;
      }
    }
    const singlePhAnim = ooxmlBoolSchema.safeParse(rawShow["showMasterPhAnim"]);
    if (rawShow["showMasterPhAnim"] !== undefined) {
      if (!singlePhAnim.success) {
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "recovered",
          location: {
            part: slidePartPath,
            xpath: `${slideCursor.xpath}/@showMasterPhAnim`,
            slideIndex,
          },
          attributeOrElement: "@showMasterPhAnim",
          rawValue: rawShow["showMasterPhAnim"],
        });
      } else {
        showMasterPlaceholderAnimations = singlePhAnim.data;
      }
    }
    const singleShowMasterSp = ooxmlBoolSchema.safeParse(
      rawShow["showMasterSp"],
    );
    if (rawShow["showMasterSp"] !== undefined) {
      if (!singleShowMasterSp.success) {
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "recovered",
          location: {
            part: slidePartPath,
            xpath: `${slideCursor.xpath}/@showMasterSp`,
            slideIndex,
          },
          attributeOrElement: "@showMasterSp",
          rawValue: rawShow["showMasterSp"],
        });
      } else {
        showMasterShapes = singleShowMasterSp.data;
      }
    }
  } else {
    if (parsedShow.data.show === false) hidden = true;
    showMasterPlaceholderAnimations = parsedShow.data.showMasterPhAnim;
    showMasterShapes = parsedShow.data.showMasterSp;
  }

  const cSld = slideCursor.child(P_NS, "cSld");
  if (cSld === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part: slidePartPath, xpath: slideCursor.xpath, slideIndex },
    });
    return undefined;
  }
  consumeCommonSlideCreationId(cSld);

  const slideRels = pkg.readRelationships(slidePartPath);
  diagnostics.push(...slideRels.diagnostics);
  const layoutRel = slideRels.entries.find(
    (entry) =>
      entry.Type === REL_SLIDE_LAYOUT && entry.TargetMode !== "External",
  );
  const resolvedLayoutPath =
    layoutRel === undefined
      ? undefined
      : resolvePartPath(slidePartPath, layoutRel.Target);
  const layoutNode =
    resolvedLayoutPath === undefined
      ? undefined
      : layoutNodeByPartPath.get(resolvedLayoutPath);
  const layoutPlaceholders = layoutNode?.props["placeholders"] as
    | PlaceholderMap
    | undefined;
  const masterPlaceholders = layoutNode?.parent?.props["placeholders"] as
    | MasterPlaceholderMap
    | undefined;
  const masterTextStyles = layoutNode?.parent?.props["textStyles"] as
    | MasterTextStyles
    | undefined;
  const placeholderDecorations =
    resolvedLayoutPath === undefined
      ? undefined
      : decorationsByLayout.get(resolvedLayoutPath);
  const layoutClrMap =
    resolvedLayoutPath === undefined
      ? undefined
      : clrMapByLayoutPartPath.get(resolvedLayoutPath);

  const clrMapOvr = slideCursor.child(P_NS, "clrMapOvr");
  let colorMapOverride: ColorMapOverride | undefined;
  if (clrMapOvr !== undefined) {
    const parsedOvr = readColorMapOverride(
      clrMapOvr,
      slidePartPath,
      slideIndex,
      diagnostics,
    );
    if (parsedOvr !== undefined && parsedOvr !== "master") {
      colorMapOverride = parsedOvr;
    }
  }

  let themeOverride: ThemeOverride | undefined;
  const themeOverrideRel = slideRels.entries.find(
    (entry) =>
      entry.Type === REL_THEME_OVERRIDE && entry.TargetMode !== "External",
  );
  if (themeOverrideRel !== undefined) {
    const overridePart = resolvePartPath(
      slidePartPath,
      themeOverrideRel.Target,
    );
    if (overridePart === undefined || !pkg.hasPart(overridePart)) {
      diagnostics.push({
        code: "missing-target-part",
        category: "corrupt-input",
        disposition: "omitted",
        location: {
          part: slidePartPath,
          xpath: themeOverrideRel.xpath,
          slideIndex,
        },
        relationshipId: themeOverrideRel.Id,
        targetPart: overridePart ?? themeOverrideRel.Target,
      });
    } else {
      themeOverride = readThemeOverridePart(
        pkg,
        overridePart,
        slideIndex,
        diagnostics,
      );
    }
  }

  const rawSlideName = cSld.attr("name");
  const slideId = allocateScopedAuthorId(
    rawSlideName,
    usedSlideIds,
    `slide-${slideIndex + 1}`,
  );
  const displayName =
    rawSlideName !== undefined &&
    rawSlideName.trim().length > 0 &&
    rawSlideName !== slideId
      ? rawSlideName
      : undefined;
  const slideNode = createSlideNode({
    id: slideId,
    ...(displayName === undefined ? {} : { name: displayName }),
    ...(layoutNode === undefined ? {} : { layout: layoutNode }),
    ...(colorMapOverride === undefined ? {} : { colorMapOverride }),
    ...(themeOverride === undefined ? {} : { themeOverride }),
    ...(hidden ? { hidden: true } : {}),
    ...(showMasterPlaceholderAnimations === undefined
      ? {}
      : { showMasterPlaceholderAnimations }),
    ...(showMasterShapes === undefined ? {} : { showMasterShapes }),
  });

  const objectBySpid = new Map<number, CommonNode>();
  const omittedSpids = new Map<number, OmittedSlideObjectInfo>();
  const registerImportedObject = (spid: number, node: CommonNode): void => {
    objectBySpid.set(spid, node);
  };
  const usedSlideMorphTokens = new Set<string>();

  const spTree = cSld.child(P_NS, "spTree");
  const claimedPlaceholderKeys = new Set<string>();
  const slideImportHandlers = handlers.slide.filter(
    (handler) => handler.matches === undefined || handler.matches(slideCursor),
  );
  const mediaTiming = readMediaTiming(
    slideCursor,
    slideIndex,
    diagnostics,
    slideImportHandlers.some(
      (handler) =>
        handler.slot === "timing" && handler.readsGraphicMotion === true,
    ),
  );
  if (spTree !== undefined) {
    readShapeTreeItems({
      spTree,
      pkg,
      partPath: slidePartPath,
      slideIndex,
      relIndex,
      shapeTreeHandlers: handlers.shapeTree,
      registerDeferredSlideLink,
      registerImportedObject,
      omittedSpids,
      appendNode: (node) => {
        if (!handlers.literalMorphNames.has(node.type)) {
          applyNativeMorphToken(
            node,
            slidePartPath,
            slideIndex,
            morphScope,
            morphHandleByToken,
            usedSlideMorphTokens,
            diagnostics,
          );
        }
        slideNode.append(node);
      },
      diagnostics,
      containerNode: slideNode,
      mediaTiming: mediaTiming.bySpid,
      slideDimensions,
      claimedPlaceholderKeys,
      ...(placeholderDecorations === undefined
        ? {}
        : { placeholderDecorations }),
      ...(layoutPlaceholders === undefined ? {} : { layoutPlaceholders }),
      ...(masterPlaceholders === undefined ? {} : { masterPlaceholders }),
      ...(masterTextStyles === undefined ? {} : { masterTextStyles }),
      ...(layoutClrMap === undefined ? {} : { clrMap: layoutClrMap }),
    });
  }

  for (const slideHandler of slideImportHandlers) {
    const outcome = slideHandler.read({
      slideCursor,
      slideNode,
      part: slidePartPath,
      slideIndex,
      package: pkg,
      objectBySpid,
      omittedSpids,
      mediaTiming: mediaTiming.bySpid,
      mediaSpids: mediaTiming.mediaSpids,
      mediaTimingBranches: mediaTiming.rootBranches,
    });
    if (outcome.diagnostics !== undefined) {
      diagnostics.push(...outcome.diagnostics);
    }
  }

  appendUnconsumedDiagnostics(slideCursor, slideIndex, diagnostics);
  return { node: slideNode, slideId };
}

/**
 * Creates a Transitional PPTX importer bound to the caller's registered capability modules.
 *
 * The returned function owns OPC package traversal, XML cursor tracking, and structured diagnostics,
 * while delegating native object/slide parsing to mechanisms declared by `capabilities`.
 */
export function createImporter(
  capabilities: readonly RegisteredCapabilityModule[],
) {
  const handlers = collectHandlers(capabilities);

  return async function importPptx(
    input: Uint8Array,
    options: ImportOptions = {},
  ): Promise<ImportResult> {
    importOptionsSchema.parse(options);
    const pkg = await openPptxPackage(input, options.signal);
    return importPackage(pkg, handlers, options);
  };
}

async function importPackage(
  pkg: PptxPackage,
  handlers: RegisteredImportHandlers,
  options: ImportOptions,
): Promise<ImportResult> {
  const diagnostics: ImportDiagnostic[] = [...pkg.relDiagnostics];

  const presCursor = pkg.presentationRoot;
  consumePresentationHeaderBoilerplate(presCursor);
  const size = readSlideSize(presCursor, diagnostics);
  const deckNode = createDeckNode({
    width: size.width,
    height: size.height,
  });

  const relById = new Map<string, ParsedRelationshipEntry>();
  for (const rel of pkg.presentationRels) {
    relById.set(rel.Id, rel);
  }

  const usedDeckIds = new Set<string>();
  const decorationsByLayout = new Map<string, PlaceholderDecorationReader>();
  const clrMapByLayoutPartPath = new Map<
    string,
    Readonly<Record<string, NativeColorSlot>>
  >();
  const layoutNodeByPartPath = new Map<string, SlideLayoutContainer>();
  const slideIdByPartPath = new Map<string, string>();
  const slideNodeByPresentationSldId = new Map<number, CommonNode>();
  const deferredSlideLinks: DeferredSlideLink[] = [];
  const registerDeferredSlideLink = (link: DeferredSlideLink): void => {
    deferredSlideLinks.push(link);
  };

  const seenDeckReaders = new Set<DeckImportHandler["read"]>();
  const uniqueDeckHandlers = handlers.deck.filter((handler) => {
    if (seenDeckReaders.has(handler.read)) return false;
    seenDeckReaders.add(handler.read);
    return true;
  });
  const preSlideDeckHandlers = uniqueDeckHandlers.filter(
    (handler) => handler.stage === "pre-slides",
  );
  const postSlideDeckHandlers = uniqueDeckHandlers.filter(
    (handler) => handler.stage !== "pre-slides",
  );

  if (preSlideDeckHandlers.length > 0) {
    for (const deckHandler of preSlideDeckHandlers) {
      const outcome = deckHandler.read({
        presentationCursor: presCursor,
        readMasters(visualReader) {
          if (deckNode.masters.length > 0) return {};
          const masterDiagnostics: ImportDiagnostic[] = [];
          const layouts = importMastersAndLayouts(
            presCursor,
            pkg,
            relById,
            deckNode,
            usedDeckIds,
            masterDiagnostics,
            handlers.slide,
            handlers.shapeTree,
            registerDeferredSlideLink,
            clrMapByLayoutPartPath,
            visualReader,
            handlers.readsFooterPlaceholders,
            decorationsByLayout,
          );
          for (const [partPath, layout] of layouts) {
            layoutNodeByPartPath.set(partPath, layout);
          }
          return masterDiagnostics.length === 0
            ? {}
            : { diagnostics: masterDiagnostics };
        },
        deckNode,
        package: pkg,
        relById,
        usedDeckIds,
        slideHandlers: handlers.slide,
        shapeTreeHandlers: handlers.shapeTree,
        registerDeferredSlideLink,
        layoutNodeByPartPath,
        clrMapByLayoutPartPath,
        existingDiagnostics: diagnostics,
      });
      if (outcome.diagnostics !== undefined) {
        diagnostics.push(...outcome.diagnostics);
      }
    }
  } else {
    // Master and layout mechanisms are omitted; skip master/layout part parsing cleanly.
    presCursor.child(P_NS, "sldMasterIdLst")?.suppressUnconsumed();
  }
  const morphScope = createMorphScope();
  const morphHandleByToken = new Map<string, MorphKey>();
  let slideCount = 0;
  const sldIdLst = presCursor.child(P_NS, "sldIdLst");
  if (sldIdLst !== undefined) {
    const sldIds = sldIdLst.children(P_NS, "sldId");
    for (let index = 0; index < sldIds.length; index += 1) {
      if (options.signal !== undefined && index > 0) await setImmediate();
      if (options.signal?.aborted) {
        throw options.signal.reason;
      }
      const sldIdCursor = sldIds[index]!;
      const rawId = sldIdCursor.attr("id");
      const parsedSlideNumId =
        rawId === undefined ? undefined : ooxmlIntSchema.safeParse(rawId);
      if (parsedSlideNumId !== undefined && !parsedSlideNumId.success) {
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "recovered",
          location: {
            part: pkg.presentationPath,
            xpath: `${sldIdCursor.xpath}/@id`,
            slideIndex: index,
          },
          attributeOrElement: "@id",
          rawValue: rawId,
        });
      }
      const rId = sldIdCursor.attr("id", R_NS);
      if (rId === undefined) {
        diagnostics.push({
          code: "broken-relationship",
          category: "corrupt-input",
          disposition: "omitted",
          location: {
            part: pkg.presentationPath,
            xpath: sldIdCursor.xpath,
            slideIndex: index,
          },
          relationshipId: "",
        });
        continue;
      }
      const rel = relById.get(rId);
      if (
        rel === undefined ||
        rel.Type !== REL_SLIDE ||
        rel.TargetMode === "External"
      ) {
        diagnostics.push({
          code: "broken-relationship",
          category: "corrupt-input",
          disposition: "omitted",
          location: {
            part: pkg.presentationPath,
            xpath: sldIdCursor.xpath,
            slideIndex: index,
          },
          relationshipId: rId,
        });
        continue;
      }
      const targetPart = resolvePartPath(pkg.presentationPath, rel.Target);
      if (targetPart === undefined || !pkg.hasPart(targetPart)) {
        diagnostics.push({
          code: "missing-target-part",
          category: "corrupt-input",
          disposition: "omitted",
          location: {
            part: pkg.presentationPath,
            xpath: sldIdCursor.xpath,
            slideIndex: index,
          },
          relationshipId: rId,
          targetPart: targetPart ?? rel.Target,
        });
        continue;
      }

      const slideResult = readSlidePart(
        pkg,
        targetPart,
        index,
        usedDeckIds,
        layoutNodeByPartPath,
        clrMapByLayoutPartPath,
        decorationsByLayout,
        handlers,
        registerDeferredSlideLink,
        morphScope,
        morphHandleByToken,
        size,
        diagnostics,
      );
      if (slideResult !== undefined) {
        slideIdByPartPath.set(targetPart, slideResult.slideId);
        if (parsedSlideNumId?.success) {
          slideNodeByPresentationSldId.set(
            parsedSlideNumId.data,
            slideResult.node,
          );
        }
        deckNode.append(slideResult.node);
        slideCount += 1;
      }
    }
  }

  for (const pending of deferredSlideLinks) {
    const targetSlideId = slideIdByPartPath.get(pending.targetPart);
    if (targetSlideId === undefined) {
      diagnostics.push({
        code: "missing-target-part",
        category: "corrupt-input",
        disposition: "omitted",
        location: pending.location,
        relationshipId: pending.relationshipId,
        targetPart: pending.targetPart,
      });
      continue;
    }
    pending.apply(targetSlideId);
  }

  let printMastersInspected = false;

  for (const deckHandler of postSlideDeckHandlers) {
    const outcome = deckHandler.read({
      presentationCursor: presCursor,
      readPrintMasters(reader) {
        if (printMastersInspected) return {};
        printMastersInspected = true;
        const printDiagnostics: ImportDiagnostic[] = [];
        inspectNotesAndHandoutMasters(
          presCursor,
          pkg,
          relById,
          printDiagnostics,
          reader,
        );
        return { diagnostics: printDiagnostics };
      },
      deckNode,
      package: pkg,
      relById,
      usedDeckIds,
      slideHandlers: handlers.slide,
      shapeTreeHandlers: handlers.shapeTree,
      registerDeferredSlideLink,
      layoutNodeByPartPath,
      clrMapByLayoutPartPath,
      slideNodeByPresentationSldId,
      existingDiagnostics: diagnostics,
    });
    if (outcome.diagnostics !== undefined) {
      diagnostics.push(...outcome.diagnostics);
    }
  }

  if (!printMastersInspected) {
    inspectNotesAndHandoutMasters(presCursor, pkg, relById, diagnostics);
  }
  appendUnconsumedDiagnostics(presCursor, undefined, diagnostics);

  const report: ImportReport = Object.freeze({
    evidence: "import",
    sourceFormat: "ECMA-376 5th edition Transitional",
    slideCount,
    diagnostics: Object.freeze(diagnostics),
  });

  if (options.signal?.aborted) throw options.signal.reason;
  return { document: deckNode, report };
}

export { MalformedXmlPartError };
