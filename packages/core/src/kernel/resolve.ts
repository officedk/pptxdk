import type { Yoga } from "yoga-layout/load";
import type { z } from "zod";

import { readAuthorId, validateAuthorIdScopes } from "#/kernel/author-ids.ts";
import { slideBackgroundSchema } from "#/kernel/author-schemas.ts";
import {
  parseDeckProps,
  parseLinkTarget,
  parseSectionProps,
  parseSlideCoreProps,
  xml10StringSchema,
} from "#/kernel/author-schemas.ts";
import {
  createContainerSlotRegistry,
  readContainerSlot,
  type ContainerSlotRegistry,
  type ContainerSlotDeclaration,
} from "#/kernel/container-slots.ts";
import { captureDeclaration } from "#/kernel/declaration-snapshot.ts";
import {
  componentLabel,
  declarationIdentity,
  isDeclarationNode,
  type DeclarationChild,
  type DeclarationContainer,
  type DeclarationNode,
} from "#/kernel/declaration.ts";
import {
  BuildError,
  CapabilityError,
  capabilityErrorToDiagnostic,
  toBuildDiagnostic,
  zodIssueToBuildDiagnostic,
} from "#/kernel/diagnostics.ts";
import { readInternalDeclarationProps } from "#/kernel/document-internals.ts";
import {
  createFontEnvironment,
  normalizeFontFamily,
  type FontEnvironment,
  type FontProvider,
} from "#/kernel/font-environment.ts";
import {
  LayoutPass,
  validateBoundObjectCapability,
  type LayoutPassResult,
} from "#/kernel/layout.ts";
import { headerFooterSchema } from "#/kernel/masters.ts";
import {
  footerPlaceholdersSchema,
  isSlideLayoutDefinition,
  slideLayoutCoreDataPropsSchema,
  slideMasterCorePropsSchema,
  type FooterPlaceholderSpec,
  type FooterPlaceholders,
  type HeaderFooter,
  type ResolvedMaster,
  type ResolvedPlaceholder,
  type ResolvedSlideLayout,
  type SlideLayoutDefinition,
} from "#/kernel/masters.ts";
import { getMorphKeyLabel, isMorphKey, type MorphKey } from "#/kernel/morph.ts";
import {
  createPlacementValidator,
  corePlacements,
} from "#/kernel/node-placement.ts";
import {
  masterTextStyleCategoryForRole,
  matchMasterPlaceholderSpec,
  resolvePlaceholderBoxFromLayers,
  validatePlaceholderSlotStyle,
  type ContentPlaceholderRole,
  type LayoutPlaceholderSpec,
  type MasterPlaceholderMap,
  type MasterTextStyles,
  type PlaceholderMap,
} from "#/kernel/placeholders.ts";
import { createBuildQuery, type QueryContentNode } from "#/kernel/query.ts";
import {
  registerInternalResolution,
  type InternalResolution,
  type InternalResolvedSlide,
  type InternalResolvedSlideLayout,
  type InternalResolvedSlideMaster,
  type ResolutionDimensions,
  type ResolvedObjectLayer,
  type ResolvedSectionRecord,
  type ResolvedSlideCapabilityRecord,
} from "#/kernel/resolution.ts";
import {
  completeBinding,
  completeResolveWork,
  finishResolveWork,
  type ResolveWork,
} from "#/kernel/resolve-work.ts";
import { resolveOptionsSchema } from "#/kernel/stage-options.ts";
import {
  createThemeContext,
  defaultColorMap,
  defineTheme,
  isFont,
  isTheme,
  textStyleFrom,
  type ColorMap,
  type Font,
  type ColorMapOverride,
  type Theme,
  type ThemeContext,
  type ThemeInput,
  type ThemeOverride,
} from "#/kernel/theme.ts";
import { computeTransformedGeometry } from "#/kernel/transform-geometry.ts";
import type {
  BoundContainerCollaboration,
  BoundObjectCapability,
  BoundSlideCapability,
  BuildDiagnostic,
  CapabilityChild,
  CapabilityContribution,
  CapabilityElement,
  CapabilityFontUsageClaim,
  CapabilityInput,
  CapabilityLayoutAxes,
  CapabilityLayoutContract,
  CapabilityModule,
  CapabilityResourceClaim,
  CapabilitySubPart,
  ResolvedComment,
  DeckCapabilityBinding,
  Extension,
  FontUsage,
  LayoutChildReference,
  NativeElementKind,
  ObjectCapabilityModule,
  ObjectResolveContext,
  PlaceholderResolutionContext,
  PreviewTransform,
  Rect,
  RegisteredCapabilityModule,
  Resolution,
  ResolutionReport,
  ResolveOptions,
  ResolvedFooter,
  ResolvedLayout,
  ResolvedLink,
  ResolvedObject,
  ResolvedObjectChildren,
  ResolvedSlide,
  ScopeTargetObject,
  SlideCapabilityModule,
  SlideMasterInheritanceContext,
  SlideResolution,
  TransparentCapabilityModule,
} from "#/kernel/types.ts";

type ParsedSlideNode = {
  readonly node: DeclarationNode;
  readonly id: string;
  readonly name?: string;
  readonly authorId?: string;
  readonly index: number;
  readonly layoutKey?: string;
  readonly hasExplicitLayout: boolean;
  readonly colorMapOverride?: ColorMapOverride;
  readonly themeOverride?: ThemeOverride;
  readonly section?: string;
  readonly hidden?: boolean;
  readonly showMasterPlaceholderAnimations?: boolean;
  readonly showMasterShapes?: boolean;
};

type ParsedLayoutSpec = {
  readonly node: DeclarationNode;
  readonly data: Omit<
    InternalResolvedSlideLayout,
    | "key"
    | "masterKey"
    | "placeholders"
    | "background"
    | "footerPlaceholders"
    | "layers"
    | "slideCapabilities"
  >;
  readonly placeholders?: PlaceholderMap;
  readonly background?: unknown;
  readonly style?: Readonly<Record<string, unknown>>;
  readonly headerFooter?: HeaderFooter;
  readonly footerPlaceholders?: FooterPlaceholders;
  readonly key: string;
  readonly path: string;
  readonly props: Readonly<Record<string, unknown>>;
};

type ParsedMasterSpec = {
  readonly node: DeclarationNode;
  readonly canvasChildren: readonly DeclarationNode[];
  readonly key: string;
  readonly id: string;
  readonly name?: string;
  readonly preserve?: boolean;
  readonly theme: Theme;
  readonly colorMap: ColorMap;
  readonly explicitColorMap?: ColorMap;
  readonly style?: Readonly<Record<string, unknown>>;
  readonly placeholders?: MasterPlaceholderMap;
  readonly textStyles?: MasterTextStyles;
  readonly background?: unknown;
  readonly headerFooter?: HeaderFooter;
  readonly footerPlaceholders?: FooterPlaceholders;
  readonly path: string;
  readonly props: Readonly<Record<string, unknown>>;
  readonly layouts: readonly ParsedLayoutSpec[];
};

type ParsedDocument = {
  readonly masters: readonly ParsedMasterSpec[];
  readonly layoutIdByKey: ReadonlyMap<string, string>;
  readonly slides: readonly ParsedSlideNode[];
  readonly sections: readonly ResolvedSectionRecord[];
};

type MorphObject = {
  readonly kind: NativeElementKind;
  readonly name: string;
  readonly path: string;
};

type FontUsageAccumulator = {
  readonly family: string;
  readonly weight: number;
  readonly style: "normal" | "italic";
  hasResource: boolean;
  substitute?: boolean;
  embeddable?: boolean;
  readonly missingGlyphs: Set<string>;
  readonly paths: Set<string>;
};

type DocumentResolveState = {
  readonly yoga: Yoga;
  readonly usedExtensions: Set<Extension>;
  readonly resourceClaims: Map<
    string,
    { identity: string; path: string; characters: string }
  >;
  readonly fontUsages: Map<string, FontUsageAccumulator>;
  readonly morphNames: Map<MorphKey, string>;
  readonly reservedObjectNames: Set<string>;
  readonly slideIndexById: ReadonlyMap<string, number>;
};

type SlideResolveState = {
  readonly index: number;
  nextId: number;
  nextNodeOrder: number;
  readonly diagnostics: BuildDiagnostic[];
  readonly layouts: ResolvedLayout[];
  readonly contributions: CapabilityContribution[];
  readonly morphObjects: Map<MorphKey, MorphObject>;
  matchContinuityKinds: boolean;
  readonly linkedSlideIndexes: Set<number>;
  readonly layoutDerivedObjectIds: Set<number>;
  readonly transformsById: Map<number, PreviewTransform>;
};

type BoundCapabilityRegistry = {
  readonly declarations: ReadonlyMap<
    string,
    ObjectCapabilityModule | TransparentCapabilityModule
  >;
  readonly slideModules: ReadonlyMap<string, SlideCapabilityModule>;
  readonly containerSlots: ContainerSlotRegistry;
};

type ResolvePassContext = {
  readonly document: DocumentResolveState;
  readonly slide: SlideResolveState;
  readonly modules: BoundCapabilityRegistry;
  readonly dimensions: ResolutionDimensions;
  readonly options: ResolveOptions;
  readonly theme: ThemeContext;
  readonly layout: LayoutPassResult;
  readonly slideNumber: number;
  readonly placeholderContexts: WeakMap<
    CapabilityElement,
    PlaceholderResolutionContext
  >;
};

type ResolvedLayerEntry = {
  layer: ResolvedObjectLayer;
  objects: readonly ResolvedObject[];
  reference: LayoutChildReference;
};

type ScopeResolutionRegistry = {
  readonly targetsByAuthorId: Map<string, ScopeTargetObject>;
  readonly deferredTasks: (() => void)[];
  readonly postFlushSyncs: (() => void)[];
};

function createScopeRegistry(): ScopeResolutionRegistry {
  return {
    targetsByAuthorId: new Map(),
    deferredTasks: [],
    postFlushSyncs: [],
  };
}

type ResolvedChildrenResult = {
  readonly objects: readonly ResolvedObject[];
  readonly references: readonly LayoutChildReference[];
  readonly content: readonly QueryContentNode[];
  readonly layers: readonly ResolvedObjectLayer[];
  readonly entries: readonly ResolvedLayerEntry[];
};

type ResolvedSlideResult = {
  readonly internal: InternalResolvedSlide;
  readonly observation: ResolvedSlide;
  readonly morphObjects: ReadonlyMap<MorphKey, MorphObject>;
  readonly matchContinuityKinds: boolean;
  readonly linkedSlideIndexes: ReadonlySet<number>;
};

function diagnostic(
  path: string,
  code: string,
  message: string,
  details?: Readonly<Record<string, unknown>>,
): BuildDiagnostic {
  return toBuildDiagnostic(path, code, message, details);
}

function deepFreeze<T>(value: T): T {
  if (
    typeof value !== "object" ||
    value === null ||
    ArrayBuffer.isView(value)
  ) {
    return value;
  }
  // Capability observations might be shallow-frozen; still recursively freeze any unfrozen child values.
  if (!Object.isFrozen(value)) Object.freeze(value);
  for (const child of Object.values(value)) deepFreeze(child);
  return value;
}

function reportBox(box: Rect): Rect {
  // Reports show layout-derived geometry at hundredths of a pixel; capability measurement fallbacks keep their measured values.
  return {
    x: Math.round(box.x * 100) / 100,
    y: Math.round(box.y * 100) / 100,
    width: Math.round(box.width * 100) / 100,
    height: Math.round(box.height * 100) / 100,
  };
}

function projectObservation(
  observation: ResolvedObject,
  layoutDerivedObjectIds: ReadonlySet<number>,
  transformsById: ReadonlyMap<number, PreviewTransform>,
  ancestorTransforms: readonly PreviewTransform[] = [],
): ResolvedObject {
  const box =
    observation.box !== undefined && layoutDerivedObjectIds.has(observation.id)
      ? reportBox(observation.box)
      : observation.box;
  const rawOwn = transformsById.get(observation.id);
  const ownTransform =
    rawOwn === undefined
      ? undefined
      : {
          box: box ?? rawOwn.box,
          angle: rawOwn.angle,
          flipH: rawOwn.flipH,
          flipV: rawOwn.flipV,
        };
  const chain =
    ownTransform === undefined
      ? ancestorTransforms
      : [ownTransform, ...ancestorTransforms];
  const transformed =
    box === undefined
      ? undefined
      : computeTransformedGeometry(box, chain, ownTransform);
  const members =
    observation.members === undefined
      ? undefined
      : observation.members.map((member) =>
          projectObservation(
            member,
            layoutDerivedObjectIds,
            transformsById,
            chain,
          ),
        );
  return {
    ...observation,
    ...(box === undefined || box === observation.box ? {} : { box }),
    ...(transformed === undefined
      ? {}
      : {
          bounds: transformed.bounds,
          ...(transformed.corners === undefined
            ? {}
            : { corners: transformed.corners }),
          ...(transformed.transform === undefined
            ? {}
            : { transform: transformed.transform }),
        }),
    ...(members === undefined ? {} : { members }),
  };
}

function projectObservations(
  observations: readonly ResolvedObject[],
  layoutDerivedObjectIds: ReadonlySet<number>,
  transformsById: ReadonlyMap<number, PreviewTransform>,
): readonly ResolvedObject[] {
  return observations.map((observation) =>
    projectObservation(observation, layoutDerivedObjectIds, transformsById),
  );
}

function isObjectCapability(
  module: RegisteredCapabilityModule,
): module is ObjectCapabilityModule {
  return "bind" in module;
}

function nonWhitespaceText(children: readonly DeclarationChild[]): boolean {
  return children.some(
    (child) => !isDeclarationNode(child) && child.text.trim() !== "",
  );
}

function childNodes(children: readonly DeclarationChild[]): DeclarationNode[] {
  return children.filter(isDeclarationNode);
}

function capabilityChild(child: DeclarationChild): CapabilityChild {
  if (!isDeclarationNode(child)) return { type: "#text", text: child.text };
  return {
    type: child.type,
    props: readInternalDeclarationProps(child),
    children: child.children.map(capabilityChild),
    ...(child.pageAffiliated === true ? { pageAffiliated: true } : {}),
  };
}

function capabilityLabel(child: CapabilityChild, index: number): string {
  if (!("props" in child)) return `text[${index + 1}]`;
  const identity = declarationIdentity(readInternalDeclarationProps(child));
  const label =
    typeof identity === "string" && identity.trim() !== ""
      ? identity
      : String(index + 1);
  return `${child.type}[${label}]`;
}

function isHiddenByStyle(node: DeclarationNode): boolean {
  const style = readInternalDeclarationProps(node)["style"];
  return (
    typeof style === "object" &&
    style !== null &&
    !Array.isArray(style) &&
    "display" in style &&
    style.display === "none"
  );
}

function collectExplicitObjectNamesFromChildren(
  children: readonly DeclarationChild[],
  modules: ReadonlyMap<
    string,
    ObjectCapabilityModule | TransparentCapabilityModule
  >,
  names: Set<string>,
): void {
  for (const child of children) {
    if (!isDeclarationNode(child) || isHiddenByStyle(child)) continue;
    const module = modules.get(child.type);
    if (module !== undefined && "compileDeclaration" in module) {
      if (module.children === "owned") continue;
      collectExplicitObjectNamesFromChildren(child.children, modules, names);
      continue;
    }
    const rawName = readInternalDeclarationProps(child)["name"];
    if (typeof rawName === "string" && rawName.trim() !== "") {
      names.add(rawName);
    }
    collectExplicitObjectNamesFromChildren(child.children, modules, names);
  }
}

function collectExplicitObjectNames(
  slides: readonly ParsedSlideNode[],
  modules: ReadonlyMap<
    string,
    ObjectCapabilityModule | TransparentCapabilityModule
  >,
  extraChildren: readonly DeclarationNode[] = [],
): Set<string> {
  const names = new Set<string>();
  for (const slide of slides) {
    collectExplicitObjectNamesFromChildren(slide.node.children, modules, names);
  }
  collectExplicitObjectNamesFromChildren(extraChildren, modules, names);
  return names;
}

function nativeObjectName(
  key: MorphKey,
  document: DocumentResolveState,
): string {
  let name = document.morphNames.get(key);
  if (name === undefined) {
    const preferred = `!!${getMorphKeyLabel(key)}`;
    name = preferred;
    for (let suffix = 2; document.reservedObjectNames.has(name); suffix++) {
      name = `${preferred}-${suffix}`;
    }
    document.reservedObjectNames.add(name);
    document.morphNames.set(key, name);
  }
  return name;
}

export function validateResolveOptions(
  options: ResolveOptions,
): ResolveOptions {
  const parsed = resolveOptionsSchema.safeParse(options);
  if (!parsed.success) throw invalidResolveOptionsError(parsed.error);
  return parsed.data;
}

/** Converts a shared resolve option issue into its public build diagnostic. */
export function invalidResolveOptionsError(error: z.ZodError): BuildError {
  const issue = error.issues[0];
  if (issue?.code === "unrecognized_keys" && issue.path.length === 0) {
    const key = issue.keys[0] ?? "unknown";
    return new BuildError([
      diagnostic(
        "resolve",
        "unknown-parameter",
        `Resolve options contain unknown parameter ${key}`,
        { prop: key, field: key, scope: "options" },
      ),
    ]);
  }
  if (issue?.path[0] === "fonts") {
    return new BuildError([
      diagnostic(
        "resolve.fonts",
        "invalid-options",
        "fonts must be an array of Font objects or FontProvider functions",
        { field: "fonts" },
      ),
    ]);
  }
  if (issue?.path[0] === "referenceDate") {
    return new BuildError([
      diagnostic(
        "resolve.referenceDate",
        "invalid-options",
        "referenceDate must be a valid Date or ISO date string",
        { field: "referenceDate" },
      ),
    ]);
  }
  if (issue?.path[0] === "signal") {
    return new BuildError([
      diagnostic(
        "resolve.signal",
        "invalid-options",
        "Resolve options signal must be an AbortSignal",
        { field: "signal", expected: "AbortSignal" },
      ),
    ]);
  }
  return new BuildError([
    diagnostic(
      "resolve",
      "invalid-options",
      "Resolve options must be an object",
      { expected: "object" },
    ),
  ]);
}

// Deck dimensions and props validated via parseDeckProps(readInternalDeclarationProps(deck)).

const dedicatedMasterLayoutSlots: ReadonlySet<string> = new Set([
  "background",
  "style.background",
  "headerFooter",
  "footerPlaceholders",
]);

function readOwnerSlot<T>(
  props: Readonly<Record<string, unknown>>,
  key: string,
  path: string,
  code: "invalid-slide-master" | "invalid-slide-layout",
  schema: {
    safeParse(
      value: unknown,
    ):
      | { success: true; data: T }
      | { success: false; error: { issues: readonly z.core.$ZodIssue[] } };
  },
): T | undefined {
  const value = readContainerSlot(props, key);
  if (value === undefined) return undefined;
  const parsed = schema.safeParse(value);
  if (!parsed.success) {
    const issue = parsed.error.issues[0];
    throw new BuildError([
      zodIssueToBuildDiagnostic(
        path,
        code,
        "Invalid container declaration",
        issue,
        key,
      ),
    ]);
  }
  return parsed.data;
}

function validateNodeChildren(
  parent: DeclarationNode,
  path: string,
  placementError: ReturnType<typeof createPlacementValidator>,
  ancestors: readonly string[] = [],
): void {
  for (const [index, child] of parent.children.entries()) {
    const node = isDeclarationNode(child);
    if (!node && child.text.trim() === "") continue;
    const childPath = `${path}/${node ? componentLabel(child, index) : `text[${index + 1}]`}`;
    const message =
      node && child.pageAffiliated === true && parent.type !== "slide"
        ? `${child.type} must be a direct child of Slide.`
        : placementError(parent.type, child.type, ancestors);
    if (message !== undefined) {
      throw new BuildError([
        diagnostic(childPath, "invalid-structure", message),
      ]);
    }
    if (node)
      validateNodeChildren(child, childPath, placementError, [
        ...ancestors,
        parent.type,
      ]);
  }
}

function resolveSlides(
  container: DeclarationContainer,
  modules: BoundCapabilityRegistry,
  defaultDeckTheme: Theme,
  placementError: ReturnType<typeof createPlacementValidator>,
): ParsedDocument {
  const decks = childNodes(container.children);
  if (decks.length !== 1 || decks[0]?.type !== "deck") {
    throw new BuildError([
      diagnostic(
        "deck",
        "document-root",
        "Build content must have exactly one Deck root component",
      ),
    ]);
  }
  const deck = decks[0];
  if (deck === undefined)
    throw new BuildError([
      diagnostic("deck", "document-root", "Missing Deck root component"),
    ]);
  if (nonWhitespaceText(container.children)) {
    throw new BuildError([
      diagnostic(
        "deck",
        "unexpected-text",
        "No text allowed outside the Deck root component",
      ),
    ]);
  }
  validateNodeChildren(deck, "deck", placementError);
  const topLevel = childNodes(deck.children);
  if (
    topLevel.length === 0 ||
    topLevel.length !== deck.children.filter(isDeclarationNode).length
  ) {
    throw new BuildError([
      diagnostic("deck", "missing-slide", "Deck requires at least one Slide"),
    ]);
  }

  const masterNodes = topLevel.filter((node) => node.type === "slide-master");
  const slideOrSectionNodes = topLevel.filter(
    (node) => node.type !== "slide-master",
  );

  const authorIds = new Set<string>();
  const masters: ParsedMasterSpec[] = [];
  const layoutKeyByNode = new Map<DeclarationNode, string>();
  const layoutKeysByDefinition = new Map<SlideLayoutDefinition, string[]>();
  const layoutIdByKey = new Map<string, string>();
  let defaultBlankLayoutKey: string | undefined;
  let firstLayoutKey: string | undefined;
  let globalLayoutCounter = 0;

  for (const [masterIndex, masterNode] of masterNodes.entries()) {
    const rawMasterPath = `deck/slide-master[${masterIndex + 1}]`;
    const masterProps = readInternalDeclarationProps(masterNode);
    const masterAuthorId = readAuthorId(masterProps["id"], rawMasterPath);
    const masterKey = `master-${masterIndex + 1}`;
    const masterId = masterAuthorId ?? masterKey;
    const masterPath = `deck/slide-master[${masterAuthorId ?? masterIndex + 1}]`;
    modules.containerSlots.validate("master", masterPath, masterProps);
    const masterDataInput = modules.containerSlots.extractCoreProps(
      "master",
      masterProps,
    );
    // Theme validation below preserves diagnostics for author-provided theme values.
    delete masterDataInput["theme"];
    const parsedMaster = slideMasterCorePropsSchema.safeParse(masterDataInput);
    const masterFooter = readOwnerSlot(
      masterProps,
      "footerPlaceholders",
      masterPath,
      "invalid-slide-master",
      footerPlaceholdersSchema,
    );
    const masterHeaderFooter = readOwnerSlot(
      masterProps,
      "headerFooter",
      masterPath,
      "invalid-slide-master",
      headerFooterSchema,
    );
    if (!parsedMaster.success) {
      const firstIssue = parsedMaster.error.issues[0];
      throw new BuildError([
        zodIssueToBuildDiagnostic(
          masterPath,
          "invalid-slide-master",
          "Invalid SlideMaster declaration",
          firstIssue,
        ),
      ]);
    }
    for (const [key, phSpec] of Object.entries(
      parsedMaster.data.placeholders ?? {},
    )) {
      validatePlaceholderSlotStyle(
        phSpec.style,
        masterPath,
        `placeholders.${key}.style`,
      );
    }
    for (const [slot, spec] of Object.entries(masterFooter ?? {})) {
      if (spec === undefined) continue;
      validatePlaceholderSlotStyle(
        spec.style,
        masterPath,
        `footerPlaceholders.${slot}.style`,
      );
    }
    let masterTheme: Theme;
    const rawMasterTheme = masterProps["theme"];
    if (rawMasterTheme === undefined) {
      masterTheme = defaultDeckTheme;
    } else if (isTheme(rawMasterTheme)) {
      masterTheme = rawMasterTheme;
    } else {
      try {
        masterTheme = defineTheme(rawMasterTheme as ThemeInput);
      } catch (error) {
        if (error instanceof CapabilityError) {
          throw new BuildError([
            capabilityErrorToDiagnostic(error, masterPath),
          ]);
        }
        throw new BuildError([
          diagnostic(
            masterPath,
            "invalid-theme",
            error instanceof Error ? error.message : String(error),
            { field: "theme" },
          ),
        ]);
      }
    }
    if (masterAuthorId !== undefined) {
      if (!xml10StringSchema.safeParse(masterAuthorId).success) {
        throw new BuildError([
          diagnostic(
            masterPath,
            "invalid-xml-character",
            "SlideMaster.id contains characters not allowed in XML 1.0",
            { field: "id" },
          ),
        ]);
      }
      if (authorIds.has(masterAuthorId)) {
        throw new BuildError([
          diagnostic(
            masterPath,
            "duplicate-author-id",
            `Duplicate author id ${JSON.stringify(masterAuthorId)} in the deck`,
            { field: "id", identifier: masterAuthorId },
          ),
        ]);
      }
      authorIds.add(masterAuthorId);
    }
    if (
      parsedMaster.data.name !== undefined &&
      !xml10StringSchema.safeParse(parsedMaster.data.name).success
    ) {
      throw new BuildError([
        diagnostic(
          masterPath,
          "invalid-xml-character",
          "SlideMaster.name contains characters not allowed in XML 1.0",
          { field: "name" },
        ),
      ]);
    }
    for (const [key, phSpec] of Object.entries(
      parsedMaster.data.placeholders ?? {},
    )) {
      for (const field of ["name", "promptText"] as const) {
        const phText = phSpec[field];
        if (phText === undefined) continue;
        if (!xml10StringSchema.safeParse(phText).success) {
          throw new BuildError([
            diagnostic(
              masterPath,
              "invalid-xml-character",
              "SlideMaster placeholder text contains characters not allowed in XML 1.0",
              { field: `placeholders.${key}.${field}` },
            ),
          ]);
        }
      }
    }
    const masterChildren = childNodes(masterNode.children);
    const layoutNodes: DeclarationNode[] = [];
    const masterCanvasNodes: DeclarationNode[] = [];
    for (const child of masterChildren) {
      if (child.type === "slide-layout") {
        layoutNodes.push(child);
      } else {
        masterCanvasNodes.push(child);
      }
    }
    if (layoutNodes.length === 0) {
      throw new BuildError([
        diagnostic(
          masterPath,
          "empty-slide-master",
          "SlideMaster requires at least one SlideLayout",
        ),
      ]);
    }

    const masterLayoutIds = new Set<string>();
    const resolvedLayouts: ParsedLayoutSpec[] = [];

    for (const [layoutIndex, layoutNode] of layoutNodes.entries()) {
      const rawLayoutPath = `${masterPath}/slide-layout[${layoutIndex + 1}]`;
      const layoutProps = readInternalDeclarationProps(layoutNode);
      const rawLayoutDef = layoutProps["layout"];
      const layoutDef = isSlideLayoutDefinition(rawLayoutDef)
        ? rawLayoutDef
        : undefined;
      const effectiveLayoutProps: Record<string, unknown> = {
        ...layoutDef?.props,
      };
      for (const [key, value] of Object.entries(layoutProps)) {
        if (key === "layout" || value === undefined) continue;
        effectiveLayoutProps[key] = value;
      }
      const layoutAuthorId = readAuthorId(
        effectiveLayoutProps["id"],
        rawLayoutPath,
      );
      const layoutId = layoutAuthorId ?? `layout-${layoutIndex + 1}`;
      const layoutPath = `${masterPath}/slide-layout[${layoutAuthorId ?? layoutIndex + 1}]`;
      if (rawLayoutDef !== undefined && layoutDef === undefined) {
        throw new BuildError([
          diagnostic(
            layoutPath,
            "invalid-slide-layout",
            "SlideLayout.layout must be created by defineSlideLayout()",
            { field: "layout" },
          ),
        ]);
      }
      modules.containerSlots.validate(
        "layout",
        layoutPath,
        effectiveLayoutProps,
      );
      const parsedLayout = slideLayoutCoreDataPropsSchema.safeParse(
        modules.containerSlots.extractCoreProps("layout", effectiveLayoutProps),
      );
      const layoutFooter = readOwnerSlot(
        effectiveLayoutProps,
        "footerPlaceholders",
        layoutPath,
        "invalid-slide-layout",
        footerPlaceholdersSchema,
      );
      const layoutHeaderFooter = readOwnerSlot(
        effectiveLayoutProps,
        "headerFooter",
        layoutPath,
        "invalid-slide-layout",
        headerFooterSchema,
      );
      if (!parsedLayout.success) {
        const firstIssue = parsedLayout.error.issues[0];
        throw new BuildError([
          zodIssueToBuildDiagnostic(
            layoutPath,
            "invalid-slide-layout",
            "Invalid SlideLayout declaration",
            firstIssue,
          ),
        ]);
      }
      for (const [key, phSpec] of Object.entries(
        parsedLayout.data.placeholders ?? {},
      )) {
        validatePlaceholderSlotStyle(
          phSpec.style,
          layoutPath,
          `placeholders.${key}.style`,
        );
      }
      for (const [slot, spec] of Object.entries(layoutFooter ?? {})) {
        if (spec === undefined) continue;
        validatePlaceholderSlotStyle(
          spec.style,
          layoutPath,
          `footerPlaceholders.${slot}.style`,
        );
      }
      if (layoutAuthorId !== undefined) {
        if (masterLayoutIds.has(layoutAuthorId)) {
          throw new BuildError([
            diagnostic(
              layoutPath,
              "duplicate-author-id",
              `Duplicate SlideLayout.id ${JSON.stringify(layoutAuthorId)} in ${masterPath}`,
              { field: "id", identifier: layoutAuthorId },
            ),
          ]);
        }
        masterLayoutIds.add(layoutAuthorId);
      }
      for (const field of ["id", "name", "matchingName"] as const) {
        const textField = parsedLayout.data[field];
        if (textField === undefined) continue;
        if (!xml10StringSchema.safeParse(textField).success) {
          throw new BuildError([
            diagnostic(
              layoutPath,
              "invalid-xml-character",
              "SlideLayout text property contains characters not allowed in XML 1.0",
              { field: field },
            ),
          ]);
        }
      }
      for (const [key, phSpec] of Object.entries(
        parsedLayout.data.placeholders ?? {},
      )) {
        for (const field of ["name", "promptText"] as const) {
          const phText = phSpec[field];
          if (phText === undefined) continue;
          if (!xml10StringSchema.safeParse(phText).success) {
            throw new BuildError([
              diagnostic(
                layoutPath,
                "invalid-xml-character",
                "SlideLayout placeholder text contains characters not allowed in XML 1.0",
                { field: `placeholders.${key}.${field}` },
              ),
            ]);
          }
        }
      }
      validateAuthorIdScopes(layoutNode, layoutPath, new Set());

      const layoutKey = `layout-${++globalLayoutCounter}`;
      layoutKeyByNode.set(layoutNode, layoutKey);
      if (layoutDef !== undefined) {
        const existing = layoutKeysByDefinition.get(layoutDef) ?? [];
        existing.push(layoutKey);
        layoutKeysByDefinition.set(layoutDef, existing);
      }
      layoutIdByKey.set(layoutKey, layoutId);
      firstLayoutKey ??= layoutKey;
      if (
        parsedLayout.data.type === "blank" &&
        defaultBlankLayoutKey === undefined
      ) {
        defaultBlankLayoutKey = layoutKey;
      }

      const layoutData: ParsedLayoutSpec["data"] = {
        id: layoutId,
        ...(parsedLayout.data.name === undefined
          ? {}
          : { name: parsedLayout.data.name }),
        ...(parsedLayout.data.type === undefined
          ? {}
          : { type: parsedLayout.data.type }),
        ...(parsedLayout.data.preserve === undefined
          ? {}
          : { preserve: parsedLayout.data.preserve }),
        ...(parsedLayout.data.matchingName === undefined
          ? {}
          : { matchingName: parsedLayout.data.matchingName }),
        ...(parsedLayout.data.userDrawn === undefined
          ? {}
          : { userDrawn: parsedLayout.data.userDrawn }),
        ...(parsedLayout.data.showMasterShapes === undefined
          ? {}
          : { showMasterShapes: parsedLayout.data.showMasterShapes }),
        ...(parsedLayout.data.showMasterPlaceholderAnimations === undefined
          ? {}
          : {
              showMasterPlaceholderAnimations:
                parsedLayout.data.showMasterPlaceholderAnimations,
            }),
        ...(parsedLayout.data.colorMapOverride === undefined
          ? {}
          : { colorMapOverride: parsedLayout.data.colorMapOverride }),
        ...(parsedLayout.data.themeOverride === undefined
          ? {}
          : { themeOverride: parsedLayout.data.themeOverride }),
        ...(layoutHeaderFooter === undefined
          ? {}
          : { headerFooter: layoutHeaderFooter }),
      };
      const reservedFooterIndices: number[] = [];
      for (const footerSource of [masterFooter, layoutFooter]) {
        if (footerSource === undefined) continue;
        if (footerSource.dateTime !== undefined) {
          reservedFooterIndices.push(footerSource.dateTime.idx ?? 2);
        }
        if (footerSource.footer !== undefined) {
          reservedFooterIndices.push(footerSource.footer.idx ?? 3);
        }
        if (footerSource.slideNumber !== undefined) {
          reservedFooterIndices.push(footerSource.slideNumber.idx ?? 4);
        }
      }
      const normalizedLayoutPlaceholders = normalizeLayoutPlaceholderIndices(
        parsedLayout.data.placeholders,
        reservedFooterIndices,
      );
      const layoutSlideProps: Record<string, unknown> = {
        ...(normalizedLayoutPlaceholders === undefined
          ? {}
          : { placeholders: normalizedLayoutPlaceholders }),
        ...modules.containerSlots.collectCapabilityProps(
          "layout",
          effectiveLayoutProps,
          dedicatedMasterLayoutSlots,
        ),
      };
      const effectiveLayoutBackground =
        readOwnerSlot(
          effectiveLayoutProps,
          "style.background",
          layoutPath,
          "invalid-slide-layout",
          slideBackgroundSchema,
        ) ??
        readOwnerSlot(
          effectiveLayoutProps,
          "background",
          layoutPath,
          "invalid-slide-layout",
          slideBackgroundSchema,
        );
      resolvedLayouts.push({
        node: layoutNode,
        key: layoutKey,
        path: layoutPath,
        data: layoutData,
        ...(normalizedLayoutPlaceholders === undefined
          ? {}
          : { placeholders: normalizedLayoutPlaceholders }),
        ...(parsedLayout.data.style === undefined
          ? {}
          : {
              style: parsedLayout.data.style,
            }),
        ...(effectiveLayoutBackground === undefined
          ? {}
          : { background: effectiveLayoutBackground }),
        ...(layoutHeaderFooter === undefined
          ? {}
          : { headerFooter: layoutHeaderFooter }),
        ...(layoutFooter === undefined
          ? {}
          : { footerPlaceholders: layoutFooter }),
        props: layoutSlideProps,
      });
    }

    if (masterCanvasNodes.length > 0) {
      validateAuthorIdScopes(
        {
          type: "slide-master",
          props: masterProps,
          children: masterCanvasNodes,
        },
        masterPath,
        new Set(masterLayoutIds),
      );
    }

    const masterSlideProps: Record<string, unknown> = {
      ...(parsedMaster.data.placeholders === undefined
        ? {}
        : { placeholders: parsedMaster.data.placeholders }),
      ...modules.containerSlots.collectCapabilityProps(
        "master",
        masterProps,
        dedicatedMasterLayoutSlots,
      ),
    };
    const effectiveMasterBackground =
      readOwnerSlot(
        masterProps,
        "style.background",
        masterPath,
        "invalid-slide-master",
        slideBackgroundSchema,
      ) ??
      readOwnerSlot(
        masterProps,
        "background",
        masterPath,
        "invalid-slide-master",
        slideBackgroundSchema,
      );
    masters.push({
      node: masterNode,
      canvasChildren: masterCanvasNodes,
      key: masterKey,
      id: masterId,
      path: masterPath,
      ...(parsedMaster.data.name === undefined
        ? {}
        : { name: parsedMaster.data.name }),
      ...(parsedMaster.data.preserve === undefined
        ? {}
        : { preserve: parsedMaster.data.preserve }),
      theme: masterTheme,
      colorMap: parsedMaster.data.colorMap ?? defaultColorMap,
      ...(parsedMaster.data.colorMap === undefined
        ? {}
        : { explicitColorMap: parsedMaster.data.colorMap }),
      ...(parsedMaster.data.style === undefined
        ? {}
        : { style: parsedMaster.data.style }),
      ...(parsedMaster.data.placeholders === undefined
        ? {}
        : { placeholders: parsedMaster.data.placeholders }),
      ...(parsedMaster.data.textStyles === undefined
        ? {}
        : { textStyles: parsedMaster.data.textStyles }),
      ...(effectiveMasterBackground === undefined
        ? {}
        : { background: effectiveMasterBackground }),
      ...(masterHeaderFooter === undefined
        ? {}
        : { headerFooter: masterHeaderFooter }),
      ...(masterFooter === undefined
        ? {}
        : { footerPlaceholders: masterFooter }),
      props: masterSlideProps,
      layouts: resolvedLayouts,
    });
  }

  const sectioned = slideOrSectionNodes.some((node) => node.type === "section");
  const candidates: {
    node: DeclarationNode;
    section?: string;
    sectionIndex?: number;
  }[] = [];
  const sections: { name: string; slideIndexes: number[] }[] = [];
  if (sectioned) {
    for (const [index, node] of slideOrSectionNodes.entries()) {
      if (node.type !== "section") {
        throw new BuildError([
          diagnostic(
            `deck/${componentLabel(node, index)}`,
            "mixed-sections",
            "When using Section, every slide must belong to a Section",
          ),
        ]);
      }
      const { name } = parseSectionProps(
        readInternalDeclarationProps(node),
        index,
      );
      const sectionIndex = sections.length;
      const section = { name, slideIndexes: [] as number[] };
      sections.push(section);
      for (const member of childNodes(node.children)) {
        candidates.push({ node: member, section: name, sectionIndex });
      }
    }
  } else {
    for (const node of slideOrSectionNodes) {
      candidates.push({ node });
    }
  }
  if (candidates.length === 0 && masters.length === 0) {
    throw new BuildError([
      diagnostic("deck", "missing-slide", "Deck requires at least one Slide"),
    ]);
  }
  const slides = candidates.map(({ node, section, sectionIndex }, index) => {
    const slideProps = readInternalDeclarationProps(node);
    const slideLabel =
      readAuthorId(slideProps["id"], `deck/slide[${index + 1}]`) ?? index + 1;
    modules.containerSlots.validate(
      "slide",
      `deck/slide[${slideLabel}]`,
      slideProps,
    );
    const {
      id,
      name,
      hidden,
      showMasterPlaceholderAnimations,
      showMasterShapes,
      colorMapOverride,
      themeOverride,
    } = parseSlideCoreProps(
      modules.containerSlots.extractCoreProps("slide", slideProps),
      index,
    );
    const authorId = id;
    if (authorIds.has(authorId)) {
      throw new BuildError([
        diagnostic(
          `deck/slide[${authorId}]`,
          "duplicate-author-id",
          `Duplicate Slide.id ${JSON.stringify(authorId)} in the deck`,
          { field: "id", identifier: authorId },
        ),
      ]);
    }
    authorIds.add(authorId);
    validateAuthorIdScopes(node, `deck/slide[${id}]`, new Set());

    let layoutKey: string | undefined;
    const rawLayout = slideProps["layout"];
    if (rawLayout === undefined) {
      if (masters.length > 0) {
        layoutKey = defaultBlankLayoutKey ?? firstLayoutKey;
      }
    } else if (isSlideLayoutDefinition(rawLayout)) {
      const keys = layoutKeysByDefinition.get(rawLayout);
      const targetLabel = rawLayout.id ?? rawLayout.name ?? "<unnamed>";
      if (keys === undefined || keys.length === 0) {
        throw new BuildError([
          diagnostic(
            `deck/slide[${id}]`,
            "foreign-slide-layout",
            `Slide ${JSON.stringify(id)} references slide layout ${JSON.stringify(targetLabel)}, which is not owned by this deck`,
            {
              field: "layout",
              reference: targetLabel,
              targetKind: "layout",
            },
          ),
        ]);
      }
      if (keys.length > 1) {
        throw new BuildError([
          diagnostic(
            `deck/slide[${id}]`,
            "ambiguous-slide-layout",
            `Slide ${JSON.stringify(id)} references slide layout ${JSON.stringify(targetLabel)} mounted multiple times in this deck`,
            {
              field: "layout",
              reference: targetLabel,
              targetKind: "layout",
            },
          ),
        ]);
      }
      layoutKey = keys[0];
    } else if (isDeclarationNode(rawLayout)) {
      if (rawLayout.type !== "slide-layout") {
        throw new BuildError([
          diagnostic(
            `deck/slide[${id}]`,
            "invalid-slide-layout",
            "Slide.layout must be a SlideLayout or defineSlideLayout specification",
            { field: "layout" },
          ),
        ]);
      }
      const matchedKey = layoutKeyByNode.get(rawLayout);
      if (matchedKey === undefined) {
        const rawLayoutProps = readInternalDeclarationProps(rawLayout);
        const rawTarget = rawLayoutProps["id"] ?? rawLayoutProps["name"];
        const targetLabel =
          typeof rawTarget === "string" ? rawTarget : "<unnamed>";
        throw new BuildError([
          diagnostic(
            `deck/slide[${id}]`,
            "foreign-slide-layout",
            `Slide ${JSON.stringify(id)} references slide layout ${JSON.stringify(targetLabel)}, which is not owned by this deck`,
            {
              field: "layout",
              reference: targetLabel,
              targetKind: "layout",
            },
          ),
        ]);
      }
      layoutKey = matchedKey;
    } else {
      throw new BuildError([
        diagnostic(
          `deck/slide[${id}]`,
          "invalid-slide-layout",
          "Slide.layout must be a SlideLayout or defineSlideLayout specification",
          { field: "layout" },
        ),
      ]);
    }

    const resolved: ParsedSlideNode = {
      node,
      id,
      ...(name === undefined ? {} : { name }),
      ...(authorId === undefined ? {} : { authorId }),
      index: index + 1,
      ...(layoutKey === undefined ? {} : { layoutKey }),
      hasExplicitLayout: rawLayout !== undefined,
      ...(colorMapOverride === undefined ? {} : { colorMapOverride }),
      ...(themeOverride === undefined ? {} : { themeOverride }),
      ...(section === undefined ? {} : { section }),
      ...(hidden === undefined ? {} : { hidden }),
      ...(showMasterPlaceholderAnimations === undefined
        ? {}
        : { showMasterPlaceholderAnimations }),
      ...(showMasterShapes === undefined ? {} : { showMasterShapes }),
    };
    if (sectionIndex !== undefined) {
      sections[sectionIndex]?.slideIndexes.push(index + 1);
    }
    return resolved;
  });
  return {
    masters,
    layoutIdByKey,
    slides,
    sections: sections.map(({ name, slideIndexes }) => ({
      name,
      slideIndexes,
    })),
  };
}

function validateLink(
  value: unknown,
  context: ResolvePassContext,
  path: string,
): ResolvedLink | undefined {
  let parsed: ReturnType<typeof parseLinkTarget>;
  try {
    parsed = parseLinkTarget(value, path);
  } catch (error) {
    if (error instanceof CapabilityError) {
      context.slide.diagnostics.push(capabilityErrorToDiagnostic(error, path));
      return undefined;
    }
    throw error;
  }
  if (parsed === undefined) return undefined;
  if ("id" in parsed) {
    const targetIndex = context.document.slideIndexById.get(parsed.id);
    if (targetIndex === undefined) {
      context.slide.diagnostics.push(
        diagnostic(
          path,
          "missing-link-target",
          `No target slide with author id ${JSON.stringify(parsed.id)}`,
        ),
      );
      return undefined;
    }
    if (targetIndex !== context.slide.index) {
      context.slide.linkedSlideIndexes.add(targetIndex);
    }
    return { target: { id: parsed.id }, summary: `slide:${parsed.id}` };
  }
  if ("url" in parsed) {
    let url: URL;
    try {
      url = new URL(parsed.url);
    } catch {
      context.slide.diagnostics.push(
        diagnostic(path, "invalid-link", "link.url must be an absolute URL", {
          field: "link.url",
        }),
      );
      return undefined;
    }
    return { target: { url: url.href }, summary: `url:${url.href}` };
  }
  return { target: { action: "home" }, summary: "home" };
}

function recordResourceClaims(
  claims: readonly CapabilityResourceClaim[] | undefined,
  document: DocumentResolveState,
  diagnostics: BuildDiagnostic[],
  path: string,
): void {
  for (const claim of claims ?? []) {
    const claimKey = `${claim.kind}\u0000${claim.key}`;
    const existing = document.resourceClaims.get(claimKey);
    if (existing !== undefined && existing.identity !== claim.identity) {
      diagnostics.push(
        diagnostic(
          path,
          claim.onConflict?.code ?? "conflicting-resource",
          claim.onConflict?.message ??
            `Resource ${claim.key} has conflicting definition with ${existing.path}`,
          { ...claim.onConflict?.details, conflictPath: existing.path },
        ),
      );
    } else {
      document.resourceClaims.set(claimKey, {
        identity: claim.identity,
        path: existing?.path ?? path,
        characters: (existing?.characters ?? "") + (claim.characters ?? ""),
      });
    }
  }
}

function recordFontUsages(
  claims: readonly CapabilityFontUsageClaim[] | undefined,
  document: DocumentResolveState,
  ownerPath: string,
): void {
  for (const claim of claims ?? []) {
    const key = `${normalizeFontFamily(claim.family).toLowerCase()}\u0000${claim.weight}\u0000${claim.style}`;
    const claimPath =
      claim.path === undefined
        ? ownerPath
        : claim.path.startsWith("deck/")
          ? claim.path
          : `${ownerPath}/${claim.path}`;
    const existing = document.fontUsages.get(key);
    if (existing === undefined) {
      document.fontUsages.set(key, {
        family: claim.family,
        weight: claim.weight,
        style: claim.style,
        hasResource: claim.hasResource,
        ...(claim.substitute ? { substitute: true } : {}),
        ...(claim.embeddable === undefined
          ? {}
          : { embeddable: claim.embeddable }),
        missingGlyphs: new Set(claim.missingGlyphs ?? []),
        paths: new Set([claimPath]),
      });
      continue;
    }
    existing.hasResource ||= claim.hasResource;
    if (claim.substitute) existing.substitute = true;
    if (existing.substitute || claim.embeddable === false)
      existing.embeddable = false;
    else if (claim.embeddable === true) existing.embeddable ??= true;
    for (const glyph of claim.missingGlyphs ?? []) {
      existing.missingGlyphs.add(glyph);
    }
    existing.paths.add(claimPath);
  }
}

function summarizeDocumentFonts(
  fontUsages: ReadonlyMap<string, FontUsageAccumulator>,
): readonly FontUsage[] {
  return [...fontUsages.values()].map((entry) => ({
    family: entry.family,
    weight: entry.weight,
    style: entry.style,
    hasResource: entry.hasResource,
    ...(entry.substitute ? { substitute: true } : {}),
    ...(entry.embeddable === undefined ? {} : { embeddable: entry.embeddable }),
    ...(entry.missingGlyphs.size > 0
      ? { missingGlyphs: [...entry.missingGlyphs] }
      : {}),
    paths: [...entry.paths],
  }));
}

function recordObjectMorph(args: {
  readonly morphKey: MorphKey | undefined;
  readonly morphName: string | undefined;
  readonly nativeKind: NativeElementKind;
  readonly observationName: string;
  readonly hasOutput: boolean;
  readonly slide: SlideResolveState;
  readonly declarationType: string;
  readonly path: string;
}): void {
  const {
    morphKey,
    morphName,
    nativeKind,
    observationName,
    hasOutput,
    slide,
    declarationType,
    path,
  } = args;
  if (morphKey === undefined || morphName === undefined) return;
  if (!hasOutput) {
    slide.diagnostics.push(
      diagnostic(
        path,
        "morph-needs-object",
        "morphKey can only be used with capabilities that produce native objects",
      ),
    );
  } else if (observationName !== morphName) {
    slide.diagnostics.push(
      diagnostic(
        path,
        "unsupported-morph-object",
        `${declarationType} did not write morphKey to native object name, cannot participate in Morph matching`,
      ),
    );
  } else if (!slide.morphObjects.has(morphKey)) {
    slide.morphObjects.set(morphKey, {
      kind: nativeKind,
      name: morphName,
      path,
    });
  }
}

function createObjectResolveContext(args: {
  readonly resolveContext: ResolvePassContext;
  readonly id: number;
  readonly path: string;
  readonly layoutBox: Rect | undefined;
  readonly layoutSizedAxes?: CapabilityLayoutAxes | undefined;
  readonly theme: ThemeContext;
  readonly placeholder: PlaceholderResolutionContext | undefined;
  readonly insideGroup: boolean;
  readonly restrictsMemberContinuity: boolean;
  readonly morphName: string | undefined;
  readonly link: ResolvedLink | undefined;
  readonly scope: ScopeResolutionRegistry;
  readonly onChildrenResolved?: (resolved: ResolvedChildrenResult) => void;
}): ObjectResolveContext {
  const {
    resolveContext,
    id,
    path,
    layoutBox,
    layoutSizedAxes,
    theme,
    placeholder,
    insideGroup,
    restrictsMemberContinuity,
    morphName,
    link,
    scope,
    onChildrenResolved,
  } = args;
  return {
    id,
    path,
    theme,
    options: resolveContext.options,
    slideNumber: resolveContext.slideNumber,
    ...(layoutBox === undefined ? {} : { layoutBox }),
    ...(layoutSizedAxes === undefined ? {} : { layoutSizedAxes }),
    ...(placeholder === undefined ? {} : { placeholder }),
    ...(morphName === undefined ? {} : { morphName }),
    ...(link === undefined ? {} : { link }),
    resolveTargetObject(targetAuthorId: string): ScopeTargetObject | undefined {
      return scope.targetsByAuthorId.get(targetAuthorId);
    },
    resolveChildren(nested): ResolvedObjectChildren {
      const resolved = resolveChildrenPass(
        nested,
        resolveContext,
        path,
        insideGroup || restrictsMemberContinuity,
      );
      onChildrenResolved?.(resolved);
      return { objects: resolved.objects };
    },
  };
}

function registerScopeTarget(
  scope: ScopeResolutionRegistry,
  authorId: string | undefined,
  spid: number,
  emitsObject: boolean,
  resolvedObj: ReturnType<BoundObjectCapability["resolve"]>,
): void {
  if (
    authorId === undefined ||
    !emitsObject ||
    resolvedObj.observation.box === undefined
  ) {
    return;
  }
  scope.targetsByAuthorId.set(authorId, {
    spid,
    kind: resolvedObj.observation.kind,
    box: resolvedObj.observation.box,
    ...(resolvedObj.transform === undefined
      ? {}
      : { transform: resolvedObj.transform }),
    ...(resolvedObj.connectionSites === undefined
      ? {}
      : { connectionSites: resolvedObj.connectionSites }),
  });
}

function commitLeafResolution(args: {
  readonly context: ResolvePassContext;
  readonly child: CapabilityElement;
  readonly index: number;
  readonly path: string;
  readonly authorId: string | undefined;
  readonly order: number;
  readonly id: number;
  readonly bound: BoundObjectCapability;
  readonly layoutBox: Rect | undefined;
  readonly theme: ThemeContext;
  readonly placeholder: PlaceholderResolutionContext | undefined;
  readonly emitsObject: boolean;
  readonly morphKey: MorphKey | undefined;
  readonly morphName: string | undefined;
  readonly resolvedLink: ResolvedLink | undefined;
  readonly resolvedObj: ReturnType<BoundObjectCapability["resolve"]>;
}): {
  readonly entry: ResolvedLayerEntry;
  readonly contentNode: QueryContentNode;
} {
  const {
    context,
    child,
    index,
    path,
    authorId,
    order,
    id,
    bound,
    layoutBox,
    theme,
    placeholder,
    emitsObject,
    morphKey,
    morphName,
    resolvedLink,
    resolvedObj,
  } = args;
  recordObjectMorph({
    morphKey,
    morphName,
    nativeKind: bound.contract.nativeKind,
    observationName: resolvedObj.observation.name,
    hasOutput: emitsObject,
    slide: context.slide,
    declarationType: child.type,
    path,
  });
  for (const extension of resolvedObj.extensions) {
    context.document.usedExtensions.add(extension);
  }
  recordResourceClaims(
    resolvedObj.resourceClaims,
    context.document,
    context.slide.diagnostics,
    path,
  );
  recordFontUsages(resolvedObj.fontUsages, context.document, path);
  for (const annotation of resolvedObj.annotations ?? []) {
    context.slide.contributions.push({
      ...annotation,
      path,
      targetId: id,
      order,
      declaration: child,
    });
  }
  const gridArea = context.layout.gridAreas.get(child);
  const observation: ResolvedObject = {
    ...resolvedObj.observation,
    id,
    path,
    ...(authorId === undefined ? {} : { authorId }),
    ...(gridArea === undefined ? {} : { gridArea }),
    ...(placeholder?.key === undefined
      ? {}
      : resolvedObj.observation.placeholder === undefined
        ? { placeholder: placeholder.key }
        : {}),
    ...(resolvedLink === undefined ? {} : { link: resolvedLink.summary }),
  };
  if (layoutBox !== undefined) context.slide.layoutDerivedObjectIds.add(id);
  if (resolvedObj.transform !== undefined) {
    context.slide.transformsById.set(id, resolvedObj.transform);
  }
  const contentNode: QueryContentNode = {
    ...(authorId === undefined ? {} : { authorId }),
    path,
    reference: { kind: "object", id: observation.id },
    children: subPartContentNodes(resolvedObj.parts),
  };
  const layer: ResolvedObjectLayer = {
    declarationType: child.type,
    ...(authorId === undefined ? {} : { authorId }),
    sourceOrder: [index],
    zIndex: paintOrder(bound.contract),
    path,
    objectId: observation.id,
    paintObjectId: observation.id,
    theme,
    ...(resolvedObj.observation.box === undefined
      ? {}
      : { box: resolvedObj.observation.box }),
    ...(resolvedObj.transform === undefined
      ? {}
      : { transform: resolvedObj.transform }),
    emitsObject,
    hasObservation: true,
    childComposition: "leaf",
    ...(resolvedLink === undefined ? {} : { resolvedLink }),
    ...(morphKey === undefined ? {} : { morphKey }),
    extensions: resolvedObj.extensions,
    memberLayers: [],
    siblingLayers: [],
    emit: (emitContext) => resolvedObj.emit(emitContext),
    ...(resolvedObj.paint === undefined
      ? {}
      : { paint: (paintContext) => resolvedObj.paint!(paintContext) }),
  };
  return {
    entry: {
      layer,
      objects: [observation],
      reference: { kind: "object", id: observation.id },
    },
    contentNode,
  };
}

function resolveChildrenPass(
  children: readonly CapabilityChild[],
  context: ResolvePassContext,
  parentPath: string,
  insideGroup = false,
  inheritedScope?: ScopeResolutionRegistry,
): ResolvedChildrenResult {
  const isScopeRoot = inheritedScope === undefined;
  const scope = inheritedScope ?? createScopeRegistry();
  const deferredBeforePass = scope.deferredTasks.length;
  const entries: ResolvedLayerEntry[] = [];
  const content: QueryContentNode[] = [];
  const syncEntries = (
    targetObjects: ResolvedObject[],
    targetReferences: LayoutChildReference[],
    targetLayers: ResolvedObjectLayer[],
  ) => {
    entries.sort(
      (left, right) =>
        left.layer.zIndex - right.layer.zIndex ||
        compareSourceOrder(left.layer.sourceOrder, right.layer.sourceOrder),
    );
    targetObjects.splice(
      0,
      targetObjects.length,
      ...entries.flatMap(({ objects }) => objects),
    );
    targetReferences.splice(
      0,
      targetReferences.length,
      ...entries.map(({ reference }) => reference),
    );
    targetLayers.splice(
      0,
      targetLayers.length,
      ...entries.map(({ layer }) => layer),
    );
  };

  children.forEach((child, index) => {
    if (!("props" in child)) {
      if (child.text.trim() !== "") {
        context.slide.diagnostics.push(
          diagnostic(
            `${parentPath}/${capabilityLabel(child, index)}`,
            "unexpected-text",
            "Native object container cannot directly contain text",
          ),
        );
      }
      return;
    }

    if (context.layout.hidden.has(child)) return;
    const path = `${parentPath}/${capabilityLabel(child, index)}`;
    const authorId = readAuthorId(
      readInternalDeclarationProps(child)["id"],
      path,
    );
    const order = context.slide.nextNodeOrder++;
    const module = context.modules.declarations.get(child.type);
    if (module === undefined) {
      context.slide.diagnostics.push(
        diagnostic(
          path,
          "missing-capability",
          `No capability module registered for ${child.type}`,
        ),
      );
      return;
    }
    if ("compileDeclaration" in module) {
      if (module.children === "owned") {
        // Owned subtrees belong to their capability and never become slide content. The same
        // declarations were already reported by the structure-only collection pass.
        return;
      }
      try {
        for (const annotation of module.compileDeclaration(child, {
          path,
          theme: context.theme,
          slideNumber: context.slideNumber,
          options: context.options,
        })) {
          context.slide.contributions.push({
            ...annotation,
            path,
            order,
            declaration: child,
          });
        }
      } catch (error) {
        context.slide.diagnostics.push(
          error instanceof CapabilityError
            ? capabilityErrorToDiagnostic(error, path, true)
            : diagnostic(
                path,
                "capability-failure",
                error instanceof Error ? error.message : String(error),
              ),
        );
      }
      const deferredBefore = scope.deferredTasks.length;
      const childResolved = resolveChildrenPass(
        child.children,
        context,
        path,
        insideGroup,
        scope,
      );
      const childContentStart = content.length;
      content.push(...childResolved.content);
      const wrappedEntries: ResolvedLayerEntry[] = [];
      for (const entry of childResolved.entries) {
        const wrapped: ResolvedLayerEntry = {
          ...entry,
          layer: {
            ...entry.layer,
            sourceOrder: [index, ...entry.layer.sourceOrder],
          },
        };
        wrappedEntries.push(wrapped);
        entries.push(wrapped);
      }
      if (scope.deferredTasks.length > deferredBefore) {
        const childCount = childResolved.content.length;
        const entryStart = entries.length - wrappedEntries.length;
        scope.postFlushSyncs.push(() => {
          content.splice(
            childContentStart,
            childCount,
            ...childResolved.content,
          );
          const refreshed = childResolved.entries.map((entry) => ({
            ...entry,
            layer: {
              ...entry.layer,
              sourceOrder: [index, ...entry.layer.sourceOrder],
            },
          }));
          entries.splice(entryStart, wrappedEntries.length, ...refreshed);
        });
      }
      return;
    }
    if (!isObjectCapability(module)) {
      context.slide.diagnostics.push(
        diagnostic(
          path,
          "missing-capability",
          `No capability module registered for ${child.type}`,
        ),
      );
      return;
    }
    const layoutBox = context.layout.boxes.get(child);
    const layoutSizedAxes = context.layout.sizedAxes.get(child);
    const placeholder = context.placeholderContexts.get(child);
    const theme =
      placeholder !== undefined
        ? placeholder.masterTheme
        : (context.layout.themes.get(child) ?? context.theme);
    try {
      const bound =
        context.layout.bound.get(child) ??
        validateBoundObjectCapability(
          finishResolveWork(
            completeBinding(
              module.bind(child, {
                path,
                theme,
                options: context.options,
                slideNumber: context.slideNumber,
                ...(placeholder === undefined ? {} : { placeholder }),
              }),
            ),
          ),
        );
      if (bound.container !== undefined) {
        resolveBoundContainer({
          child,
          index,
          path,
          authorId,
          order,
          bound,
          container: bound.container,
          theme,
          context,
          insideGroup,
          layers: entries,
          content,
          parentScope: scope,
        });
        return;
      }
      const id = context.slide.nextId++;
      const requestedMorphKey = bound.native?.morphKey;
      const hasExplicitName = bound.native?.hasExplicitName === true;
      const emitsObject = bound.native?.emitsObject !== false;
      let morphKey: MorphKey | undefined;
      let morphName: string | undefined;
      if (requestedMorphKey !== undefined) {
        if (!isMorphKey(requestedMorphKey)) {
          context.slide.diagnostics.push(
            diagnostic(
              path,
              "invalid-morph-key",
              "morphKey must be created by createMorphScope().handle(name)",
            ),
          );
        } else if (insideGroup) {
          context.slide.diagnostics.push(
            diagnostic(
              path,
              "morph-inside-group",
              "Morph only matches top-level slide objects; place morphKey on Group to move the entire group",
            ),
          );
        } else if (!emitsObject) {
          context.slide.diagnostics.push(
            diagnostic(
              path,
              "morph-needs-object",
              "morphKey can only be used with capabilities that produce native objects",
            ),
          );
        } else if (hasExplicitName) {
          context.slide.diagnostics.push(
            diagnostic(
              path,
              "morph-object-name-conflict",
              "Both morphKey and name claim native object names; specify only one",
            ),
          );
        } else {
          morphKey = requestedMorphKey;
          morphName = nativeObjectName(morphKey, context.document);
          const previous = context.slide.morphObjects.get(morphKey);
          if (previous !== undefined) {
            context.slide.diagnostics.push(
              diagnostic(
                path,
                "duplicate-morph-key",
                `Morph handle "${getMorphKeyLabel(morphKey)}" reused on this slide; can only be declared once per slide`,
              ),
            );
          }
        }
      }
      const rawLink = bound.native?.link;
      const resolvedLink =
        rawLink === undefined
          ? undefined
          : emitsObject
            ? validateLink(rawLink, context, path)
            : (context.slide.diagnostics.push(
                diagnostic(
                  path,
                  "link-needs-object",
                  "Only elements producing native objects can attach click links",
                ),
              ),
              undefined);

      if (bound.contract.excludedFromLayout === true) {
        const contentSlot = content.length;
        const placeholderContent: QueryContentNode = {
          ...(authorId === undefined ? {} : { authorId }),
          path,
          reference: { kind: "object", id },
          children: [],
        };
        content.push(placeholderContent);
        const placeholderEntry: ResolvedLayerEntry = {
          layer: {
            declarationType: child.type,
            ...(authorId === undefined ? {} : { authorId }),
            sourceOrder: [index],
            zIndex: paintOrder(bound.contract),
            path,
            objectId: id,
            paintObjectId: id,
            theme,
            emitsObject,
            hasObservation: false,
            childComposition: "leaf",
            extensions: [],
            memberLayers: [],
            siblingLayers: [],
            emit: () => ({ xml: "" }),
          },
          objects: [],
          reference: { kind: "object", id },
        };
        entries.push(placeholderEntry);
        scope.deferredTasks.push(() => {
          try {
            const resolvedObj = bound.resolve(
              createObjectResolveContext({
                resolveContext: context,
                id,
                path,
                layoutBox: undefined,
                layoutSizedAxes: undefined,
                theme,
                placeholder,
                insideGroup,
                restrictsMemberContinuity:
                  bound.contract.nativeKind === "grpSp",
                morphName,
                link: resolvedLink,
                scope,
              }),
            );
            const committed = commitLeafResolution({
              context,
              child,
              index,
              path,
              authorId,
              order,
              id,
              bound,
              layoutBox: undefined,
              theme,
              placeholder,
              emitsObject,
              morphKey,
              morphName,
              resolvedLink,
              resolvedObj,
            });
            placeholderEntry.layer = committed.entry.layer;
            placeholderEntry.objects = committed.entry.objects;
            placeholderEntry.reference = committed.entry.reference;
            content[contentSlot] = committed.contentNode;
          } catch (error) {
            context.slide.diagnostics.push(
              error instanceof CapabilityError
                ? capabilityErrorToDiagnostic(error, path, true)
                : diagnostic(
                    path,
                    "capability-failure",
                    error instanceof Error ? error.message : String(error),
                  ),
            );
          }
        });
        return;
      }

      const resolvedObj = bound.resolve(
        createObjectResolveContext({
          resolveContext: context,
          id,
          path,
          layoutBox,
          layoutSizedAxes,
          theme,
          placeholder,
          insideGroup,
          restrictsMemberContinuity: bound.contract.nativeKind === "grpSp",
          morphName,
          link: resolvedLink,
          scope,
        }),
      );
      registerScopeTarget(scope, authorId, id, emitsObject, resolvedObj);
      const committed = commitLeafResolution({
        context,
        child,
        index,
        path,
        authorId,
        order,
        id,
        bound,
        layoutBox,
        theme,
        placeholder,
        emitsObject,
        morphKey,
        morphName,
        resolvedLink,
        resolvedObj,
      });
      content.push(committed.contentNode);
      entries.push(committed.entry);
    } catch (error) {
      context.slide.diagnostics.push(
        error instanceof CapabilityError
          ? capabilityErrorToDiagnostic(error, path, true)
          : diagnostic(
              path,
              "capability-failure",
              error instanceof Error ? error.message : String(error),
            ),
      );
    }
  });

  const objects: ResolvedObject[] = [];
  const references: LayoutChildReference[] = [];
  const sortedLayers: ResolvedObjectLayer[] = [];

  if (isScopeRoot) {
    for (const task of scope.deferredTasks) {
      task();
    }
    // Inner child syncs are appended before their enclosing container syncs, so flush forward.
    for (const sync of scope.postFlushSyncs) {
      sync();
    }
  } else if (scope.deferredTasks.length > deferredBeforePass) {
    scope.postFlushSyncs.push(() => {
      syncEntries(objects, references, sortedLayers);
    });
  }

  syncEntries(objects, references, sortedLayers);
  return {
    objects,
    references,
    content,
    layers: sortedLayers,
    entries,
  };
}

function resolveBoundContainer(args: {
  readonly child: CapabilityElement;
  readonly index: number;
  readonly path: string;
  readonly authorId: string | undefined;
  readonly order: number;
  readonly bound: BoundObjectCapability;
  readonly container: BoundContainerCollaboration;
  readonly theme: ThemeContext;
  readonly context: ResolvePassContext;
  readonly insideGroup: boolean;
  readonly layers: ResolvedLayerEntry[];
  readonly content: QueryContentNode[];
  readonly parentScope: ScopeResolutionRegistry;
}): void {
  const {
    child,
    index,
    path,
    authorId,
    order,
    bound,
    container,
    theme,
    context,
    insideGroup,
    layers,
    content,
    parentScope,
  } = args;
  const box = context.layout.boxes.get(child);
  const layoutSizedAxes = context.layout.sizedAxes.get(child);
  if (box === undefined) {
    context.slide.diagnostics.push(
      diagnostic(
        path,
        "layout-unavailable",
        "Container is missing layout result",
      ),
    );
    return;
  }
  const enclosesChildren = container.childComposition === "members";
  const restrictsMemberContinuity =
    container.restrictsMemberContinuity === true ||
    bound.contract.nativeKind === "grpSp";
  const observesLayout =
    container.observesLayout !== false && box !== undefined;
  const layoutId = observesLayout ? context.slide.nextId++ : undefined;
  const emitsObject = container.emitsObject;
  const requestedMorphKey = bound.native?.morphKey;
  const hasExplicitName = bound.native?.hasExplicitName === true;
  const rawLink = bound.native?.link;
  const containerLink =
    rawLink === undefined
      ? undefined
      : emitsObject
        ? validateLink(rawLink, context, path)
        : (context.slide.diagnostics.push(
            diagnostic(
              path,
              "link-needs-object",
              "Transparent container does not produce clickable objects; attach link to a visible container or object",
            ),
          ),
          undefined);
  let morphKey: MorphKey | undefined;
  let morphName: string | undefined;
  if (requestedMorphKey !== undefined) {
    if (!isMorphKey(requestedMorphKey)) {
      context.slide.diagnostics.push(
        diagnostic(
          path,
          "invalid-morph-key",
          "morphKey must be created by createMorphScope().handle(name)",
        ),
      );
    } else if (insideGroup) {
      context.slide.diagnostics.push(
        diagnostic(
          path,
          "morph-inside-group",
          "Morph only matches top-level slide objects; place morphKey on Group to move the entire group",
        ),
      );
    } else if (!emitsObject) {
      context.slide.diagnostics.push(
        diagnostic(
          path,
          "morph-needs-object",
          "Only containers generating native objects can participate in Morph",
        ),
      );
    } else if (hasExplicitName) {
      context.slide.diagnostics.push(
        diagnostic(
          path,
          "morph-object-name-conflict",
          "Both morphKey and name claim native object names; specify only one",
        ),
      );
    } else {
      morphKey = requestedMorphKey;
      morphName = nativeObjectName(morphKey, context.document);
      if (context.slide.morphObjects.has(morphKey)) {
        context.slide.diagnostics.push(
          diagnostic(
            path,
            "duplicate-morph-key",
            `Morph handle "${getMorphKeyLabel(morphKey)}" reused on this slide; can only be declared once per slide`,
          ),
        );
      }
    }
  }
  let containerObservation: ResolvedObject | undefined;
  let memberResolved: ResolvedChildrenResult | undefined;
  let memberLayers: readonly ResolvedObjectLayer[] = [];
  let containerLayer: ResolvedObjectLayer | undefined;
  const objectId = context.slide.nextId++;

  try {
    const resolvedObj = bound.resolve(
      createObjectResolveContext({
        resolveContext: context,
        id: objectId,
        path,
        layoutBox: box,
        layoutSizedAxes,
        theme,
        placeholder: undefined,
        insideGroup,
        restrictsMemberContinuity,
        morphName,
        link: containerLink,
        scope: parentScope,
        onChildrenResolved: (resolved) => {
          memberResolved = resolved;
        },
      }),
    );
    const gridArea = context.layout.gridAreas.get(child);
    if (emitsObject) {
      containerObservation = {
        ...resolvedObj.observation,
        id: objectId,
        path,
        ...(authorId === undefined ? {} : { authorId }),
        ...(gridArea === undefined ? {} : { gridArea }),
        ...(containerLink === undefined ? {} : { link: containerLink.summary }),
      };
      registerScopeTarget(parentScope, authorId, objectId, true, resolvedObj);
      if (box !== undefined) context.slide.layoutDerivedObjectIds.add(objectId);
      if (resolvedObj.transform !== undefined) {
        context.slide.transformsById.set(objectId, resolvedObj.transform);
      }
      recordObjectMorph({
        morphKey,
        morphName,
        nativeKind: bound.contract.nativeKind,
        observationName: resolvedObj.observation.name,
        hasOutput: true,
        slide: context.slide,
        declarationType: child.type,
        path,
      });
      for (const extension of resolvedObj.extensions) {
        context.document.usedExtensions.add(extension);
      }
      recordResourceClaims(
        resolvedObj.resourceClaims,
        context.document,
        context.slide.diagnostics,
        path,
      );
      recordFontUsages(resolvedObj.fontUsages, context.document, path);
    } else if (morphKey !== undefined) {
      context.slide.diagnostics.push(
        diagnostic(
          path,
          "morph-needs-object",
          "Only containers generating native objects can participate in Morph",
        ),
      );
    }
    for (const annotation of resolvedObj.annotations ?? []) {
      context.slide.contributions.push({
        ...annotation,
        path,
        ...(containerObservation === undefined
          ? {}
          : { targetId: containerObservation.id }),
        order,
        declaration: child,
      });
    }
    memberLayers = enclosesChildren ? (memberResolved?.layers ?? []) : [];
    containerLayer = {
      declarationType: child.type,
      ...(authorId === undefined ? {} : { authorId }),
      sourceOrder: [index],
      zIndex: paintOrder(bound.contract),
      path,
      objectId: containerObservation?.id ?? objectId,
      paintObjectId: layoutId ?? objectId,
      theme,
      ...(containerObservation?.box === undefined
        ? {}
        : { box: containerObservation.box }),
      ...(resolvedObj.transform === undefined
        ? {}
        : { transform: resolvedObj.transform }),
      emitsObject,
      hasObservation: containerObservation !== undefined,
      childComposition: enclosesChildren ? "members" : "siblings",
      ...(containerLink === undefined ? {} : { resolvedLink: containerLink }),
      ...(morphKey === undefined ? {} : { morphKey }),
      extensions: resolvedObj.extensions,
      memberLayers,
      siblingLayers: [],
      emit: (emitContext) => resolvedObj.emit(emitContext),
      ...(resolvedObj.paint === undefined
        ? {}
        : { paint: (paintContext) => resolvedObj.paint!(paintContext) }),
    };
  } catch (error) {
    context.slide.diagnostics.push(
      error instanceof CapabilityError
        ? capabilityErrorToDiagnostic(error, path, true)
        : diagnostic(
            path,
            "capability-failure",
            error instanceof Error ? error.message : String(error),
          ),
    );
  }

  // Named sibling containers establish a new authorId naming scope for descendants; anonymous sibling containers stay transparent.
  const childScope = authorId === undefined ? parentScope : undefined;
  const deferredBeforeChildren = childScope?.deferredTasks.length ?? 0;
  const resolvedChildren = enclosesChildren
    ? (memberResolved ?? {
        objects: [],
        references: [],
        content: [],
        layers: memberLayers,
        entries: [],
      })
    : resolveChildrenPass(
        container.children,
        context,
        path,
        insideGroup || restrictsMemberContinuity,
        childScope,
      );

  const siblingLayers = enclosesChildren ? [] : [...resolvedChildren.layers];
  const finalLayer: ResolvedObjectLayer =
    containerLayer !== undefined
      ? {
          ...containerLayer,
          ...(!enclosesChildren ? { siblingLayers } : {}),
        }
      : {
          declarationType: child.type,
          sourceOrder: [index],
          zIndex: paintOrder(bound.contract),
          path,
          objectId,
          paintObjectId: layoutId ?? objectId,
          theme,
          emitsObject,
          hasObservation: false,
          childComposition: enclosesChildren ? "members" : "siblings",
          extensions: [],
          memberLayers: enclosesChildren ? resolvedChildren.layers : [],
          siblingLayers,
          emit: () => ({ xml: "" }),
        };

  const layerObservedObjects: ResolvedObject[] = [
    ...(containerObservation === undefined ? [] : [containerObservation]),
    ...(enclosesChildren ? [] : resolvedChildren.objects),
  ];

  if (layoutId !== undefined && box !== undefined) {
    const gridTracks = context.layout.gridTracks.get(child);
    const layoutGridArea = context.layout.gridAreas.get(child);
    const layoutChildren: LayoutChildReference[] = [
      ...(containerObservation === undefined
        ? []
        : [{ kind: "object" as const, id: containerObservation.id }]),
      ...resolvedChildren.references,
    ];
    context.slide.layouts.push({
      id: layoutId,
      ...(authorId === undefined ? {} : { authorId }),
      path,
      box: reportBox(box),
      ...(layoutGridArea === undefined ? {} : { gridArea: layoutGridArea }),
      ...(gridTracks === undefined
        ? {}
        : {
            columnWidths: gridTracks.columnWidths,
            rowHeights: gridTracks.rowHeights,
          }),
      children: layoutChildren,
    });
    const contentStart = content.length;
    const initialChildContentLen = resolvedChildren.content.length;
    content.push({
      ...(authorId === undefined ? {} : { authorId }),
      path,
      reference: {
        kind: "layout",
        id: layoutId,
        objectIds:
          containerObservation === undefined ? [] : [containerObservation.id],
      },
      children: resolvedChildren.content,
    });
    const containerEntry: ResolvedLayerEntry = {
      layer: finalLayer,
      objects: layerObservedObjects,
      reference: { kind: "layout", id: layoutId },
    };
    layers.push(containerEntry);
    if (
      !enclosesChildren &&
      childScope !== undefined &&
      childScope.deferredTasks.length > deferredBeforeChildren
    ) {
      childScope.postFlushSyncs.push(() => {
        siblingLayers.splice(
          0,
          siblingLayers.length,
          ...resolvedChildren.layers,
        );
        layerObservedObjects.splice(
          0,
          layerObservedObjects.length,
          ...(containerObservation === undefined ? [] : [containerObservation]),
          ...resolvedChildren.objects,
        );
        layoutChildren.splice(
          0,
          layoutChildren.length,
          ...(containerObservation === undefined
            ? []
            : [{ kind: "object" as const, id: containerObservation.id }]),
          ...resolvedChildren.references,
        );
        if (initialChildContentLen === resolvedChildren.content.length) {
          content[contentStart] = {
            ...(authorId === undefined ? {} : { authorId }),
            path,
            reference: {
              kind: "layout",
              id: layoutId,
              objectIds:
                containerObservation === undefined
                  ? []
                  : [containerObservation.id],
            },
            children: resolvedChildren.content,
          };
        }
      });
    }
    return;
  }
  const contentStart = content.length;
  const initialChildContentLen = resolvedChildren.content.length;
  if (containerObservation !== undefined) {
    content.push({
      ...(authorId === undefined ? {} : { authorId }),
      path,
      reference: { kind: "object", id: containerObservation.id },
      children: resolvedChildren.content,
    });
  } else {
    content.push(...resolvedChildren.content);
  }
  const containerEntry: ResolvedLayerEntry = {
    layer: finalLayer,
    objects: layerObservedObjects,
    reference:
      containerObservation !== undefined
        ? { kind: "object", id: containerObservation.id }
        : { kind: "layout", id: objectId },
  };
  layers.push(containerEntry);
  if (
    !enclosesChildren &&
    childScope !== undefined &&
    childScope.deferredTasks.length > deferredBeforeChildren
  ) {
    childScope.postFlushSyncs.push(() => {
      siblingLayers.splice(0, siblingLayers.length, ...resolvedChildren.layers);
      layerObservedObjects.splice(
        0,
        layerObservedObjects.length,
        ...(containerObservation === undefined ? [] : [containerObservation]),
        ...resolvedChildren.objects,
      );
      if (containerObservation !== undefined) {
        content[contentStart] = {
          ...(authorId === undefined ? {} : { authorId }),
          path,
          reference: { kind: "object", id: containerObservation.id },
          children: resolvedChildren.content,
        };
      } else {
        content.splice(
          contentStart,
          initialChildContentLen,
          ...resolvedChildren.content,
        );
      }
    });
  }
}

function compareSourceOrder(
  left: readonly number[],
  right: readonly number[],
): number {
  for (let index = 0; index < Math.min(left.length, right.length); index += 1) {
    const difference = left[index]! - right[index]!;
    if (difference !== 0) return difference;
  }
  return left.length - right.length;
}

function paintOrder(contract?: CapabilityLayoutContract): number {
  const value = contract?.layoutStyle.zIndex;
  return typeof value === "number" && Number.isFinite(value) ? value : 0;
}

function subPartContentNodes(
  parts: readonly CapabilitySubPart[] | undefined,
): QueryContentNode[] {
  if (parts === undefined || parts.length === 0) return [];
  return parts.map((part) => ({
    ...(part.authorId === undefined ? {} : { authorId: part.authorId }),
    ...(part.path === undefined ? {} : { path: part.path }),
    reference: {
      kind: "part",
      ...(part.kind === undefined ? {} : { partKind: part.kind }),
      ...(part.path === undefined ? {} : { path: part.path }),
      ...(part.box === undefined ? {} : { box: part.box }),
      ...(part.text === undefined ? {} : { text: part.text }),
      ...(part.textMetrics === undefined
        ? {}
        : { textMetrics: part.textMetrics }),
    },
    children: subPartContentNodes(part.parts),
  }));
}

function resolveContributions(
  children: readonly CapabilityChild[],
  contributions: readonly CapabilityContribution[],
): readonly CapabilityContribution[] {
  let resolved = contributions;
  const applied = new Set<string>();
  for (const contribution of contributions) {
    const capability = contribution.capability;
    // A resolver is carried by the actual declarations of its capability; module registration and
    // order do not decide whether structure-derived semantics apply.
    if (applied.has(capability)) continue;
    const resolver = contribution.resolveContributions;
    if (resolver === undefined) continue;
    const owned = resolved.filter(
      (candidate) => candidate.capability === capability,
    );
    if (owned.length === 0) continue;
    applied.add(capability);
    const effective = resolver(children, owned);
    const next: CapabilityContribution[] = [];
    let inserted = false;
    for (const candidate of resolved) {
      if (candidate.capability !== capability) {
        next.push(candidate);
      } else if (!inserted) {
        next.push(...effective);
        inserted = true;
      }
    }
    resolved = next;
  }
  return resolved;
}

function collectOwnedContributions(
  children: readonly CapabilityChild[],
  modules: ReadonlyMap<
    string,
    ObjectCapabilityModule | TransparentCapabilityModule
  >,
  slide: SlideResolveState,
  parentPath: string,
  order: { value: number },
  hidden: WeakSet<CapabilityElement>,
  theme: ThemeContext,
  slideNumber: number,
  options: ResolveOptions,
): void {
  children.forEach((child, index) => {
    if (!("props" in child)) return;
    const path = `${parentPath}/${capabilityLabel(child, index)}`;
    const module = modules.get(child.type);
    if (
      module !== undefined &&
      "compileDeclaration" in module &&
      module.children === "owned"
    ) {
      try {
        for (const annotation of module.compileDeclaration(child, {
          path,
          theme,
          slideNumber,
          options,
        })) {
          slide.contributions.push({
            ...annotation,
            path,
            order: order.value++,
          });
        }
      } catch (error) {
        slide.diagnostics.push(
          error instanceof CapabilityError
            ? capabilityErrorToDiagnostic(error, path, true)
            : diagnostic(
                path,
                "capability-failure",
                error instanceof Error ? error.message : String(error),
              ),
        );
      }
      // The owning capability consumes this subtree; do not treat its children as slide content.
      return;
    }
    if (child.pageAffiliated === true) {
      // A page-affiliated declaration is not canvas content. Layout prunes hidden canvas parents,
      // so this structure-only walk reports a trimmed owner that layout can no longer reach.
      if (module === undefined && hidden.has(child)) {
        slide.diagnostics.push(
          diagnostic(
            path,
            "missing-capability",
            `No capability module registered for ${child.type}`,
          ),
        );
      }
      return;
    }
    // The declaration walk also reaches capability-owned nodes outside active canvas layout.
    collectOwnedContributions(
      child.children,
      modules,
      slide,
      path,
      order,
      hidden,
      theme,
      slideNumber,
      options,
    );
  });
}

function collectNestedPlaceholders(
  children: readonly CapabilityChild[],
  modules: BoundCapabilityRegistry,
  parentPath: string,
  allowDirect: boolean,
  diagnostics: BuildDiagnostic[],
  onDirect?: (element: CapabilityElement, path: string) => void,
): void {
  children.forEach((child, index) => {
    if (!("props" in child)) return;
    const childPath = `${parentPath}/${capabilityLabel(child, index)}`;
    const module = modules.declarations.get(child.type);
    if (module !== undefined && "compileDeclaration" in module) {
      if (module.children === "owned") return;
      collectNestedPlaceholders(
        child.children,
        modules,
        childPath,
        allowDirect,
        diagnostics,
        onDirect,
      );
      return;
    }
    const childProps = readInternalDeclarationProps(child);
    if (childProps["placeholder"] !== undefined) {
      if (allowDirect) {
        onDirect?.(child, childPath);
      } else {
        diagnostics.push(
          diagnostic(
            childPath,
            "placeholder-inside-container",
            "Placeholders can only be bound directly on Slide",
          ),
        );
      }
    }
    collectNestedPlaceholders(
      child.children,
      modules,
      childPath,
      false,
      diagnostics,
    );
  });
}

function buildSlidePlaceholderContexts(args: {
  readonly slideId: string;
  readonly slidePath: string;
  readonly dimensions: ResolutionDimensions;
  readonly hasExplicitLayout: boolean;
  readonly layoutSpec: InternalResolvedSlideLayout | undefined;
  readonly masterSpec: InternalResolvedSlideMaster | undefined;
  readonly placeholderTheme?: ThemeContext;
  readonly children: readonly CapabilityChild[];
  readonly rawPlaceholdersProp: unknown;
  readonly modules: BoundCapabilityRegistry;
  readonly diagnostics: BuildDiagnostic[];
}): WeakMap<CapabilityElement, PlaceholderResolutionContext> {
  const {
    slideId,
    slidePath,
    dimensions,
    hasExplicitLayout,
    layoutSpec,
    masterSpec,
    placeholderTheme,
    children,
    rawPlaceholdersProp,
    modules,
    diagnostics,
  } = args;
  const contexts = new WeakMap<
    CapabilityElement,
    PlaceholderResolutionContext
  >();
  const seenKeys = new Set<string>();

  if (rawPlaceholdersProp !== undefined && !hasExplicitLayout) {
    diagnostics.push(
      diagnostic(
        slidePath,
        "placeholder-requires-layout",
        `Slide ${JSON.stringify(slideId)} declares placeholders without a bound SlideLayout`,
      ),
    );
  }

  collectNestedPlaceholders(
    children,
    modules,
    slidePath,
    true,
    diagnostics,
    (child, childPath) => {
      const childProps = readInternalDeclarationProps(child);
      const rawKey = childProps["placeholder"];
      if (typeof rawKey !== "string" || rawKey.trim() === "") {
        diagnostics.push(
          diagnostic(
            childPath,
            "invalid-slide-placeholder",
            "placeholder key must be a non-empty string",
            { field: "placeholder" },
          ),
        );
        return;
      }
      if (seenKeys.has(rawKey)) {
        diagnostics.push(
          diagnostic(
            childPath,
            "duplicate-slide-placeholder",
            `Placeholder ${JSON.stringify(rawKey)} can only be bound once per slide`,
          ),
        );
        return;
      }
      seenKeys.add(rawKey);

      if (!hasExplicitLayout) {
        diagnostics.push(
          diagnostic(
            childPath,
            "placeholder-requires-layout",
            `Placeholder ${JSON.stringify(rawKey)} requires a bound SlideLayout`,
          ),
        );
        return;
      }

      const layoutPlaceholder = layoutSpec?.placeholders?.[rawKey];
      if (layoutPlaceholder === undefined) {
        const layoutLabel = layoutSpec?.id ?? layoutSpec?.name ?? "<unnamed>";
        diagnostics.push(
          diagnostic(
            childPath,
            "unknown-slide-placeholder",
            `SlideLayout ${JSON.stringify(layoutLabel)} does not define placeholder ${JSON.stringify(rawKey)}`,
          ),
        );
        return;
      }

      if (masterSpec === undefined) {
        diagnostics.push(
          diagnostic(
            childPath,
            "placeholder-requires-layout",
            `Placeholder ${JSON.stringify(rawKey)} requires a SlideLayout owned by a SlideMaster`,
          ),
        );
        return;
      }

      const { type, idx, size, orient, hasCustomPrompt } = layoutPlaceholder;
      const nativeRef = { type, idx, size, orient, hasCustomPrompt };
      const masterPlaceholder = matchMasterPlaceholderSpec(
        masterSpec.placeholders,
        type,
      );
      contexts.set(child, {
        key: rawKey,
        nativeRef,
        masterTheme: placeholderTheme ?? masterSpec.themeContext,
        slideDimensions: dimensions,
        ...(masterSpec.textStyles === undefined
          ? {}
          : { masterTextStyles: masterSpec.textStyles }),
        ...(masterPlaceholder === undefined ? {} : { masterPlaceholder }),
        layoutPlaceholder,
      });
    },
  );
  return contexts;
}

type OwnerSlideCapabilityResult = {
  readonly slideCapabilities: readonly ResolvedSlideCapabilityRecord[];
  readonly capabilities: Readonly<Record<string, unknown>>;
  readonly continuityByDeclaration: ReadonlyMap<string, boolean | undefined>;
};

function* resolveOwnerSlideCapabilities(args: {
  readonly type: "slide-master" | "slide-layout";
  readonly props: Readonly<Record<string, unknown>>;
  readonly path: string;
  readonly modules: BoundCapabilityRegistry;
  readonly dimensions: ResolutionDimensions;
  readonly document: DocumentResolveState;
  readonly options: ResolveOptions;
  readonly theme: ThemeContext;
}): ResolveWork<OwnerSlideCapabilityResult> {
  const { type, props, path, modules, dimensions, document, options, theme } =
    args;
  const slideCapabilities: ResolvedSlideCapabilityRecord[] = [];
  const capabilities: Record<string, unknown> = {};
  const continuityByDeclaration = new Map<string, boolean | undefined>();
  const diagnostics: BuildDiagnostic[] = [];
  const input: CapabilityInput = { type, props, children: [] };

  for (const module of modules.slideModules.values()) {
    const slots =
      module.containerSlots?.[type === "slide-master" ? "master" : "layout"] ??
      [];
    const hasSlideProps = slots.some(
      (property) => readContainerSlot(props, property) !== undefined,
    );
    if (!hasSlideProps) continue;
    try {
      const boundSlide = validateBoundSlideCapability(
        yield* completeBinding(
          module.bindSlide(input, {
            path,
            dimensions,
            theme,
            options,
            slideNumber: 0,
            contributions: [],
          }),
        ),
      );
      continuityByDeclaration.set(
        module.declaration,
        boundSlide.continuity?.matchSourceKinds,
      );
      const resolvedSlideCap: SlideResolution = boundSlide.resolveSlide({
        path,
        dimensions,
        contributions: [],
        children: [],
        theme,
        options,
        slideNumber: 0,
      });
      if (resolvedSlideCap.observation !== undefined) {
        capabilities[module.declaration] = resolvedSlideCap.observation;
      }
      for (const extension of resolvedSlideCap.extensions) {
        document.usedExtensions.add(extension);
      }
      recordResourceClaims(
        resolvedSlideCap.resourceClaims,
        document,
        diagnostics,
        path,
      );
      recordFontUsages(resolvedSlideCap.fontUsages, document, path);
      slideCapabilities.push({
        declaration: module.declaration,
        slot: module.slot,
        hasSlideProps,
        path,
        theme,
        extensions: resolvedSlideCap.extensions,
        emit: (emitContext) => resolvedSlideCap.emit(emitContext),
        ...(resolvedSlideCap.paint === undefined
          ? {}
          : {
              paint: (paintContext) => resolvedSlideCap.paint!(paintContext),
            }),
      });
    } catch (error) {
      diagnostics.push(
        error instanceof CapabilityError
          ? capabilityErrorToDiagnostic(error, path)
          : diagnostic(
              path,
              "capability-failure",
              error instanceof Error ? error.message : String(error),
            ),
      );
    }
  }
  if (diagnostics.length > 0) throw new BuildError(diagnostics);
  return { slideCapabilities, capabilities, continuityByDeclaration };
}

function isCustomColorMap(colorMap: ColorMap): boolean {
  return (Object.keys(defaultColorMap) as (keyof ColorMap)[]).some(
    (slot) => colorMap[slot] !== defaultColorMap[slot],
  );
}

function validateObjectPlacements(
  children: readonly CapabilityChild[],
  modules: BoundCapabilityRegistry,
  parentPath: string,
  diagnostics: BuildDiagnostic[],
  insideSlide: boolean,
  ancestors: readonly CapabilityElement[] = [],
): void {
  children.forEach((child, index) => {
    if (!("props" in child)) return;
    const path = `${parentPath}/${capabilityLabel(child, index)}`;
    const module = modules.declarations.get(child.type);
    if (module !== undefined && "bind" in module) {
      try {
        module.validatePlacement?.(child, { insideSlide, ancestors });
      } catch (error) {
        diagnostics.push(
          error instanceof CapabilityError
            ? capabilityErrorToDiagnostic(error, path)
            : diagnostic(
                path,
                "capability-failure",
                error instanceof Error ? error.message : String(error),
              ),
        );
      }
    }
    if (child.children.length > 0) {
      validateObjectPlacements(
        child.children,
        modules,
        path,
        diagnostics,
        insideSlide,
        [...ancestors, child],
      );
    }
  });
}

function* resolveSlideDeclaration(
  parsed: ParsedSlideNode,
  modules: BoundCapabilityRegistry,
  dimensions: ResolutionDimensions,
  document: DocumentResolveState,
  options: ResolveOptions,
  documentTheme: ThemeContext,
  layoutIdByKey: ReadonlyMap<string, string>,
  layoutByKey: ReadonlyMap<string, InternalResolvedSlideLayout>,
  masterByKey: ReadonlyMap<string, InternalResolvedSlideMaster>,
  inheritedContinuity?: ReadonlyMap<string, boolean | undefined>,
  inheritedBackground?: ResolvedSlideCapabilityRecord,
  masterLayers?: readonly ResolvedObjectLayer[],
  layoutLayers?: readonly ResolvedObjectLayer[],
  inheritance?: SlideMasterInheritanceContext,
): ResolveWork<ResolvedSlideResult> {
  const {
    node,
    id,
    name,
    authorId,
    index,
    layoutKey,
    hasExplicitLayout,
    section,
    hidden = false,
    showMasterShapes,
  } = parsed;
  const slide: SlideResolveState = {
    index,
    nextId: 2,
    nextNodeOrder: 0,
    diagnostics: [],
    layouts: [],
    contributions: [],
    morphObjects: new Map(),
    matchContinuityKinds: false,
    linkedSlideIndexes: new Set(),
    layoutDerivedObjectIds: new Set(),
    transformsById: new Map(),
  };
  const path = `deck/slide[${id}]`;
  const children = node.children.map(capabilityChild);
  validateObjectPlacements(children, modules, path, slide.diagnostics, true);
  const layoutSpec =
    layoutKey === undefined ? undefined : layoutByKey.get(layoutKey);
  const masterSpec =
    layoutSpec === undefined
      ? undefined
      : masterByKey.get(layoutSpec.masterKey);
  const nodeProps = readInternalDeclarationProps(node);
  const placeholderContexts = buildSlidePlaceholderContexts({
    slideId: id,
    slidePath: path,
    dimensions,
    hasExplicitLayout,
    layoutSpec,
    masterSpec,
    placeholderTheme: documentTheme.withTextStyle({}),
    children,
    rawPlaceholdersProp: nodeProps["placeholders"],
    modules,
    diagnostics: slide.diagnostics,
  });
  if (slide.diagnostics.length > 0) {
    throw new BuildError(slide.diagnostics);
  }
  const coreSlideStyle = modules.containerSlots.extractCoreProps(
    "slide",
    nodeProps,
  )["style"];
  let theme: ThemeContext;
  try {
    theme = documentTheme.with(textStyleFrom(coreSlideStyle));
  } catch (error) {
    if (!(error instanceof CapabilityError)) throw error;
    throw new BuildError([capabilityErrorToDiagnostic(error, path)]);
  }
  const layout = yield* new LayoutPass(
    document.yoga,
    modules.declarations,
    dimensions,
    index,
    options,
  ).run(children, path, theme, coreSlideStyle, (element) =>
    placeholderContexts.get(element),
  );
  const ownedOrder = { value: 0 };
  collectOwnedContributions(
    children,
    modules.declarations,
    slide,
    path,
    ownedOrder,
    layout.hidden,
    theme,
    index,
    options,
  );
  const resolvedChildren = resolveChildrenPass(
    children,
    {
      document,
      slide,
      modules,
      dimensions,
      options,
      theme,
      layout,
      slideNumber: index,
      placeholderContexts,
    },
    path,
  );
  let contributions: readonly CapabilityContribution[] = slide.contributions;
  try {
    contributions = resolveContributions(children, slide.contributions);
  } catch (error) {
    slide.diagnostics.push(
      error instanceof CapabilityError
        ? capabilityErrorToDiagnostic(error, path)
        : diagnostic(
            path,
            "capability-failure",
            error instanceof Error ? error.message : String(error),
          ),
    );
  }

  const capabilities: Record<string, unknown> = {};
  let footer: ResolvedFooter | undefined;
  let comments: readonly ResolvedComment[] | undefined;
  const slideCapabilities: ResolvedSlideCapabilityRecord[] = [];
  const input: CapabilityInput = {
    type: node.type,
    props: nodeProps,
    children: node.children.map(capabilityChild),
  };

  for (const module of modules.slideModules.values()) {
    const hasSlideProps = (module.containerSlots?.slide ?? []).some(
      (property) => readContainerSlot(nodeProps, property) !== undefined,
    );
    if (!module.always && !hasSlideProps) {
      if (inheritedContinuity?.get(module.declaration) === true) {
        slide.matchContinuityKinds = true;
      }
      continue;
    }
    try {
      const boundSlide = validateBoundSlideCapability(
        yield* completeBinding(
          module.bindSlide(input, {
            path,
            dimensions,
            theme,
            options,
            slideNumber: index,
            contributions,
            ...(inheritance === undefined ? {} : { inheritance }),
          }),
        ),
      );
      const effectiveContinuity =
        boundSlide.continuity?.matchSourceKinds ??
        inheritedContinuity?.get(module.declaration);
      if (effectiveContinuity === true) {
        slide.matchContinuityKinds = true;
      }
      const resolvedSlideCap: SlideResolution = boundSlide.resolveSlide({
        path,
        dimensions,
        contributions,
        children,
        theme,
        options,
        slideNumber: index,
        ...(inheritance === undefined ? {} : { inheritance }),
      });
      if (resolvedSlideCap.observation !== undefined) {
        capabilities[module.declaration] = resolvedSlideCap.observation;
      }
      if (resolvedSlideCap.comments !== undefined) {
        comments = resolvedSlideCap.comments;
      }
      if (resolvedSlideCap.footer !== undefined) {
        footer = resolvedSlideCap.footer;
      }
      for (const extension of resolvedSlideCap.extensions) {
        document.usedExtensions.add(extension);
      }
      recordResourceClaims(
        resolvedSlideCap.resourceClaims,
        document,
        slide.diagnostics,
        path,
      );
      recordFontUsages(resolvedSlideCap.fontUsages, document, path);
      slideCapabilities.push({
        declaration: module.declaration,
        slot: module.slot,
        hasSlideProps,
        path,
        theme,
        extensions: resolvedSlideCap.extensions,
        emit: (emitContext) => resolvedSlideCap.emit(emitContext),
        ...(resolvedSlideCap.paint === undefined
          ? {}
          : {
              paint: (paintContext) => resolvedSlideCap.paint!(paintContext),
            }),
      });
    } catch (error) {
      slide.diagnostics.push(
        error instanceof CapabilityError
          ? capabilityErrorToDiagnostic(error, path)
          : diagnostic(
              path,
              "capability-failure",
              error instanceof Error ? error.message : String(error),
            ),
      );
    }
  }
  for (const contribution of contributions) {
    if (contribution.optional) continue;
    const consumer = modules.slideModules.get(contribution.capability);
    if (
      consumer === undefined ||
      (!consumer.always &&
        !(consumer.containerSlots?.slide ?? []).some(
          (property) => readContainerSlot(nodeProps, property) !== undefined,
        ))
    ) {
      slide.diagnostics.push(
        diagnostic(
          contribution.path,
          "missing-capability",
          `No capability module registered for ${contribution.capability}`,
        ),
      );
    }
  }
  if (slide.diagnostics.length > 0) throw new BuildError(slide.diagnostics);

  const projectedObjects = projectObservations(
    resolvedChildren.objects,
    slide.layoutDerivedObjectIds,
    slide.transformsById,
  );
  const sortedLayouts = [...slide.layouts].sort(
    (left, right) => left.id - right.id,
  );
  const layoutId =
    layoutKey === undefined ? undefined : layoutIdByKey.get(layoutKey);
  const observation: ResolvedSlide = {
    id,
    ...(authorId === undefined ? {} : { authorId }),
    index,
    path,
    ...(layoutId === undefined ? {} : { layout: layoutId }),
    ...(section === undefined ? {} : { section }),
    ...(hidden ? { hidden: true } : {}),
    ...(parsed.showMasterPlaceholderAnimations === undefined
      ? {}
      : {
          showMasterPlaceholderAnimations:
            parsed.showMasterPlaceholderAnimations,
        }),
    objects: projectedObjects,
    ...(sortedLayouts.length > 0 && { layouts: sortedLayouts }),
    ...(footer !== undefined && { footer }),
    ...(comments !== undefined && { comments }),
    ...(Object.keys(capabilities).length > 0 && { capabilities }),
  };

  const effectiveThemeOverride =
    parsed.themeOverride ?? layoutSpec?.themeOverride;
  const effectiveColorMapOverride =
    parsed.colorMapOverride ?? layoutSpec?.colorMapOverride;
  const hasCustomColorMap =
    masterSpec !== undefined && isCustomColorMap(masterSpec.colorMap);

  return {
    observation,
    morphObjects: slide.morphObjects,
    matchContinuityKinds: slide.matchContinuityKinds,
    linkedSlideIndexes: slide.linkedSlideIndexes,
    internal: {
      id,
      ...(name === undefined ? {} : { name }),
      ...(authorId === undefined ? {} : { authorId }),
      index,
      theme,
      ...(layoutKey === undefined ? {} : { layoutKey }),
      ...(parsed.colorMapOverride === undefined
        ? {}
        : { colorMapOverride: parsed.colorMapOverride }),
      ...(parsed.themeOverride === undefined
        ? {}
        : { themeOverride: parsed.themeOverride }),
      ...(effectiveThemeOverride === undefined
        ? {}
        : { effectiveThemeOverride }),
      ...(effectiveColorMapOverride === undefined
        ? {}
        : { effectiveColorMapOverride }),
      ...(hasCustomColorMap ? { hasCustomColorMap: true } : {}),
      ...(section === undefined ? {} : { section }),
      hidden,
      ...(parsed.showMasterPlaceholderAnimations === undefined
        ? {}
        : {
            showMasterPlaceholderAnimations:
              parsed.showMasterPlaceholderAnimations,
          }),
      ...(showMasterShapes === undefined ? {} : { showMasterShapes }),
      ...(inheritedBackground === undefined ? {} : { inheritedBackground }),
      ...(masterLayers === undefined ? {} : { masterLayers }),
      ...(layoutLayers === undefined ? {} : { layoutLayers }),
      content: [
        ...resolvedChildren.content,
        ...(comments ?? []).map(
          ({ id, path: commentPath, text }): QueryContentNode => ({
            ...(id === undefined ? {} : { authorId: id }),
            reference: {
              kind: "part",
              partKind: "comment",
              path: commentPath,
              text,
            },
            children: [],
          }),
        ),
      ],
      layers: resolvedChildren.layers,
      slideCapabilities,
    },
  };
}

function* resolveSharedCanvasLayers(args: {
  readonly children: readonly CapabilityChild[];
  readonly path: string;
  readonly style: unknown;
  readonly modules: BoundCapabilityRegistry;
  readonly dimensions: ResolutionDimensions;
  readonly options: ResolveOptions;
  readonly theme: ThemeContext;
  readonly document: DocumentResolveState;
  readonly initialNextId?: number;
}): ResolveWork<{
  readonly layers: readonly ResolvedObjectLayer[];
  readonly objects: readonly ResolvedObject[];
}> {
  const {
    children,
    path,
    style,
    modules,
    dimensions,
    options,
    theme,
    document,
    initialNextId = 2,
  } = args;
  const diagnostics: BuildDiagnostic[] = [];
  validateObjectPlacements(children, modules, path, diagnostics, false);
  if (diagnostics.length > 0) throw new BuildError(diagnostics);
  if (children.length === 0) {
    if (style !== undefined) {
      yield* new LayoutPass(
        document.yoga,
        modules.declarations,
        dimensions,
        1,
        options,
      ).run([], path, theme, style);
    }
    return { layers: [], objects: [] };
  }
  const state: SlideResolveState = {
    index: 1,
    nextId: initialNextId,
    nextNodeOrder: 0,
    diagnostics: [],
    layouts: [],
    contributions: [],
    morphObjects: new Map(),
    matchContinuityKinds: false,
    linkedSlideIndexes: new Set(),
    layoutDerivedObjectIds: new Set(),
    transformsById: new Map(),
  };
  const layout = yield* new LayoutPass(
    document.yoga,
    modules.declarations,
    dimensions,
    1,
    options,
  ).run(children, path, theme, style);
  const resolved = resolveChildrenPass(
    children,
    {
      document,
      slide: state,
      modules,
      dimensions,
      options,
      theme,
      layout,
      slideNumber: 1,
      placeholderContexts: new Map(),
    },
    path,
  );
  for (const [, morphObj] of state.morphObjects) {
    state.diagnostics.push(
      diagnostic(
        morphObj.path,
        "morph-on-master",
        "Morph handles are only supported on Slide objects",
      ),
    );
  }
  for (const contribution of state.contributions) {
    if (contribution.optional) continue;
    state.diagnostics.push(
      diagnostic(
        contribution.path,
        "unsupported-declaration",
        `${contribution.capability} declarations are only supported inside Slide`,
      ),
    );
  }
  if (state.diagnostics.length > 0) {
    throw new BuildError(state.diagnostics);
  }
  return {
    layers: resolved.layers,
    objects: projectObservations(
      resolved.objects,
      state.layoutDerivedObjectIds,
      state.transformsById,
    ),
  };
}

function* resolveMasterOrLayoutSlideCapability(args: {
  readonly module: SlideCapabilityModule;
  readonly targetType: "slide-master" | "slide-layout" | "slide";
  readonly props: Readonly<Record<string, unknown>>;
  readonly path: string;
  readonly dimensions: ResolutionDimensions;
  readonly theme: ThemeContext;
  readonly options: ResolveOptions;
  readonly slideNumber: number;
  readonly inheritance?: SlideMasterInheritanceContext;
  readonly document: DocumentResolveState;
}): ResolveWork<ResolvedSlideCapabilityRecord> {
  const {
    module,
    targetType,
    props,
    path,
    dimensions,
    theme,
    options,
    slideNumber,
    inheritance,
    document,
  } = args;
  try {
    const input: CapabilityInput = {
      type: targetType,
      props,
      children: [],
    };
    const bound = validateBoundSlideCapability(
      yield* completeBinding(
        module.bindSlide(input, {
          path,
          dimensions,
          theme,
          options,
          slideNumber,
          contributions: [],
          ...(inheritance === undefined ? {} : { inheritance }),
        }),
      ),
    );
    const resolvedCap = bound.resolveSlide({
      path,
      dimensions,
      contributions: [],
      children: [],
      theme,
      options,
      slideNumber,
    });
    for (const extension of resolvedCap.extensions) {
      document.usedExtensions.add(extension);
    }
    const claimDiagnostics: BuildDiagnostic[] = [];
    recordResourceClaims(
      resolvedCap.resourceClaims,
      document,
      claimDiagnostics,
      path,
    );
    recordFontUsages(resolvedCap.fontUsages, document, path);
    if (claimDiagnostics.length > 0) {
      throw new BuildError(claimDiagnostics);
    }
    return {
      declaration: module.declaration,
      slot: module.slot,
      hasSlideProps: true,
      path,
      theme,
      extensions: resolvedCap.extensions,
      emit: (emitContext) => resolvedCap.emit(emitContext),
      ...(resolvedCap.paint === undefined
        ? {}
        : { paint: (paintContext) => resolvedCap.paint!(paintContext) }),
    };
  } catch (error) {
    if (error instanceof BuildError) throw error;
    throw new BuildError([
      error instanceof CapabilityError
        ? capabilityErrorToDiagnostic(error, path)
        : diagnostic(
            path,
            "capability-failure",
            error instanceof Error ? error.message : String(error),
          ),
    ]);
  }
}

function normalizeLayoutPlaceholderIndices(
  placeholders: PlaceholderMap | undefined,
  reservedIndices: readonly number[] = [],
): PlaceholderMap | undefined {
  if (placeholders === undefined) return undefined;
  const entries = Object.entries(placeholders);
  if (entries.length <= 1) return placeholders;

  const usedIndices = new Set<number>();
  let unindexedCount = 0;
  for (const [, spec] of entries) {
    if (spec.idx === undefined) {
      unindexedCount += 1;
    } else {
      usedIndices.add(spec.idx);
    }
  }

  // ECMA-376 omits idx to mean idx=0; if 2+ slots omit idx (or one collides with explicit idx=0),
  // PowerPoint matches slide placeholders with omitted idx onto the first idx=0 slot.
  if (unindexedCount === 0 || (unindexedCount === 1 && !usedIndices.has(0))) {
    return placeholders;
  }

  for (const reserved of reservedIndices) {
    usedIndices.add(reserved);
  }

  let primaryKey: string | undefined;
  if (!usedIndices.has(0)) {
    const primaryTitle = entries.find(
      ([, spec]) =>
        spec.idx === undefined &&
        (spec.type === "title" || spec.type === "ctrTitle"),
    );
    const firstUnindexed = entries.find(([, spec]) => spec.idx === undefined);
    primaryKey = (primaryTitle ?? firstUnindexed)?.[0];
    if (primaryKey !== undefined) {
      usedIndices.add(0);
    }
  }

  let nextIdx = 1;
  const updated: Record<string, PlaceholderMap[string]> = {};
  for (const [key, spec] of entries) {
    if (spec.idx !== undefined || key === primaryKey) {
      updated[key] = spec;
      continue;
    }
    while (usedIndices.has(nextIdx)) {
      nextIdx += 1;
    }
    usedIndices.add(nextIdx);
    updated[key] = Object.freeze({ ...spec, idx: nextIdx });
  }
  return Object.freeze(updated);
}

function buildResolvedPlaceholders(
  placeholders:
    | Readonly<Record<string, LayoutPlaceholderSpec<ContentPlaceholderRole>>>
    | undefined,
  masterPlaceholders: MasterPlaceholderMap | undefined,
  masterTextStyles: MasterTextStyles | undefined,
  dimensions: ResolutionDimensions,
): readonly ResolvedPlaceholder[] {
  if (placeholders === undefined) return [];
  const result: ResolvedPlaceholder[] = [];
  for (const [key, spec] of Object.entries(placeholders)) {
    const masterPh =
      masterPlaceholders === undefined
        ? undefined
        : matchMasterPlaceholderSpec(masterPlaceholders, spec.type);
    const resolvedBox = resolvePlaceholderBoxFromLayers(
      [masterPh, spec],
      dimensions,
    );
    const box =
      typeof resolvedBox.x === "number" &&
      typeof resolvedBox.y === "number" &&
      typeof resolvedBox.width === "number" &&
      typeof resolvedBox.height === "number"
        ? {
            x: resolvedBox.x,
            y: resolvedBox.y,
            width: resolvedBox.width,
            height: resolvedBox.height,
          }
        : undefined;
    const category = masterTextStyleCategoryForRole(spec.type);
    const masterTxLevel1 = masterTextStyles?.[category]?.[1];
    const rawMerged: Record<string, unknown> = {};
    for (const layer of [
      masterTxLevel1,
      masterPh?.style,
      masterPh?.listStyles?.[1],
      spec.style,
      spec.listStyles?.[1],
    ]) {
      if (layer !== undefined) {
        Object.assign(rawMerged, layer);
      }
    }
    const mergedStyle: Record<string, unknown> = {};
    for (const [styleKey, styleValue] of Object.entries(rawMerged)) {
      if (styleValue === undefined) continue;
      mergedStyle[styleKey] =
        (styleKey === "fontFamily" || styleKey === "eastAsianFontFamily") &&
        isFont(styleValue)
          ? styleValue.family
          : styleValue;
    }
    const idx = spec.idx ?? masterPh?.idx;
    const size = spec.size ?? masterPh?.size;
    result.push({
      key,
      type: spec.type,
      ...(idx === undefined ? {} : { idx }),
      ...(size === undefined ? {} : { size }),
      ...(box === undefined ? {} : { box }),
      ...(Object.keys(mergedStyle).length === 0 ? {} : { style: mergedStyle }),
    });
  }
  return result;
}

function effectiveFooterPlaceholders(
  owner:
    | {
        readonly placeholders?:
          | Readonly<
              Record<string, LayoutPlaceholderSpec<ContentPlaceholderRole>>
            >
          | undefined;
        readonly footerPlaceholders?: FooterPlaceholders | undefined;
      }
    | undefined,
): FooterPlaceholders | undefined {
  const placeholders = owner?.placeholders;
  const declared = owner?.footerPlaceholders;
  if (placeholders === undefined) return declared;
  const result: {
    dateTime?: FooterPlaceholderSpec;
    footer?: FooterPlaceholderSpec;
    slideNumber?: FooterPlaceholderSpec;
  } = {};
  for (const spec of Object.values(placeholders)) {
    const slot =
      spec.type === "dt"
        ? "dateTime"
        : spec.type === "ftr"
          ? "footer"
          : spec.type === "sldNum"
            ? "slideNumber"
            : undefined;
    if (slot === undefined || result[slot] !== undefined) continue;
    const mergedStyle =
      spec.style !== undefined || spec.listStyles?.[1] !== undefined
        ? { ...spec.style, ...spec.listStyles?.[1] }
        : undefined;
    const sizeVal = spec.size;
    const candidate = {
      ...(spec.idx === undefined ? {} : { idx: spec.idx }),
      ...(sizeVal === "full" || sizeVal === "half" || sizeVal === "quarter"
        ? { size: sizeVal }
        : {}),
      ...(spec.promptText === undefined ? {} : { text: spec.promptText }),
      ...(mergedStyle === undefined ? {} : { style: mergedStyle }),
      visible: false,
    };
    result[slot] = candidate;
  }
  const parsed = footerPlaceholdersSchema.safeParse(result);
  if (!parsed.success || Object.keys(parsed.data).length === 0) return declared;
  return { ...parsed.data, ...declared };
}

function* resolveDocument(
  container: DeclarationContainer,
  modules: BoundCapabilityRegistry,
  options: ResolveOptions,
  fontEnvironment: FontEnvironment,
  yoga: Yoga,
  placementError: ReturnType<typeof createPlacementValidator>,
): ResolveWork<Resolution> {
  const decks = childNodes(container.children);
  if (decks.length !== 1 || decks[0]?.type !== "deck") {
    throw new BuildError([
      diagnostic(
        "deck",
        "document-root",
        "Build content must have exactly one Deck root component",
      ),
    ]);
  }
  const deck = decks[0];
  const deckProps = readInternalDeclarationProps(deck);
  modules.containerSlots.validate("deck", "deck", deckProps);
  const { width, height, title } = parseDeckProps(deckProps);
  const size: ResolutionDimensions = { width, height };
  let theme: ThemeContext;
  try {
    theme = createThemeContext(
      deckProps["theme"] as ThemeInput | Theme | undefined,
      deckProps["style"] as Record<string, unknown> | undefined,
      { fontEnvironment },
    );
  } catch (error) {
    if (!(error instanceof CapabilityError)) throw error;
    throw new BuildError([
      diagnostic("deck", error.code, error.message, error.details),
    ]);
  }
  const deckEmitters: DeckCapabilityBinding[] = [];
  for (const module of new Set(modules.containerSlots.owners.deck.values())) {
    const slots = (module.containerSlots?.deck ?? []).filter(
      (slot) => readContainerSlot(deckProps, slot) !== undefined,
    );
    if (slots.length === 0 || module.bindDeck === undefined) continue;
    try {
      const props = Object.fromEntries(
        slots.map((slot) => [slot, readContainerSlot(deckProps, slot)]),
      );
      deckEmitters.push(module.bindDeck(props, { theme, options }));
    } catch (error) {
      if (!(error instanceof CapabilityError)) throw error;
      throw new BuildError([capabilityErrorToDiagnostic(error, "deck")]);
    }
  }

  const parsed = resolveSlides(container, modules, theme.theme, placementError);
  const { masters: parsedMasters, layoutIdByKey, slides, sections } = parsed;

  const mastersModule = modules.slideModules.get("slide-masters");
  if (parsedMasters.length > 0 && mastersModule === undefined) {
    throw new BuildError([
      diagnostic(
        parsedMasters[0]!.path,
        "missing-capability",
        "No capability module registered for slide-masters",
      ),
    ]);
  }
  const slideRequiringMasters = slides.find(
    (slide) =>
      slide.colorMapOverride !== undefined || slide.themeOverride !== undefined,
  );
  if (slideRequiringMasters !== undefined && mastersModule === undefined) {
    throw new BuildError([
      diagnostic(
        `deck/slide[${slideRequiringMasters.id}]`,
        "missing-capability",
        "No capability module registered for slide-masters",
      ),
    ]);
  }

  let boundSections:
    | {
        readonly extensions: readonly Extension[];
        emit(): { readonly xml: string };
      }
    | undefined;
  if (sections.length > 0) {
    const sectionsModule = [...modules.slideModules.values()].find(
      (module) => module.bindSections !== undefined,
    );
    if (sectionsModule === undefined) {
      throw new BuildError([
        diagnostic(
          "deck/section[1]",
          "missing-capability",
          "No capability module registered for section",
        ),
      ]);
    }
    boundSections = sectionsModule.bindSections!(sections);
  }

  const slideIndexById = new Map(
    slides.map((slide) => [slide.id, slide.index] as const),
  );
  const sharedCanvasRoots: DeclarationNode[] = [
    ...parsedMasters.flatMap((m) => m.canvasChildren),
    ...parsedMasters.flatMap((m) =>
      m.layouts.flatMap((l) => childNodes(l.node.children)),
    ),
  ];
  const document: DocumentResolveState = {
    yoga,
    usedExtensions: new Set(boundSections?.extensions ?? []),
    resourceClaims: new Map(),
    fontUsages: new Map(),
    morphNames: new Map(),
    reservedObjectNames: collectExplicitObjectNames(
      slides,
      modules.declarations,
      sharedCanvasRoots,
    ),
    slideIndexById,
  };

  const resolvedMasters: InternalResolvedSlideMaster[] = [];
  const masterObservations: ResolvedMaster[] = [];
  const masterByKey = new Map<string, InternalResolvedSlideMaster>();
  const masterByLayoutKey = new Map<string, InternalResolvedSlideMaster>();
  const layoutByKey = new Map<string, InternalResolvedSlideLayout>();
  const parsedLayoutByKey = new Map<
    string,
    { readonly master: ParsedMasterSpec; readonly layout: ParsedLayoutSpec }
  >();
  const continuityByLayoutKey = new Map<
    string,
    ReadonlyMap<string, boolean | undefined>
  >();

  const bgModule =
    modules.containerSlots.owners.slide.get("background") ??
    modules.containerSlots.owners.slide.get("style.background");

  for (const parsedMaster of parsedMasters) {
    let masterThemeBase: ThemeContext;
    try {
      masterThemeBase = createThemeContext(
        parsedMaster.theme,
        deckProps["style"] as Record<string, unknown> | undefined,
        { colorMap: parsedMaster.colorMap, fontEnvironment },
      );
      if (parsedMaster.style !== undefined) {
        masterThemeBase = masterThemeBase.withTextStyle(
          textStyleFrom(parsedMaster.style, masterThemeBase),
        );
      }
    } catch (error) {
      if (!(error instanceof CapabilityError)) throw error;
      throw new BuildError([
        capabilityErrorToDiagnostic(error, parsedMaster.path),
      ]);
    }
    const masterCapResult = yield* resolveOwnerSlideCapabilities({
      type: "slide-master",
      props: parsedMaster.props,
      path: parsedMaster.path,
      modules,
      dimensions: size,
      document,
      options,
      theme: masterThemeBase,
    });
    const bgModule =
      modules.containerSlots.owners.master.get("background") ??
      modules.containerSlots.owners.master.get("style.background");
    const footerModule =
      modules.containerSlots.owners.master.get("footerPlaceholders");
    let masterBackground: ResolvedSlideCapabilityRecord | undefined;
    if (parsedMaster.background !== undefined) {
      if (bgModule === undefined) {
        throw new BuildError([
          diagnostic(
            parsedMaster.path,
            "missing-capability",
            "No capability module registered for SlideMaster.background",
          ),
        ]);
      }
      masterBackground = yield* resolveMasterOrLayoutSlideCapability({
        module: bgModule,
        targetType: "slide-master",
        props: { background: parsedMaster.background },
        path: parsedMaster.path,
        dimensions: size,
        theme: masterThemeBase,
        options,
        slideNumber: 1,
        document,
      });
    }
    let masterFooterPlaceholders: ResolvedSlideCapabilityRecord | undefined;
    if (parsedMaster.footerPlaceholders !== undefined) {
      if (footerModule === undefined) {
        throw new BuildError([
          diagnostic(
            parsedMaster.path,
            "missing-capability",
            "No capability module registered for SlideMaster.footerPlaceholders",
          ),
        ]);
      }
      masterFooterPlaceholders = yield* resolveMasterOrLayoutSlideCapability({
        module: footerModule,
        targetType: "slide-master",
        props: { footerPlaceholders: parsedMaster.footerPlaceholders },
        path: parsedMaster.path,
        dimensions: size,
        theme: masterThemeBase,
        options,
        slideNumber: 1,
        document,
      });
    }
    const masterPlaceholderVisuals =
      parsedMaster.placeholders !== undefined && mastersModule !== undefined
        ? yield* resolveMasterOrLayoutSlideCapability({
            module: mastersModule,
            targetType: "slide-master",
            props: { placeholders: parsedMaster.placeholders },
            path: parsedMaster.path,
            dimensions: size,
            theme: masterThemeBase,
            options,
            slideNumber: 1,
            document,
          })
        : undefined;
    const masterShared = yield* resolveSharedCanvasLayers({
      children: parsedMaster.canvasChildren.map(capabilityChild),
      path: parsedMaster.path,
      style: parsedMaster.style,
      modules,
      dimensions: size,
      options,
      theme: masterThemeBase,
      document,
      initialNextId: 2 + Object.keys(parsedMaster.placeholders ?? {}).length,
    });
    const masterPlaceholders = buildResolvedPlaceholders(
      parsedMaster.placeholders,
      undefined,
      parsedMaster.textStyles,
      size,
    );

    const resolvedLayouts: InternalResolvedSlideLayout[] = [];
    const observedLayouts: ResolvedSlideLayout[] = [];

    for (const parsedLayout of parsedMaster.layouts) {
      parsedLayoutByKey.set(parsedLayout.key, {
        master: parsedMaster,
        layout: parsedLayout,
      });
      let layoutThemeBase = masterThemeBase;
      if (
        parsedLayout.data.themeOverride !== undefined ||
        parsedLayout.data.colorMapOverride !== undefined
      ) {
        layoutThemeBase = layoutThemeBase.withNativeOverrides(
          parsedLayout.data.themeOverride,
          parsedLayout.data.colorMapOverride,
        );
      }
      if (parsedLayout.style !== undefined) {
        try {
          layoutThemeBase = layoutThemeBase.withTextStyle(
            textStyleFrom(parsedLayout.style, layoutThemeBase),
          );
        } catch (error) {
          if (!(error instanceof CapabilityError)) throw error;
          throw new BuildError([
            capabilityErrorToDiagnostic(error, parsedLayout.path),
          ]);
        }
      }
      const layoutCapResult = yield* resolveOwnerSlideCapabilities({
        type: "slide-layout",
        props: parsedLayout.props,
        path: parsedLayout.path,
        modules,
        dimensions: size,
        document,
        options,
        theme: layoutThemeBase,
      });
      const mergedContinuity = new Map<string, boolean | undefined>(
        masterCapResult.continuityByDeclaration,
      );
      for (const [decl, match] of layoutCapResult.continuityByDeclaration) {
        if (match !== undefined) {
          mergedContinuity.set(decl, match);
        }
      }
      continuityByLayoutKey.set(parsedLayout.key, mergedContinuity);

      const bgModule =
        modules.containerSlots.owners.layout.get("background") ??
        modules.containerSlots.owners.layout.get("style.background");
      const footerModule =
        modules.containerSlots.owners.layout.get("footerPlaceholders");
      let layoutBackground: ResolvedSlideCapabilityRecord | undefined;
      if (parsedLayout.background !== undefined) {
        if (bgModule === undefined) {
          throw new BuildError([
            diagnostic(
              parsedLayout.path,
              "missing-capability",
              "No capability module registered for SlideLayout.background",
            ),
          ]);
        }
        layoutBackground = yield* resolveMasterOrLayoutSlideCapability({
          module: bgModule,
          targetType: "slide-layout",
          props: { background: parsedLayout.background },
          path: parsedLayout.path,
          dimensions: size,
          theme: layoutThemeBase,
          options,
          slideNumber: 1,
          document,
        });
      }
      let layoutFooterPlaceholders: ResolvedSlideCapabilityRecord | undefined;
      if (parsedLayout.footerPlaceholders !== undefined) {
        const masterFooter = effectiveFooterPlaceholders(parsedMaster);
        if (footerModule === undefined) {
          throw new BuildError([
            diagnostic(
              parsedLayout.path,
              "missing-capability",
              "No capability module registered for SlideLayout.footerPlaceholders",
            ),
          ]);
        }
        layoutFooterPlaceholders = yield* resolveMasterOrLayoutSlideCapability({
          module: footerModule,
          targetType: "slide-layout",
          props: { footerPlaceholders: parsedLayout.footerPlaceholders },
          ...(masterFooter === undefined
            ? {}
            : {
                inheritance: {
                  master: {
                    footerPlaceholders: masterFooter,
                  },
                },
              }),
          path: parsedLayout.path,
          dimensions: size,
          theme: layoutThemeBase,
          options,
          slideNumber: 1,
          document,
        });
      }
      const layoutPlaceholderVisuals =
        parsedLayout.placeholders !== undefined && mastersModule !== undefined
          ? yield* resolveMasterOrLayoutSlideCapability({
              module: mastersModule,
              targetType: "slide-layout",
              props: { placeholders: parsedLayout.placeholders },
              path: parsedLayout.path,
              dimensions: size,
              theme: layoutThemeBase,
              options,
              slideNumber: 1,
              document,
            })
          : undefined;
      const layoutShared = yield* resolveSharedCanvasLayers({
        children: parsedLayout.node.children.map(capabilityChild),
        path: parsedLayout.path,
        style: parsedLayout.style,
        modules,
        dimensions: size,
        options,
        theme: layoutThemeBase,
        document,
        initialNextId: 2 + Object.keys(parsedLayout.placeholders ?? {}).length,
      });
      const layoutPlaceholders = buildResolvedPlaceholders(
        parsedLayout.placeholders,
        parsedMaster.placeholders,
        parsedMaster.textStyles,
        size,
      );

      const resolvedLayout: InternalResolvedSlideLayout = {
        key: parsedLayout.key,
        masterKey: parsedMaster.key,
        ...parsedLayout.data,
        ...(parsedLayout.placeholders === undefined
          ? {}
          : { placeholders: parsedLayout.placeholders }),
        ...(layoutBackground === undefined
          ? {}
          : { background: layoutBackground }),
        ...(layoutFooterPlaceholders === undefined
          ? {}
          : { footerPlaceholders: layoutFooterPlaceholders }),
        ...(layoutPlaceholderVisuals === undefined
          ? {}
          : { placeholderVisuals: layoutPlaceholderVisuals }),
        ...(layoutShared.layers.length === 0
          ? {}
          : { layers: layoutShared.layers }),
        ...(layoutCapResult.slideCapabilities.length > 0
          ? { slideCapabilities: layoutCapResult.slideCapabilities }
          : {}),
      };
      resolvedLayouts.push(resolvedLayout);
      layoutByKey.set(parsedLayout.key, resolvedLayout);
      observedLayouts.push({
        ...parsedLayout.data,
        objects: layoutShared.objects,
        placeholders: layoutPlaceholders,
        ...(Object.keys(layoutCapResult.capabilities).length > 0
          ? { capabilities: layoutCapResult.capabilities }
          : {}),
      });
    }

    const resolvedMaster: InternalResolvedSlideMaster = {
      key: parsedMaster.key,
      id: parsedMaster.id,
      ...(parsedMaster.name === undefined ? {} : { name: parsedMaster.name }),
      ...(parsedMaster.preserve === undefined
        ? {}
        : { preserve: parsedMaster.preserve }),
      theme: parsedMaster.theme,
      themeContext: masterThemeBase,
      colorMap: parsedMaster.colorMap,
      ...(parsedMaster.headerFooter === undefined
        ? {}
        : { headerFooter: parsedMaster.headerFooter }),
      ...(masterBackground === undefined
        ? {}
        : { background: masterBackground }),
      ...(masterFooterPlaceholders === undefined
        ? {}
        : { footerPlaceholders: masterFooterPlaceholders }),
      ...(masterPlaceholderVisuals === undefined
        ? {}
        : { placeholderVisuals: masterPlaceholderVisuals }),
      ...(masterShared.layers.length === 0
        ? {}
        : { layers: masterShared.layers }),
      ...(parsedMaster.placeholders === undefined
        ? {}
        : { placeholders: parsedMaster.placeholders }),
      ...(parsedMaster.textStyles === undefined
        ? {}
        : { textStyles: parsedMaster.textStyles }),
      ...(masterCapResult.slideCapabilities.length > 0
        ? { slideCapabilities: masterCapResult.slideCapabilities }
        : {}),
      layouts: resolvedLayouts,
    };
    masterByKey.set(parsedMaster.key, resolvedMaster);
    resolvedMasters.push(resolvedMaster);
    for (const resolvedLayout of resolvedLayouts) {
      masterByLayoutKey.set(resolvedLayout.key, resolvedMaster);
    }
    masterObservations.push({
      id: parsedMaster.id,
      ...(parsedMaster.name === undefined ? {} : { name: parsedMaster.name }),
      ...(parsedMaster.preserve === undefined
        ? {}
        : { preserve: parsedMaster.preserve }),
      ...(parsedMaster.explicitColorMap === undefined
        ? {}
        : { colorMap: parsedMaster.explicitColorMap }),
      ...(parsedMaster.headerFooter === undefined
        ? {}
        : { headerFooter: parsedMaster.headerFooter }),
      objects: masterShared.objects,
      placeholders: masterPlaceholders,
      ...(Object.keys(masterCapResult.capabilities).length > 0
        ? { capabilities: masterCapResult.capabilities }
        : {}),
      layouts: observedLayouts,
    });
  }

  const resolvedSlides: ResolvedSlideResult[] = [];
  for (const parsedSlide of slides) {
    options.signal?.throwIfAborted();
    const boundMaster =
      parsedSlide.layoutKey === undefined
        ? undefined
        : masterByLayoutKey.get(parsedSlide.layoutKey);
    const boundLayout =
      parsedSlide.layoutKey === undefined
        ? undefined
        : layoutByKey.get(parsedSlide.layoutKey);
    let slideThemeBase: ThemeContext;
    if (boundMaster !== undefined) {
      slideThemeBase = createThemeContext(
        boundMaster.theme,
        deckProps["style"] as Record<string, unknown> | undefined,
        { colorMap: boundMaster.colorMap, fontEnvironment },
      );
      if (
        boundLayout?.themeOverride !== undefined ||
        boundLayout?.colorMapOverride !== undefined
      ) {
        slideThemeBase = slideThemeBase.withNativeOverrides(
          boundLayout.themeOverride,
          boundLayout.colorMapOverride,
        );
      }
    } else {
      slideThemeBase = theme;
    }
    if (
      parsedSlide.themeOverride !== undefined ||
      parsedSlide.colorMapOverride !== undefined
    ) {
      slideThemeBase = slideThemeBase.withNativeOverrides(
        parsedSlide.themeOverride,
        parsedSlide.colorMapOverride,
      );
    }

    const parsedOwner =
      parsedSlide.layoutKey === undefined
        ? undefined
        : parsedLayoutByKey.get(parsedSlide.layoutKey);
    const parsedMaster = parsedOwner?.master;
    const parsedLayout = parsedOwner?.layout;

    const slideNodeProps = readInternalDeclarationProps(parsedSlide.node);
    const slideStyleObj = slideNodeProps["style"];
    const hasSlideStyleBackground =
      typeof slideStyleObj === "object" &&
      slideStyleObj !== null &&
      !Array.isArray(slideStyleObj) &&
      Object.hasOwn(slideStyleObj, "background") &&
      (slideStyleObj as Readonly<Record<string, unknown>>)["background"] !==
        undefined;
    let inheritedBackground: ResolvedSlideCapabilityRecord | undefined;
    if (
      !Object.hasOwn(slideNodeProps, "background") &&
      !hasSlideStyleBackground &&
      parsedSlide.layoutKey !== undefined &&
      bgModule !== undefined
    ) {
      const inheritedDecl =
        parsedLayout?.background ?? parsedMaster?.background;
      if (inheritedDecl !== undefined) {
        inheritedBackground = yield* resolveMasterOrLayoutSlideCapability({
          module: bgModule,
          targetType: "slide",
          props: { background: inheritedDecl },
          path: `deck/slide[${parsedSlide.id}]`,
          dimensions: size,
          theme: slideThemeBase,
          options,
          slideNumber: parsedSlide.index,
          document,
        });
      }
    }

    const masterFooter = effectiveFooterPlaceholders(parsedMaster);
    const layoutFooter = effectiveFooterPlaceholders(parsedLayout);
    const inheritance: SlideMasterInheritanceContext | undefined =
      parsedMaster !== undefined || parsedLayout !== undefined
        ? {
            ...(parsedMaster === undefined
              ? {}
              : {
                  master: {
                    ...(parsedMaster.headerFooter === undefined
                      ? {}
                      : { headerFooter: parsedMaster.headerFooter }),
                    ...(masterFooter === undefined
                      ? {}
                      : { footerPlaceholders: masterFooter }),
                  },
                }),
            ...(parsedLayout === undefined
              ? {}
              : {
                  layout: {
                    ...(parsedLayout.headerFooter === undefined
                      ? {}
                      : { headerFooter: parsedLayout.headerFooter }),
                    ...(layoutFooter === undefined
                      ? {}
                      : { footerPlaceholders: layoutFooter }),
                  },
                }),
          }
        : undefined;

    const slideShowsMaster = parsedSlide.showMasterShapes ?? true;
    const layoutShowsMaster = boundLayout?.showMasterShapes ?? true;
    const activeMasterLayers =
      slideShowsMaster &&
      layoutShowsMaster &&
      (boundMaster?.layers?.length ?? 0) > 0
        ? boundMaster!.layers
        : undefined;
    const activeLayoutLayers =
      slideShowsMaster && (boundLayout?.layers?.length ?? 0) > 0
        ? boundLayout!.layers
        : undefined;

    resolvedSlides.push(
      yield* resolveSlideDeclaration(
        parsedSlide,
        modules,
        size,
        document,
        options,
        slideThemeBase,
        layoutIdByKey,
        layoutByKey,
        masterByKey,
        parsedSlide.layoutKey === undefined
          ? undefined
          : continuityByLayoutKey.get(parsedSlide.layoutKey),
        inheritedBackground,
        activeMasterLayers,
        activeLayoutLayers,
        inheritance,
      ),
    );
  }

  const morphDiagnostics: BuildDiagnostic[] = [];
  for (let index = 0; index < slides.length; index += 1) {
    const current = slides[index];
    const currentResult = resolvedSlides[index];
    if (
      current === undefined ||
      currentResult === undefined ||
      !currentResult.matchContinuityKinds
    ) {
      continue;
    }
    const sourceIndexes = new Set<number>();
    if (!current.hidden) {
      let priorVisible = index - 1;
      while (priorVisible >= 0 && slides[priorVisible]?.hidden === true)
        priorVisible -= 1;
      if (priorVisible >= 0) sourceIndexes.add(priorVisible);
    }
    for (
      let sourceIndex = 0;
      sourceIndex < resolvedSlides.length;
      sourceIndex += 1
    ) {
      if (
        sourceIndex !== index &&
        resolvedSlides[sourceIndex]?.linkedSlideIndexes.has(current.index)
      ) {
        sourceIndexes.add(sourceIndex);
      }
    }
    for (const [key, object] of currentResult.morphObjects) {
      for (const sourceIndex of sourceIndexes) {
        const source = resolvedSlides[sourceIndex]?.morphObjects.get(key);
        if (source === undefined || source.kind === object.kind) continue;
        morphDiagnostics.push(
          diagnostic(
            object.path,
            "morph-object-kind-mismatch",
            `Native object ${object.name} (handle "${getMorphKeyLabel(key)}") corresponds to ${source.kind} on source slide ${slides[sourceIndex]?.id} and ${object.kind} on current slide; only matching native object kinds are supported`,
          ),
        );
      }
    }
  }
  if (morphDiagnostics.length > 0) throw new BuildError(morphDiagnostics);

  const slideObservations: ResolvedSlide[] = resolvedSlides.map(
    ({ observation }) => observation,
  );
  const report: ResolutionReport = deepFreeze({
    evidence: "generation",
    ...(typeof title === "string" ? { title } : {}),
    dimensions: { width: size.width, height: size.height },
    extensions: [...document.usedExtensions],
    fonts: summarizeDocumentFonts(document.fontUsages),
    ...(masterObservations.length > 0 ? { masters: masterObservations } : {}),
    slides: slideObservations,
  });
  const query = createBuildQuery(
    resolvedSlides.map((slide, index) => ({
      observation: report.slides[index]!,
      dimensions: report.dimensions,
      content: slide.internal.content,
    })),
  );
  const resolution: Resolution = Object.freeze({
    report,
    slides: query.slides,
    slide: (id: string) => query.slide(id),
  });
  const internal: InternalResolution = {
    dimensions: size,
    ...(typeof title === "string" ? { title } : {}),
    theme,
    ...(resolvedMasters.length > 0 ? { masters: resolvedMasters } : {}),
    ...(mastersModule?.mastersCanvas === undefined
      ? {}
      : { mastersCanvas: mastersModule.mastersCanvas }),
    ...(mastersModule?.mastersEmitDriver === undefined
      ? {}
      : { mastersEmitDriver: mastersModule.mastersEmitDriver }),
    sections,
    ...(boundSections === undefined ? {} : { sectionsEmitter: boundSections }),
    ...(deckEmitters.length === 0 ? {} : { deckEmitters }),
    slides: resolvedSlides.map(({ internal: slideInternal }) => slideInternal),
    resourceClaims: document.resourceClaims,
  };
  registerInternalResolution(resolution, internal);
  return resolution;
}

export function createResolver(
  modules: readonly CapabilityModule[],
  catalog: readonly ContainerSlotDeclaration[] = [],
  defaultFonts: readonly (Font | FontProvider)[] = [],
  loadPlacement = async () => createPlacementValidator(corePlacements),
) {
  const bound = bindCapabilityModules(modules, catalog);

  return async function resolve(
    declaration: DeclarationContainer | DeclarationNode,
    options: ResolveOptions = {},
  ): Promise<Resolution> {
    const validatedOptions = validateResolveOptions(options);
    validatedOptions.signal?.throwIfAborted();
    const snapshot = captureDeclaration(declaration);
    const [yoga, placementError] = await Promise.all([
      import("yoga-layout"),
      loadPlacement(),
    ]);
    return completeResolveWork(
      resolveDocument(
        snapshot,
        bound,
        validatedOptions,
        createFontEnvironment([
          ...(validatedOptions.fonts ?? []),
          ...defaultFonts,
        ]),
        yoga.default,
        placementError,
      ),
      validatedOptions.signal,
    );
  };
}

function validateBoundSlideCapability(bound: unknown): BoundSlideCapability {
  if (typeof bound !== "object" || bound === null) {
    throw new CapabilityError(
      "invalid-capability-binding",
      "Slide capability bindSlide() must return a resolveSlide handler",
    );
  }
  const candidate = bound as {
    readonly resolveSlide?: unknown;
  };
  if (typeof candidate.resolveSlide !== "function") {
    throw new CapabilityError(
      "invalid-capability-binding",
      "Slide capability bindSlide() must return a resolveSlide handler",
    );
  }
  return bound as BoundSlideCapability;
}

function bindCapabilityModules(
  modules: readonly CapabilityModule[],
  catalog: readonly ContainerSlotDeclaration[],
): BoundCapabilityRegistry {
  const declarations = new Map<
    string,
    ObjectCapabilityModule | TransparentCapabilityModule
  >();
  const slideModules = new Map<string, SlideCapabilityModule>();
  for (const module of modules) {
    if (typeof module !== "object" || module === null) {
      throw new BuildError([
        diagnostic(
          "build.modules",
          "invalid-capability-module",
          "Capability module must be an object",
        ),
      ]);
    }
    const slideModule =
      "bindSlide" in module &&
      typeof module.bindSlide === "function" &&
      !("bind" in module) &&
      !("parse" in module)
        ? (module as SlideCapabilityModule)
        : undefined;
    const objectModule =
      "bind" in module &&
      typeof module.bind === "function" &&
      !("parse" in module) &&
      !("bindSlide" in module)
        ? (module as ObjectCapabilityModule)
        : undefined;
    if (slideModule === undefined && objectModule === undefined) {
      const rawDeclaration = (module as { declaration?: unknown }).declaration;
      const declarationLabel =
        typeof rawDeclaration === "string" && rawDeclaration.trim() !== ""
          ? rawDeclaration
          : "<unknown>";
      throw new BuildError([
        diagnostic(
          "build.modules",
          "invalid-capability-module",
          `Capability module ${declarationLabel} must implement the bound bind() or bindSlide() contract`,
        ),
      ]);
    }
    if (
      typeof module.declaration !== "string" ||
      module.declaration.trim() === ""
    ) {
      throw new BuildError([
        diagnostic(
          "build.modules",
          "invalid-capability-module",
          "Capability module declaration must be a non-empty string",
        ),
      ]);
    }
    if (slideModule !== undefined) {
      if (slideModules.has(slideModule.declaration)) {
        throw new BuildError([
          diagnostic(
            "build.modules",
            "duplicate-capability",
            "Duplicate capability module declaration",
          ),
        ]);
      }
      slideModules.set(slideModule.declaration, slideModule);
      for (const transparent of slideModule.transparentDeclarations ?? []) {
        if (
          typeof transparent.declaration !== "string" ||
          transparent.declaration.trim() === ""
        ) {
          throw new BuildError([
            diagnostic(
              "build.modules",
              "invalid-capability-module",
              "Capability module declaration must be a non-empty string",
            ),
          ]);
        }
        if (
          !("compileDeclaration" in transparent) ||
          typeof transparent.compileDeclaration !== "function"
        ) {
          throw new BuildError([
            diagnostic(
              "build.modules",
              "invalid-capability-module",
              `Transparent declaration ${transparent.declaration} must implement compileDeclaration()`,
            ),
          ]);
        }
        if (declarations.has(transparent.declaration)) {
          throw new BuildError([
            diagnostic(
              "build.modules",
              "duplicate-capability",
              "Duplicate capability module declaration",
            ),
          ]);
        }
        declarations.set(transparent.declaration, transparent);
      }
    } else if (objectModule !== undefined) {
      if (declarations.has(objectModule.declaration)) {
        throw new BuildError([
          diagnostic(
            "build.modules",
            "duplicate-capability",
            "Duplicate capability module declaration",
          ),
        ]);
      }
      declarations.set(objectModule.declaration, objectModule);
    }
  }
  return {
    declarations,
    slideModules,
    containerSlots: createContainerSlotRegistry(slideModules.values(), catalog),
  };
}
