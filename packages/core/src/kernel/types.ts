import type { LinkTarget } from "#/kernel/author-schemas.ts";
import type { ContainerSlots } from "#/kernel/container-slots.ts";
import type { DateTimeFormat } from "#/kernel/date-time-format.ts";
import type { LayoutStyle } from "#/kernel/layout-schemas.ts";
import type {
  FooterPlaceholders,
  HeaderFooter,
  ResolvedMaster,
} from "#/kernel/masters.ts";
import type { NativeMechanismDefinition } from "#/kernel/mechanisms.ts";
import type { MorphKey } from "#/kernel/morph.ts";
import type {
  LayoutPlaceholderSpec,
  MasterPlaceholderSpec,
  MasterTextStyles,
  PlaceholderResolutionContext,
} from "#/kernel/placeholders.ts";
import type { TimingContribution } from "#/kernel/pptx-write/timing.ts";
import type { ResolveWork } from "#/kernel/resolve-work.ts";
import {
  formatBaseline,
  targets,
  type BuildDiagnostic,
  type BuildOptions,
  type EmitOptions,
  type Extension,
  type FontEmbeddingMode,
  type PreviewError,
  type PreviewPlaceholder,
  type ResolveOptions,
  type Target,
  type TargetName,
} from "#/kernel/stage-options.ts";
import type {
  ColorMap,
  ColorMapOverride,
  Theme,
  ThemeContext,
  ThemeOverride,
} from "#/kernel/theme.ts";

export type { AuthorId } from "#/kernel/author-ids.ts";
export type {
  BackgroundRef,
  DeckCoreProps,
  LinkTarget,
  PlaceholderSize,
  SectionProps,
  SlideBackground,
  SlideDateTimeValue,
  SlideFooterValue,
  SlideNumberValue,
  SlideCoreProps,
  SlideStyle,
} from "#/kernel/author-schemas.ts";
export type {
  LayoutLength,
  LayoutSpacing,
  LayoutStyle,
  NonNegativeLayoutSpacing,
  PaddingStyle,
} from "#/kernel/layout-schemas.ts";

export type {
  BackgroundValue,
  BorderObject,
  BorderStyle,
  BorderValue,
  BoxShadowValue,
  ColorValue,
  Font,
  FontFace,
  FontFaceStyle,
  FontOptions,
  FontReference,
  FontSize,
  GradientStop,
  HexColor,
  ImageBackground,
  ImageBackgroundFit,
  ImageBackgroundPosition,
  LineHeight,
  LinearGradient,
  NativeColorSlot,
  ResolvedColor,
  ResolvedThemeFont,
  TextAlignment,
  TextStyle,
  VisualStyle,
  RadialGradient,
  Shadow,
  Theme,
  ThemeColor,
  ThemeContext,
  ThemeFontSlot,
  ThemeInput,
  ThemeShade,
} from "#/kernel/theme.ts";

export type {
  DateTimeFooterPlaceholderSpec,
  FooterPlaceholderSpec,
  FooterPlaceholders,
  HeaderFooter,
  ResolvedMaster,
  ResolvedPlaceholder,
  ResolvedSlideLayout,
  SlideLayoutCoreDataProps,
  SlideLayoutDefinition,
  SlideLayoutCoreProps,
  SlideLayoutType,
  SlideMasterCoreProps,
} from "#/kernel/masters.ts";
export type {
  ContentPlaceholderRole,
  EmptyPlaceholderMap,
  LayoutContentPlaceholderRole,
  LayoutPlaceholderSpec,
  MasterPlaceholderMap,
  MasterPlaceholderRole,
  MasterPlaceholderSpec,
  MasterTextStyles,
  NativePlaceholderRef,
  PlaceholderLevelStyle,
  PlaceholderListStyles,
  PlaceholderMap,
  PlaceholderOrient,
  PlaceholderResolutionContext,
  PlaceholderStyle,
  TextList,
  TextPlaceholderRole,
} from "#/kernel/placeholders.ts";

export { formatBaseline, targets };
export type {
  BuildOptions,
  EmitOptions,
  Extension,
  FontEmbeddingMode,
  ResolveOptions,
  Target,
  TargetName,
};

// SlideBackground is derived from slideBackgroundSchema in author-schemas.ts.

export type Rect = {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
};

export type FontStyleDescriptor = {
  readonly family: string;
  readonly weight: number;
  readonly style: "normal" | "italic";
};

export type UnmeasuredFontIssue = FontStyleDescriptor & {
  /** Present when reason === "missing-glyphs": deduplicated visible non-whitespace characters mapped to .notdef. */
  readonly missingGlyphs?: readonly string[];
};

/** Tri-state text layout metrics distinguishing measured fit/overflow from unmeasured font or glyph gaps. */
export type TextMetrics =
  | {
      readonly status: "measured";
      readonly available: {
        readonly width: number;
        readonly height: number;
      };
      readonly content: {
        readonly width: number;
        readonly height: number;
        readonly lineCount: number;
      };
      readonly fits: boolean;
    }
  | {
      readonly status: "unmeasured";
      readonly reason: "missing-font-resource" | "missing-glyphs";
      readonly fonts: readonly UnmeasuredFontIssue[];
    };

/** Document-level summary of a referenced font face style, its resource status, glyph gaps, and reference paths. */
export type FontUsage = {
  readonly family: string;
  readonly weight: number;
  readonly style: "normal" | "italic";
  readonly hasResource: boolean;
  readonly substitute?: boolean;
  readonly embeddable?: boolean;
  readonly missingGlyphs?: readonly string[];
  readonly paths: readonly string[];
};

export type ResolvedFooterSlot = {
  readonly format?: DateTimeFormat;
  readonly box: Rect;
  readonly text: string;
  readonly textMetrics: TextMetrics;
};

export type ResolvedFooter = {
  readonly dateTime?: ResolvedFooterSlot;
  readonly footer?: ResolvedFooterSlot;
  readonly slideNumber?: ResolvedFooterSlot;
};

// LayoutLength, LayoutSpacing, LayoutStyle, PaddingStyle, and LinkTarget are derived from Zod schemas.

/** Link properties registered by core as relationships or slide actions for native object capabilities to write out. */
export type NativeLink = {
  readonly relationshipId?: string;
  readonly action?: string;
};

export type ScreenPoint = {
  readonly x: number;
  readonly y: number;
};

export type ObjectTransform = {
  readonly angle: number;
  readonly flipH: boolean;
  readonly flipV: boolean;
};

/** Media playback interval in milliseconds. */
export type MediaTrim = {
  /** Start position measured from the beginning of the source. */
  readonly start?: number | undefined;
  /**
   * End position from the beginning, or the amount to remove from the end.
   * An absolute position requires a known source duration when looping.
   */
  readonly end?: number | { readonly fromEnd: number } | undefined;
};

export type ResolvedVideo = Readonly<
  {
    readonly contentType: "video/mp4";
    readonly autoPlay: boolean;
    readonly loop: boolean;
    readonly muted: boolean;
    readonly volume: number;
    readonly trim?: MediaTrim;
  } & (
    | { readonly kind: "embedded" }
    | { readonly kind: "external"; readonly url: string }
  )
>;

export type AudioContentType = "audio/mpeg" | "audio/wav" | "audio/mp4";

export type ResolvedAudio = Readonly<
  {
    readonly autoPlay: boolean;
    readonly loop: boolean;
    readonly muted: boolean;
    readonly volume: number;
    readonly trim?: MediaTrim;
    readonly hideDuringShow: boolean;
  } & (
    | { readonly kind: "embedded"; readonly contentType: AudioContentType }
    | {
        readonly kind: "external";
        readonly url: string;
        /** Content type inferred from a recognized URL suffix when available. */
        readonly contentType?: AudioContentType;
      }
  )
>;

export type ResolvedImage =
  | {
      readonly kind: "embedded";
      readonly contentType: string;
      readonly width: number;
      readonly height: number;
    }
  | {
      readonly kind: "external";
      readonly id?: string;
      readonly path: string;
      readonly url: string;
      readonly placeholder: PreviewPlaceholder;
    };

export type ResolvedObject = {
  readonly id: number;
  readonly kind: string;
  readonly name: string;
  /** Author id declared on the source node; numeric `id` remains the build observation identity. */
  readonly authorId?: string;
  readonly path: string;
  readonly placeholder?: string;
  readonly geometry?: string;
  readonly box?: Rect;
  readonly bounds?: Rect;
  readonly corners?: readonly [
    ScreenPoint,
    ScreenPoint,
    ScreenPoint,
    ScreenPoint,
  ];
  readonly transform?: ObjectTransform;
  readonly gridArea?: Rect;
  readonly text?: string;
  readonly textMetrics?: TextMetrics;
  readonly image?: ResolvedImage;
  readonly video?: ResolvedVideo;
  readonly audio?: ResolvedAudio;
  readonly link?: string;
  readonly table?: ResolvedTable;
  readonly members?: readonly ResolvedObject[];
};

export type LayoutChildReference = {
  readonly kind: "layout" | "object";
  readonly id: number;
};

export type ResolvedLayout = {
  readonly id: number;
  readonly authorId?: string;
  readonly path: string;
  readonly box: Rect;
  readonly gridArea?: Rect;
  readonly columnWidths?: readonly number[];
  readonly rowHeights?: readonly number[];
  readonly children: readonly LayoutChildReference[];
};

export type ResolvedTableRow = {
  readonly index: number;
  readonly id?: string;
  readonly path: string;
  readonly y: number;
  readonly height: number;
  readonly box: Rect;
};

export type ResolvedTableCell = {
  readonly row: number;
  readonly column: number;
  readonly rowSpan: number;
  readonly colSpan: number;
  readonly id?: string;
  readonly path: string;
  readonly box: Rect;
  readonly text: string;
  readonly textMetrics: TextMetrics;
};

/** Table report retains zero-based row and column indexes, corresponding one-to-one with native merge extents. */
export type ResolvedTable = {
  readonly columns: readonly number[];
  readonly rows: readonly ResolvedTableRow[];
  /** Unconditional anchor cell observations in row-major order. */
  readonly cells: readonly ResolvedTableCell[];
  readonly merges: readonly {
    readonly row: number;
    readonly column: number;
    readonly rowSpan: number;
    readonly colSpan: number;
  }[];
};

/** Read-only review metadata in slide pixels, independent of the slide canvas. */
export type ResolvedComment = {
  readonly id?: string;
  readonly path: string;
  readonly author: string;
  readonly initials: string;
  readonly position: ScreenPoint;
  /** XML date-time as written, including the timezone if one was supplied. */
  readonly createdAt?: string;
  readonly text: string;
};

export type ResolvedSlide = {
  /** Page author id; also the stable identifier written to the slide part. */
  readonly id: string;
  /** Author id declared on the Slide, retained as the explicit author observation for pages. */
  readonly authorId?: string;
  readonly index: number;
  readonly path: string;
  readonly layout?: string;
  readonly section?: string;
  readonly hidden?: boolean;
  readonly showMasterPlaceholderAnimations?: boolean;
  readonly objects: readonly ResolvedObject[];
  readonly layouts?: readonly ResolvedLayout[];
  readonly comments?: readonly ResolvedComment[];
  readonly footer?: ResolvedFooter;
  readonly capabilities?: Readonly<Record<string, unknown>>;
};

export type ResolutionDimensionsSummary = {
  readonly width: number;
  readonly height: number;
};

export type ResolutionReport = {
  readonly evidence: "generation";
  readonly title?: string;
  readonly dimensions: ResolutionDimensionsSummary;
  readonly extensions: readonly Extension[];
  readonly fonts: readonly FontUsage[];
  readonly masters?: readonly ResolvedMaster[];
  readonly slides: readonly ResolvedSlide[];
};

export type Resolution = {
  readonly report: ResolutionReport;
  readonly slides: readonly SlideLocator[];
  slide(id: string): SlideLocator;
};

export type BuildReport = {
  readonly evidence: "generation";
  readonly title?: string;
  readonly dimensions: ResolutionDimensionsSummary;
  readonly target: {
    readonly name: string;
    readonly format: typeof formatBaseline;
    readonly extensions: readonly Extension[];
  };
  readonly extensions: readonly Extension[];
  readonly fonts: readonly FontUsage[];
  readonly masters?: readonly ResolvedMaster[];
  readonly slides: readonly ResolvedSlide[];
};

export type BuildResult = {
  readonly pptx: Uint8Array;
  readonly report: BuildReport;
  readonly slides: readonly SlideLocator[];
  slide(id: string): SlideLocator;
};

export type EmitResult = {
  readonly pptx: Uint8Array;
  readonly report: BuildReport;
};

export type ResolvedResource = {
  readonly part: string;
  readonly contentType: string;
  readonly byteLength: number;
};

export type LocatorResource = ResolvedResource & {
  readonly objectId: number;
};

/** Read-only locator and field observation for formal content in a successful build. */
export type Locator = {
  readonly id?: string;
  readonly kind: string;
  readonly path: string;
  readonly box?: Rect;
  readonly bounds?: Rect;
  readonly corners?: readonly [
    ScreenPoint,
    ScreenPoint,
    ScreenPoint,
    ScreenPoint,
  ];
  readonly transform?: ObjectTransform;
  readonly text?: string;
  readonly textMetrics?: TextMetrics;
  readonly image?: ResolvedImage;
  readonly video?: ResolvedVideo;
  readonly audio?: ResolvedAudio;
  readonly gridArea?: Rect;
  readonly objects: readonly ResolvedObject[];
  readonly resources?: readonly LocatorResource[];
  /** Finds one author id in this locator scope without crossing the next named scope. */
  get(id: string): Locator;
  /** Lists matches for an author id in this locator scope; duplicates are already rejected by the build. */
  getAll(id: string): readonly Locator[];
  /** Direct structural child locators, including anonymous and named nodes. */
  children(): readonly Locator[];
  descendants(): readonly Locator[];
};

export type SlideLocator = Locator & {
  readonly id: string;
  readonly index: number;
  readonly dimensions: ResolutionDimensionsSummary;
  readonly footer?: ResolvedFooter;
};

/** Generic node in the React host tree, without exposing React or renderer internal objects. */
export type CapabilityElement = {
  readonly type: string;
  readonly props: Readonly<Record<string, unknown>>;
  readonly children: readonly CapabilityChild[];
  /** Identifies a declaration that must be a direct child of a slide. */
  readonly pageAffiliated?: boolean;
};

export type CapabilityChild =
  | CapabilityElement
  | { readonly type: "#text"; readonly text: string };

export type CapabilityInput = CapabilityElement;

/** Declaration data submitted by capability modules alongside native objects for consumption by slide modules of the same name. */
export type CapabilityAnnotation = {
  readonly capability: string;
  readonly value: unknown;
  /**
   * Annotation that may remain unconsumed when its capability's writer is trimmed.
   *
   * Object capabilities emit optional local declarations (for example an object awaiting an inherited
   * default effect). Capability-owned contribution resolution runs before missing-capability checks and
   * turns declarations with actual effects into required contributions; required annotations keep the
   * existing missing-capability diagnostic.
   */
  readonly optional?: boolean;
  /**
   * Resolver owned by the capability that produced this annotation.
   *
   * Producers attach it to every local declaration, including optional ones, so the formal build finds
   * the resolver from effective contributions rather than from registered modules or their order. The
   * build applies it once per capability before slide output and missing-capability checks, so a trimmed
   * writer does not change how the remaining declarations are interpreted.
   */
  readonly resolveContributions?: ContributionResolver;
};

/** Declaration data passed to slide modules after core supplements object identity and diagnostic locations. */
export type CapabilityContribution = CapabilityAnnotation & {
  readonly path: string;
  /** Only native object declarations carry this identity; transparent capability declarations do not generate object IDs. */
  readonly targetId?: number;
  /** Preorder index in the slide host tree to preserve ordering of transparent declarations and object members. */
  readonly order: number;
  /** Build-local declaration view that produced this contribution; never retained on an editable node. */
  readonly declaration?: CapabilityElement;
};

/**
 * Derives effective annotations for one capability from the current build tree.
 *
 * The build calls this before slide output and missing-capability checks, with only that capability's
 * contributions. The result must contain the effective replacements; hiding an annotation here also
 * means it no longer makes a trimmed capability mandatory.
 */
export type ContributionResolver = (
  children: readonly CapabilityChild[],
  contributions: readonly CapabilityContribution[],
) => readonly CapabilityContribution[];

export type CapabilityResource =
  | {
      readonly bytes: Uint8Array;
      readonly extension: string;
      readonly contentType: string;
      readonly relationshipType: string;
    }
  | {
      readonly externalTarget: string;
      readonly relationshipType: string;
    };

/** A slide native part and binary resources it references via part relationships. */
export type CapabilityPackagePart = {
  readonly part: {
    /** Fixed package-relative path or a template with one `{n}` sequence placeholder. */
    readonly pathTemplate: string;
    readonly contentType: string;
  };
  readonly relationshipType: string;
  /** Receives related part relationship IDs corresponding to relatedParts order. */
  readonly content: (
    relatedRelationshipIds: readonly string[],
  ) => string | Uint8Array;
  readonly relatedParts: readonly {
    readonly pathTemplate: string;
    readonly contentType: string;
    readonly relationshipType: string;
    readonly bytes: Uint8Array;
    /** Allocate through the package-wide sequence for this path template. */
    readonly independentSequence?: boolean;
  }[];
};

/** A package relationship target resolved by core while packaging a capability-provided part. */
export type CapabilityPartRelationshipTarget =
  | { readonly kind: "slide" }
  | { readonly kind: "part"; readonly key: string }
  | { readonly kind: "path"; readonly path: string };

export type CapabilityPartRelationship = {
  readonly relationshipType: string;
  readonly target: CapabilityPartRelationshipTarget;
};

/** A slide-owned part whose content, content type, and relationship declarations stay with the capability. */
export type CapabilitySlidePackagePart = {
  readonly part: {
    /** Fixed package-relative path or a template with one `{n}` sequence placeholder. */
    readonly pathTemplate: string;
    readonly contentType: string;
  };
  /** Relationship type from the current slide part to this part. */
  readonly slideRelationshipType: string;
  readonly relationships?: readonly CapabilityPartRelationship[];
  /** Receives relationship IDs corresponding to relationships order. */
  readonly content: (relationshipIds: readonly string[]) => string | Uint8Array;
};

/**
 * A deck-shared part registered once per build, such as a notes master.
 *
 * Core allocates its path and presentation relationship. The optional presentation element carries
 * the relationship ID so the capability owns the XML element while core owns schema placement.
 */
export type CapabilitySharedPackagePart = {
  readonly part: {
    /** Fixed package-relative path or a template with one `{n}` sequence placeholder. */
    readonly pathTemplate: string;
    readonly contentType: string;
  };
  /**
   * Relationship type from the presentation part to this part.
   *
   * Omit for a shared part that is only referenced by another capability part, such as a second
   * theme component. Such a part still receives a unique package path and can be targeted by a
   * `{ kind: "part", key }` relationship, but it has no presentation-level relationship.
   */
  readonly presentationRelationshipType?: string;
  readonly relationships?: readonly CapabilityPartRelationship[];
  readonly presentationElement?: {
    readonly position:
      | "before-slides"
      | "after-notes-master"
      | "after-notes-size";
    readonly content: (relationshipId: string) => string;
  };
  /** Optional markup for dependent slide parts referencing this shared part. */
  readonly renderSlideFragment?:
    | ((
        context: Pick<SlideEmitContext, "slideNumber" | "createTextFieldId">,
      ) => string)
    | undefined;
  readonly content: (relationshipIds: readonly string[]) => string | Uint8Array;
};

type CapabilityConflictDiagnostic = {
  readonly code: string;
  readonly message: string;
  readonly details?: Readonly<Record<string, unknown>>;
};

/** A resource item within a presentation-level XML record, with part and relationship IDs assigned uniformly by core. */
export type CapabilityPresentationContribution = {
  readonly collection: string;
  readonly presentationAttributes?: Readonly<Record<string, string>>;
  readonly record: {
    readonly key: string;
    readonly identity: string;
    readonly tagName: string;
    readonly content: string;
  };
  readonly item: {
    readonly key: string;
    readonly identity: string;
    /** Schema order of sibling relationship items within the same record. */
    readonly order: number;
    readonly relationshipType: string;
    readonly pathTemplate: string;
    readonly contentType: string;
    readonly bytes?: Uint8Array;
    /** Points to the corresponding shared resource claim when awaiting completion of deck character collection. */
    readonly resourceClaim?: { readonly kind: string; readonly key: string };
    /** Called once after core aggregates characters for this resource claim, returning final part bytes to write. */
    readonly resolveBytes?: (
      characters: string,
      options: {
        readonly signal?: AbortSignal | undefined;
      },
    ) => Uint8Array | Promise<Uint8Array>;
    readonly content: (relationshipId: string) => string;
    /** Optional domain-specific diagnostic emitted instead of the generic presentation-item conflict error when this item conflicts with an existing item under the same record. */
    readonly onConflict?: CapabilityConflictDiagnostic;
  };
};

export type CapabilityLayoutRequest = {
  /** Content width provided by the current layout algorithm in pixels. */
  readonly availableWidth?: number;
  /** Whether available width is a shrinkable upper bound or an exact width the layout must allocate. */
  readonly widthMode?: "at-most" | "exactly";
  /** Target height provided by the current layout algorithm in pixels. */
  readonly availableHeight?: number;
  /** Whether available height is a shrinkable upper bound or an exact target height. */
  readonly heightMode?: "at-most" | "exactly";
  /** Distinguishes baseline queries from general intrinsic sizing queries. */
  readonly purpose?: "baseline" | "layout";
  /** Theme, native overrides, and container text defaults shared between measurement and object compilation. */
  readonly theme: ThemeContext;
  /** 1-based slide number in the deck, used by shared text service to measure native slide number fields. */
  readonly slideNumber: number;
};

export type NativeElementKind =
  | "sp"
  | "pic"
  | "grpSp"
  | "graphicFrame"
  | "cxnSp";

export type CapabilityLayoutAxes = {
  readonly width: boolean;
  readonly height: boolean;
};

export type CapabilityExplicitPixelSize = {
  readonly width?: number;
  readonly height?: number;
};

export type CapabilityLayoutContract = {
  readonly nativeKind: NativeElementKind;
  readonly layoutStyle: LayoutStyle;
  readonly padding?: {
    readonly top: number;
    readonly right: number;
    readonly bottom: number;
    readonly left: number;
  };
  /** Finite numeric pixel width/height explicitly declared on `style` (percentages and `"auto"` remain `undefined`). */
  readonly explicitPixelSize?: CapabilityExplicitPixelSize;
  /** Axes constrained by explicit width/height (pixel or percentage) or opposing absolute offsets (`left+right`, `top+bottom`, `inset`). */
  readonly fixedAxes?: CapabilityLayoutAxes;
  /** True when `style.position` is `"relative"` or `"absolute"`. */
  readonly positioned?: boolean;
  /** Prevents `display: "block"` `alignItems: "stretch"` from expanding auto-width replaced items to container width. */
  readonly preservesIntrinsicSize?: boolean;
  /** Enforces measured content/track dimensions as lower bounds and preserves explicit row sums over target dimensions (CSS table sizing). */
  readonly contentMinimumsEnforced?: boolean;
  /** Excludes off-flow objects (such as endpoint-anchored connectors) from layout solver participation and defers resolve() until scope sibling targets exist. */
  readonly excludedFromLayout?: boolean;
};

export type CapabilityParseContext = {
  readonly path: string;
  readonly theme: ThemeContext;
  readonly options: ResolveOptions;
  readonly slideNumber: number;
  readonly placeholder?: PlaceholderResolutionContext;
};

/** Intrinsic size and main-axis min-content size provided by capability modules, in pixels. */
export type CapabilityLayoutMeasurement = {
  /** Natural width after typesetting at the requested width. */
  readonly width?: number;
  /** Natural height after typesetting at the requested width. */
  readonly height?: number;
  /** Minimum content width used when computing automatic minimum size along the width axis. */
  readonly minContentWidth?: number;
  /** Minimum content height used when computing automatic minimum size along the height axis. */
  readonly minContentHeight?: number;
  /** Distance in pixels from the object top edge to the first line baseline when reliable text measurement is available, or `"unavailable"` when the object bears text whose baseline cannot be measured. */
  readonly baseline?: number | "unavailable";
};

/**
 * Generic sub-part observation node contributed by a composite object capability
 * for read-only locator traversal and observation without core knowing capability-specific part kinds.
 */
export type CapabilitySubPart = {
  readonly kind?: string;
  readonly authorId?: string;
  readonly path?: string;
  readonly box?: Rect;
  readonly text?: string;
  readonly textMetrics?: TextMetrics;
  readonly parts?: readonly CapabilitySubPart[];
};

/** Font usage claim reported by capability modules to assemble document-level FontUsage summaries. */
export type CapabilityFontUsageClaim = {
  readonly family: string;
  readonly weight: number;
  readonly style: "normal" | "italic";
  readonly hasResource: boolean;
  readonly substitute?: boolean;
  readonly embeddable?: boolean;
  readonly missingGlyphs?: readonly string[];
  readonly path?: string;
};

/** Claim provided by capability to deck-scoped resource processing; character content is generated by the shared text service. */
export type CapabilityResourceClaim = {
  readonly kind: string;
  readonly key: string;
  readonly identity: string;
  /** Diagnostic for a different identity claiming this key. Core adds the first claimant's path. */
  readonly onConflict?: CapabilityConflictDiagnostic;
  /** Actual output text from the shared text service, used for subsequent font resource processing. */
  readonly characters?: string;
};

export type PreviewTransform = {
  readonly box: Rect;
  readonly angle: number;
  readonly flipH: boolean;
  readonly flipV: boolean;
};

/**
 * Generic native object collaboration facts submitted by a bound object capability.
 * Core coordinates Morph continuity, explicit name conflicts, and click relationships without reading leaf props.
 */
export type BoundObjectNativeCollaboration = {
  readonly morphKey?: MorphKey;
  /** True when the capability claims an explicit native object name, conflicting with morphKey. */
  readonly hasExplicitName?: boolean;
  /** Whether this bound instance produces a native slide object; defaults to true when omitted. */
  readonly emitsObject?: boolean;
  readonly link?: LinkTarget;
};

/**
 * Generic container collaboration facts submitted by a bound object capability.
 * Core coordinates child layout/compilation, active theme context propagation, layout observation,
 * baseline propagation, and native object qualification without hardcoding container names.
 */
export type BoundContainerCollaboration = {
  /** Child declarations owned by this layout container. */
  readonly children: readonly CapabilityChild[];
  /** Native theme overrides and inherited container text defaults applied to descendants and container compilation. */
  readonly theme?: ThemeContext;
  /** True when this container produces a native PresentationML object rather than remaining layout-only. */
  readonly emitsObject: boolean;
  /**
   * Controls whether resolved children remain siblings of the container or are enclosed as native
   * members inside `bound.resolve` via `context.resolveChildren`. Defaults to `"siblings"`.
   */
  readonly childComposition?: "siblings" | "members";
  /** True when members inside this container cannot declare continuity keys (e.g. native group members). Defaults to false. */
  readonly restrictsMemberContinuity?: boolean;
  /** True when this container contributes a layout-region observation (`kind: "layout"`). Defaults to true. */
  readonly observesLayout?: boolean;
  /** True when single-child flex rows propagate text baseline through this container. Defaults to true. */
  readonly propagatesBaseline?: boolean;
};

export type ResolvedLink = {
  readonly target: LinkTarget;
  readonly summary: string;
};

export type ResolvedObjectChildren = {
  readonly objects: readonly ResolvedObject[];
};

export type ScopeTargetObject = {
  readonly spid: number;
  readonly kind: string;
  readonly box: Rect;
  readonly transform?: PreviewTransform;
  readonly connectionSites?: readonly ScreenPoint[];
};

export type ObjectResolveContext = {
  readonly id: number;
  readonly path: string;
  /** Active theme context (deck theme, native theme overrides, and inherited container text defaults) available to the current element. */
  readonly theme: ThemeContext;
  readonly options: ResolveOptions;
  readonly slideNumber: number;
  readonly layoutBox?: Rect;
  /** Axes whose final size is determined by layout constraints (explicit/percentage size, opposing offsets, flex sizing, or grid/flex stretch). */
  readonly layoutSizedAxes?: CapabilityLayoutAxes;
  readonly placeholder?: PlaceholderResolutionContext;
  /** Convert an explicit continuity handle into an OOXML object name; objects without declared continuity omit this value. */
  readonly morphName?: string;
  /** Link target already validated during resolve before relationship ID allocation in emit. */
  readonly link?: ResolvedLink;
  /** Look up a resolved native object in the current naming scope by authorId (populated before excludedFromLayout resolve runs). */
  resolveTargetObject?(authorId: string): ScopeTargetObject | undefined;
  /** Recursively resolve member child objects using the same registered modules. */
  resolveChildren(children: readonly CapabilityChild[]): ResolvedObjectChildren;
};

export type EmitContext = {
  readonly id: number;
  readonly path: string;
  readonly theme: ThemeContext;
  readonly options: EmitOptions;
  readonly slideNumber: number;
  readonly nativeLink?: NativeLink;
  readonly childrenXml: string;
  readonly createTextFieldId: () => string;
  registerResource(resource: CapabilityResource): string;
  registerPackagePart(part: CapabilityPackagePart): string;
};

export type EmitOutput = {
  readonly xml: string;
  readonly timing?: TimingContribution;
  readonly presentationContributions?: readonly CapabilityPresentationContribution[];
};

/** Raster image payload submitted by a capability during static preview painting. */
export type PaintRasterResource = {
  readonly contentType: "image/png" | "image/jpeg" | "image/gif";
  readonly bytes: Uint8Array;
};

export type PaintContext = {
  readonly path: string;
  readonly slideNumber: number;
  readonly objectId: number;
  readonly box?: Rect;
  readonly theme: ThemeContext;
  readonly childrenSvg?: string;
  /**
   * Registers raster image bytes for the current preview page and returns an SVG `href` token
   * for `<image href="..."/>`. Set `normalizeToPng` to decode PNG, JPEG, or the first
   * GIF frame and register the resulting PNG. The preview stage reports corrupt image data
   * at the supplied diagnostic location.
   *
   * When provided by `@pptxdk/preview`, identical raster payloads on the same page are encoded
   * to Base64 at most once after offscreen/clip sanitization: a single surviving `<image>`
   * receives an inline `data:` URI, while two or more surviving `<image>` elements share a
   * page-level `<defs>` entry and `<use>` references.
   */
  readonly registerRasterResource: (
    resource: PaintRasterResource,
    options?: {
      readonly normalizeToPng?: boolean;
      readonly diagnostic?: { readonly path?: string; readonly field: string };
    },
  ) => string;
};

export type PaintPlaceholderRecord = {
  readonly id?: string;
  readonly path?: string;
  readonly url: string;
};

export type PaintOutput = {
  readonly svg: string;
  readonly placeholders?: readonly PaintPlaceholderRecord[];
};

/** Internal capability protocol result returned by `BoundObjectCapability.resolve()`. */
export type ObjectResolution = {
  readonly observation: Omit<ResolvedObject, "path"> & {
    readonly path?: string;
  };
  readonly transform?: PreviewTransform;
  readonly connectionSites?: readonly ScreenPoint[];
  readonly parts?: readonly CapabilitySubPart[];
  readonly extensions: readonly Extension[];
  readonly annotations?: readonly CapabilityAnnotation[];
  readonly resourceClaims?: readonly CapabilityResourceClaim[];
  readonly fontUsages?: readonly CapabilityFontUsageClaim[];
  emit(context: EmitContext): EmitOutput;
  paint?(context: PaintContext): PaintOutput;
};

/**
 * Per-build bound object instance whose private parsed state remains encapsulated inside the module closure.
 */
export type BoundObjectCapability = {
  readonly contract: CapabilityLayoutContract;
  readonly native?: BoundObjectNativeCollaboration;
  readonly container?: BoundContainerCollaboration;
  measureLayout?(
    request: CapabilityLayoutRequest,
  ): CapabilityLayoutMeasurement | undefined;
  resolve(context: ObjectResolveContext): ObjectResolution;
};

/** Structural placement checked against the author tree before layout can remove hidden objects. */
export type CapabilityPlacementContext = {
  readonly insideSlide: boolean;
  /** Outer to inner ancestor declarations within the canvas. */
  readonly ancestors: readonly CapabilityElement[];
};

/**
 * Object capability module that binds per-build declaration state into a closed handle without exposing private parsed state.
 */
export type ObjectCapabilityModule<
  Bound extends BoundObjectCapability = BoundObjectCapability,
  Mechanisms extends readonly NativeMechanismDefinition[] =
    readonly NativeMechanismDefinition[],
> = {
  readonly declaration: string;
  readonly mechanisms?: Mechanisms;
  readonly codegen?: unknown;
  validatePlacement?(
    input: CapabilityInput,
    context: CapabilityPlacementContext,
  ): void;
  bind(
    input: CapabilityInput,
    context: CapabilityParseContext,
  ): Bound | ResolveWork<Bound>;
};

/** Alias for the unified bound object capability contract. */
export type BoundObjectCapabilityModule = ObjectCapabilityModule;

/** Transparent host node that does not generate native objects, submitting declarations only to its parent slide capability. */
export type TransparentCapabilityModule = {
  /** Host type generated by the declared component, such as `motion-scope`. */
  readonly declaration: string;
  /**
   * Whether the parent slide capability traverses this declaration's children as ordinary content.
   *
   * `"owned"` means the capability consumes the subtree itself: children never become layout nodes,
   * native objects, paint layers, or motion targets. Core still validates author ids and reports the
   * declaration to its owner, and owned declarations are collected even below hidden canvas parents.
   */
  readonly children?: "traverse" | "owned";
  compileDeclaration(
    input: CapabilityInput,
    context: {
      readonly path: string;
      readonly theme?: ThemeContext;
      readonly slideNumber?: number;
      readonly options?: ResolveOptions;
    },
  ): readonly CapabilityAnnotation[];
};

export type SlideCapabilitySlot =
  | "background"
  | "shape-tree"
  | "transition"
  | "timing";

export type SlideMasterInheritanceContext = {
  readonly master?: {
    readonly headerFooter?: HeaderFooter;
    readonly footerPlaceholders?: FooterPlaceholders;
  };
  readonly layout?: {
    readonly headerFooter?: HeaderFooter;
    readonly footerPlaceholders?: FooterPlaceholders;
  };
};

export type SlideCapabilityParseContext = {
  readonly path: string;
  readonly dimensions: { readonly width: number; readonly height: number };
  readonly theme: ThemeContext;
  readonly options: ResolveOptions;
  readonly slideNumber: number;
  readonly contributions: readonly CapabilityContribution[];
  readonly inheritance?: SlideMasterInheritanceContext;
};

/**
 * Generic cross-slide continuity collaboration facts submitted by a bound slide capability.
 */
export type BoundSlideContinuityCollaboration = {
  /**
   * When true, core validates that each MorphKey object declared on this slide
   * has the same native element kind as matching objects on reachable source slides.
   */
  readonly matchSourceKinds?: boolean;
};

export type SlideResolveContext = {
  readonly path: string;
  readonly dimensions: { readonly width: number; readonly height: number };
  readonly contributions: readonly CapabilityContribution[];
  readonly children: readonly CapabilityChild[];
  readonly theme: ThemeContext;
  readonly options: ResolveOptions;
  readonly slideNumber: number;
  readonly inheritance?: SlideMasterInheritanceContext;
};

export type SlideEmitContext = {
  readonly path: string;
  /** Complete resolved page list for slide parts with document-wide metadata. */
  readonly slides?: readonly ResolvedSlide[];
  readonly dimensions: { readonly width: number; readonly height: number };
  readonly theme: ThemeContext;
  readonly options: EmitOptions;
  readonly slideNumber: number;
  readonly createTextFieldId: () => string;
  readonly allocateObjectId?: () => number;
  readonly registerResource: (resource: CapabilityResource) => string;
  readonly registerPackagePart: (part: CapabilitySlidePackagePart) => string;
  readonly registerSharedPart: (
    key: string,
    part: CapabilitySharedPackagePart,
  ) => {
    readonly path: string;
    readonly relationshipId?: string;
    readonly renderSlideFragment?: CapabilitySharedPackagePart["renderSlideFragment"];
  };
};

export type DeckEmitContext = Pick<
  SlideEmitContext,
  "createTextFieldId" | "registerSharedPart"
>;

export type DeckCapabilityBinding = (context: DeckEmitContext) => void;

export type SlideEmitOutput = {
  readonly xml: string;
  readonly timing?: TimingContribution;
  readonly placeholderSpPrByKey?: Readonly<Record<string, string>>;
  readonly presentationContributions?: readonly CapabilityPresentationContribution[];
};

export type SlidePaintContext = {
  readonly path: string;
  readonly dimensions: { readonly width: number; readonly height: number };
  readonly theme: ThemeContext;
  readonly slideNumber: number;
  /**
   * Registers raster image bytes for the current preview page and returns an SVG `href` token
   * for `<image href="..."/>`. See {@link PaintContext.registerRasterResource}.
   */
  readonly registerRasterResource: PaintContext["registerRasterResource"];
};

export type SlidePaintOutput = {
  readonly svg: string;
  readonly placeholders?: readonly PaintPlaceholderRecord[];
};

/** Internal capability protocol result returned by `BoundSlideCapability.resolveSlide()`. */
export type SlideResolution = {
  readonly observation?: unknown;
  readonly comments?: readonly ResolvedComment[];
  readonly footer?: ResolvedFooter;
  readonly extensions: readonly Extension[];
  readonly resourceClaims?: readonly CapabilityResourceClaim[];
  readonly fontUsages?: readonly CapabilityFontUsageClaim[];
  emit(context: SlideEmitContext): SlideEmitOutput;
  paint?(context: SlidePaintContext): SlidePaintOutput;
};

export type BoundSlideCapability = {
  readonly continuity?: BoundSlideContinuityCollaboration;
  resolveSlide(context: SlideResolveContext): SlideResolution;
};

export type PptxRelationship = {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly targetMode?: "External";
};

export type EmittedSlideLayoutSpec = {
  readonly key: string;
  readonly name?: string;
  readonly type?: string;
  readonly preserve?: boolean;
  readonly matchingName?: string;
  readonly userDrawn?: boolean;
  readonly showMasterShapes?: boolean;
  readonly showMasterPlaceholderAnimations?: boolean;
  readonly placeholders?: Readonly<Record<string, LayoutPlaceholderSpec>>;
  readonly placeholderSpPrByKey?: Readonly<Record<string, string>>;
  readonly colorMapOverride?: ColorMapOverride;
  readonly themeOverride?: ThemeOverride;
  readonly headerFooter?: HeaderFooter;
  readonly backgroundXml?: string;
  readonly shapeXml?: string;
  readonly extraRelationships?: readonly PptxRelationship[];
  readonly transitionXml?: string;
  readonly timingXml?: string;
};

export type EmittedSlideMasterSpec = {
  readonly key: string;
  readonly name?: string;
  readonly preserve?: boolean;
  readonly theme?: Theme;
  readonly themeContext?: ThemeContext;
  readonly colorMap?: ColorMap;
  readonly headerFooter?: HeaderFooter;
  readonly backgroundXml?: string;
  readonly shapeXml?: string;
  readonly extraRelationships?: readonly PptxRelationship[];
  readonly placeholders?: Readonly<Record<string, MasterPlaceholderSpec>>;
  readonly placeholderSpPrByKey?: Readonly<Record<string, string>>;
  readonly textStyles?: MasterTextStyles;
  readonly transitionXml?: string;
  readonly timingXml?: string;
  readonly layouts: readonly EmittedSlideLayoutSpec[];
};

export type MastersEmitDriver = {
  emitMaster(
    spec: EmittedSlideMasterSpec,
    layoutIds: readonly { readonly id: number; readonly rId: string }[],
    themeContext: ThemeContext,
  ): string;
  emitLayout(spec: EmittedSlideLayoutSpec, themeContext: ThemeContext): string;
  emitTheme(theme: Theme): string;
  emitColorMap(model: {
    readonly colorMap?: ColorMap;
    readonly colorMapOverride?: ColorMapOverride;
  }): string;
  emitThemeOverride(override: ThemeOverride, baseTheme?: Theme): string;
  emitSharedCanvas(fragments: readonly string[]): string;
};

/** Slide capability module that binds per-build slide declaration state into a closed handle. */
export type SlideCapabilityModule<
  Bound extends BoundSlideCapability = BoundSlideCapability,
  Mechanisms extends readonly NativeMechanismDefinition[] =
    readonly NativeMechanismDefinition[],
> = {
  /** Container properties owned by this capability, including supported nested style paths. */
  readonly containerSlots?: ContainerSlots;
  /** Written to the slide following PresentationML fixed child element order. */
  readonly slot: SlideCapabilitySlot;
  /** Runs once regardless of whether Slide provides the corresponding property. */
  readonly always?: boolean;
  /** Stable capability key in reports. */
  readonly declaration: string;
  /** Handlers wired by this capability for internal transparent declaration hosts. */
  readonly transparentDeclarations?: readonly TransparentCapabilityModule[];
  readonly mechanisms?: Mechanisms;
  readonly codegen?: unknown;
  readonly mastersCanvas?: {
    paintBackdrop(input: {
      readonly theme: ThemeContext;
      readonly hasCustomColorMap?: boolean;
      readonly colorMapOverride?: ColorMapOverride;
      readonly themeOverride?: ThemeOverride;
    }): PaintOutput;
    paintMasterLayers(fragments: readonly string[]): PaintOutput;
    paintLayoutLayers(fragments: readonly string[]): PaintOutput;
    paintSharedObject(svg: string): PaintOutput;
  };
  readonly mastersEmitDriver?: MastersEmitDriver;
  /** Binds owned Deck properties before the per-slide emitters run. */
  bindDeck?(
    props: Readonly<Record<string, unknown>>,
    context: { readonly theme: ThemeContext; readonly options: ResolveOptions },
  ): DeckCapabilityBinding;
  bindSections?(
    sections: readonly {
      readonly name: string;
      readonly slideIndexes: readonly number[];
    }[],
  ): {
    readonly extensions: readonly Extension[];
    emit(): SlideEmitOutput;
  };
  bindSlide(
    input: CapabilityInput,
    context: SlideCapabilityParseContext,
  ): Bound | ResolveWork<Bound>;
};

/** Alias for the unified bound slide capability contract. */
export type BoundSlideCapabilityModule = SlideCapabilityModule;

export type CapabilityModule = ObjectCapabilityModule | SlideCapabilityModule;

/** Modules registered inside a resolver; transparent declarations can only be owned by slide capability modules. */
export type RegisteredCapabilityModule =
  | CapabilityModule
  | TransparentCapabilityModule;

export type { BuildDiagnostic, PreviewError, PreviewPlaceholder };

// DeckProps, SlideCoreProps, and SectionProps are derived from Zod schemas in author-schemas.ts.
