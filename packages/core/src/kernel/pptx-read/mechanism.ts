import type {
  CanvasMechanismDefinition,
  EmitContext,
  EmitOutput,
  Geometry,
  NativePlaceholderRef,
  MasterPlaceholderMap,
  MasterTextStyles,
  NativeColorSlot,
  PaintContext,
  PaintOutput,
  PlaceholderMap,
  ShowMechanismDefinition,
  SlideEmitContext,
  SlideEmitOutput,
} from "#/kernel/capability.ts";
import type { DateTimeFormat } from "#/kernel/date-time-format.ts";
import type {
  CommonNode,
  DeckContainer,
  SlideLayoutContainer,
} from "#/kernel/document.ts";
import type {
  ImportDiagnostic,
  ImportLocation,
} from "#/kernel/pptx-read/diagnostics.ts";
import type {
  ImportedMediaTiming,
  MediaKind,
} from "#/kernel/pptx-read/media.ts";
import type {
  ParsedRelationshipEntry,
  PptxPackage,
} from "#/kernel/pptx-read/opc.ts";
import type { OoxmlTextDecoration } from "#/kernel/pptx-read/xml-fragments.ts";
import type { XmlElementCursor } from "#/kernel/pptx-read/xml-reader.ts";

export type DeferredSlideLink = {
  readonly targetPart: string;
  readonly relationshipId: string;
  readonly location: ImportLocation;
  apply(targetSlideId: string): void;
};

export type ScopeConnectorResolutionContext = {
  readonly scopeObjectsBySpid: ReadonlyMap<number, CommonNode>;
  readonly omittedSpids: ReadonlyMap<number, OmittedSlideObjectInfo>;
  readonly usedAuthorIds: Set<string>;
  readonly diagnostics: ImportDiagnostic[];
};

export type BoxCoordinateMapper = (box: {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}) => {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
};

/** Selects a registered shape-tree handler for each native group member. */
export type ReadGroupMember = (
  context: ShapeTreeImportContext,
) => ShapeTreeImportOutcome | undefined;

export type PlaceholderTextLevels = readonly {
  readonly decoration?: OoxmlTextDecoration | undefined;
  readonly buNone?: boolean | undefined;
}[];
/** Native decoration axes and list removals inherited from master and layout text levels. */
export type PlaceholderTextLevelReader = (
  ref: NativePlaceholderRef,
) => PlaceholderTextLevels;

export type ShapeTreeImportContext = {
  readonly placeholderTextLevels?: PlaceholderTextLevelReader;
  readonly cursor: XmlElementCursor;
  readonly mapBox?: BoxCoordinateMapper;
  readonly readGroupMember?: ReadGroupMember;
  readonly part: string;
  readonly slideIndex: number;
  readonly package: PptxPackage;
  readonly mediaTiming?: ReadonlyMap<number, ImportedMediaTiming>;
  readonly containerNode?: CommonNode;
  readonly parentContainer?: CommonNode;
  readonly relationships?: ReadonlyMap<string, ParsedRelationshipEntry>;
  readonly relationshipEntries?: readonly ParsedRelationshipEntry[];
  readonly registerDeferredSlideLink?: (link: DeferredSlideLink) => void;
  readonly registerImportedObject?: (spid: number, node: CommonNode) => void;
  readonly registerDeferredConnector?: (
    resolve: (ctx: ScopeConnectorResolutionContext) => void,
  ) => void;
  readonly layoutPlaceholders?: PlaceholderMap;
  readonly masterPlaceholders?: MasterPlaceholderMap;
  readonly masterTextStyles?: MasterTextStyles;
  readonly slideDimensions?: {
    readonly width: number;
    readonly height: number;
  };
  readonly claimedPlaceholderKeys?: Set<string>;
  readonly clrMap?: Readonly<Record<string, NativeColorSlot>>;
};

export type ShapeTreeImportOutcome = {
  readonly node?: CommonNode;
  /** Mapped native bounds when they differ from the declaration's layout box. */
  readonly bounds?: ReturnType<BoxCoordinateMapper>;
  readonly diagnostics?: readonly ImportDiagnostic[];
};

export type ShapeTreeImportHandler = {
  readonly target: "shape-tree";
  readonly localName: "sp" | "pic" | "grpSp" | "graphicFrame" | "cxnSp";
  readonly alternateLocalNames?: readonly (
    | "sp"
    | "pic"
    | "grpSp"
    | "graphicFrame"
    | "cxnSp"
  )[];
  /** Refines matching when multiple mechanisms share an element localName (such as `p:sp`). */
  matches?(cursor: XmlElementCursor, mediaKind?: MediaKind | "media"): boolean;
  /** False when a native Morph name prefix is imported as literal text. Defaults to true. */
  readonly importsMorphName?: boolean;
  /** Opts into native group dispatch, optionally replacing the top-level match predicate. */
  readonly groupMember?: true | ((cursor: XmlElementCursor) => boolean);
  read(context: ShapeTreeImportContext): ShapeTreeImportOutcome;
};

export type OmittedSlideObjectInfo = {
  readonly objectName?: string;
  readonly reason: "unsupported" | "corrupt";
};

export type SlideImportContext = {
  readonly slideCursor: XmlElementCursor;
  readonly slideNode: CommonNode;
  readonly part: string;
  readonly slideIndex?: number;
  readonly package: PptxPackage;
  readonly objectBySpid?: ReadonlyMap<number, CommonNode>;
  /** Supported standalone playback recovered from the shared page timing tree. */
  readonly mediaTiming?: ReadonlyMap<number, ImportedMediaTiming>;
  readonly mediaSpids?: ReadonlySet<number>;
  readonly mediaTimingBranches?: ReadonlySet<XmlElementCursor["element"]>;
  readonly omittedSpids?: ReadonlyMap<number, OmittedSlideObjectInfo>;
  readonly placeholderKeyBySpid?: ReadonlyMap<number, string>;
};

export type SlideImportOutcome = {
  readonly diagnostics?: readonly ImportDiagnostic[];
};

export type SlideImportHandler = {
  readonly target: "slide";
  readonly readsGraphicMotion?: true;
  readonly slot:
    | "background"
    | "header-footer"
    | "transition"
    | "timing"
    | "notes"
    | "comments";
  /** Refines matching when multiple mechanisms share a slide slot. */
  matches?(cursor: XmlElementCursor): boolean;
  read(context: SlideImportContext): SlideImportOutcome;
};

export type ImportedPlaceholderSpPr = {
  readonly geometry?: Geometry;
  readonly style?: Record<string, unknown>;
};

export type PlaceholderVisualReader = (args: {
  readonly spPr: XmlElementCursor;
  readonly pkg: PptxPackage;
  readonly location: ImportLocation;
  readonly diagnostics: ImportDiagnostic[];
}) => ImportedPlaceholderSpPr;

/** Delegates the four native print slots after the package scanner separates unsupported decoration. */
export type PrintMasterReader = (input: {
  readonly kind: "notesMaster" | "handoutMaster";
  readonly headerFooter: XmlElementCursor | undefined;
  readonly placeholders: ReadonlyMap<string, XmlElementCursor>;
}) => void;

export type DeckImportContext = {
  readonly presentationCursor: XmlElementCursor;
  readonly readMasters?: (
    visualReader: PlaceholderVisualReader,
  ) => DeckImportOutcome;
  readonly readPrintMasters?: (reader: PrintMasterReader) => DeckImportOutcome;
  readonly deckNode: DeckContainer;
  readonly package: PptxPackage;
  readonly relById?: ReadonlyMap<string, ParsedRelationshipEntry>;
  readonly usedDeckIds?: Set<string>;
  readonly slideHandlers?: readonly SlideImportHandler[];
  readonly shapeTreeHandlers?: readonly ShapeTreeImportHandler[];
  readonly registerDeferredSlideLink?: (link: DeferredSlideLink) => void;
  readonly layoutNodeByPartPath?: Map<string, SlideLayoutContainer>;
  readonly clrMapByLayoutPartPath?: Map<
    string,
    Readonly<Record<string, NativeColorSlot>>
  >;
  readonly slideNodeByPresentationSldId?: ReadonlyMap<number, CommonNode>;
  readonly existingDiagnostics?: readonly ImportDiagnostic[];
};

export type DeckImportOutcome = {
  readonly diagnostics?: readonly ImportDiagnostic[];
};

export type DeckImportHandler = {
  readonly target: "deck";
  readonly stage?: "pre-slides" | "post-slides";
  readonly read: (context: DeckImportContext) => DeckImportOutcome;
};

export type TextInlineImportContext = {
  readonly cursor: XmlElementCursor;
  readonly part: string;
  readonly slideIndex: number;
};

export type TextInlineImportHandler = {
  readonly target: "text-inline";
  readonly localName: "fld";
  matches?(cursor: XmlElementCursor): boolean;
  read(context: TextInlineImportContext): {
    readonly rPrCursor?: XmlElementCursor;
    readonly fallbackText: string;
    readonly diagnostics: readonly ImportDiagnostic[];
  } & (
    | { readonly kind: "slide-number"; readonly fieldType: "slidenum" }
    | { readonly kind: "date-time"; readonly fieldType: DateTimeFormat }
    | { readonly kind: "unsupported"; readonly fieldType: string }
  );
};

/** Concrete import-direction handler bound onto production mechanism definitions. */
export type ImportMechanismHandler =
  | ShapeTreeImportHandler
  | SlideImportHandler
  | DeckImportHandler
  | TextInlineImportHandler;

/** Defines a native canvas mechanism requiring production `emit`, `paint`, and `import` directions. */
export function defineCanvasMechanism<
  const Key extends string,
  Model,
  EmitCtx = EmitContext,
  EmitOut = EmitOutput,
  PaintCtx = PaintContext,
  PaintOut = PaintOutput,
>(
  definition: CanvasMechanismDefinition<
    Key,
    Model,
    ImportMechanismHandler,
    EmitCtx,
    EmitOut,
    PaintCtx,
    PaintOut
  >,
): CanvasMechanismDefinition<
  Key,
  Model,
  ImportMechanismHandler,
  EmitCtx,
  EmitOut,
  PaintCtx,
  PaintOut
> {
  return Object.freeze(definition);
}

/** Defines a native show mechanism requiring production `emit` and `import` directions without `paint`. */
export function defineShowMechanism<
  const Key extends string,
  Model,
  EmitCtx = SlideEmitContext,
  EmitOut = SlideEmitOutput,
>(
  definition: ShowMechanismDefinition<
    Key,
    Model,
    ImportMechanismHandler,
    EmitCtx,
    EmitOut
  >,
): ShowMechanismDefinition<
  Key,
  Model,
  ImportMechanismHandler,
  EmitCtx,
  EmitOut
> {
  return Object.freeze(definition);
}
