import { z } from "zod";

import {
  createAudioNode,
  type AudioDeclarationProps,
  type AudioNode,
} from "#/capabilities/audio/audio-declaration.ts";
import {
  createBoxNode,
  type BoxDeclarationProps,
} from "#/capabilities/box/box-declaration.ts";
import {
  createChartNode,
  type ChartFactory,
  type ChartNode,
  type ChartProps,
} from "#/capabilities/chart/chart-declaration.ts";
import {
  printHeaderFooterSchema,
  type PrintDateTimeValue,
  type PrintHeaderFooter,
} from "#/capabilities/footer-placeholder/print-header-footer-schema.ts";
import {
  createGroupNode,
  type GroupDeclarationProps,
} from "#/capabilities/group/group-declaration.ts";
import {
  createImageNode,
  type ImageDeclarationProps,
} from "#/capabilities/image/image-declaration.ts";
import {
  createLineNode,
  type LineAdjust,
  type LineDeclarationProps,
  type LineEndpoint,
  type LineLayoutStyle,
  type LinePort,
  type LineRouting,
  type LineStroke,
  type LineStrokeValue,
  type LineStyle,
  type LineVisualStyle,
} from "#/capabilities/line/line-declaration.ts";
import {
  createNotesNode,
  type NotesDeclarationProps,
} from "#/capabilities/notes/notes-declaration.ts";
import {
  createPlaceholderNode,
  type PlaceholderDeclarationProps,
  type PlaceholderNode,
} from "#/capabilities/placeholder/placeholder-schemas.ts";
import { font, fromFontCollection } from "#/capabilities/shared/font/font.ts";
import {
  createMotionScopeNode,
  createMotionStepIdentity,
  createMotionStepNode,
  type MotionScopeAuthorProps,
  type MotionScopeHandle,
  type MotionStepAuthorProps,
  type OwnerMotion,
} from "#/capabilities/shared/motion-api.ts";
import { ownerMotionSchema } from "#/capabilities/shared/motion-schemas.ts";
import type { PlaceholderFillKindForRole } from "#/capabilities/shared/placeholder-roles.ts";
import {
  createShapeNode,
  type ShapeDeclarationProps,
} from "#/capabilities/shared/shape-declaration.ts";
import {
  createParagraphNode,
  createDateTimeNode,
  createSlideNumberNode,
  createSpanNode,
  createSubNode,
  createSupNode,
  createTextNode,
  type ParagraphDeclarationProps,
  type DateTimeDeclarationProps,
  type SlideNumberDeclarationProps,
  type SpanDeclarationProps,
  type SubDeclarationProps,
  type SupDeclarationProps,
  type TextDeclarationProps,
} from "#/capabilities/shared/text-declaration.ts";
import {
  isPlaceholderRichTextNodeType,
  type PlaceholderRichTextNodeType,
} from "#/capabilities/shared/text-schemas.ts";
import {
  createCellNode,
  createRowNode,
  createTableNode,
  type CellDeclarationProps,
  type CellNode,
  type RowDeclarationProps,
  type RowNode,
  type TableDeclarationProps,
  type TableNode,
} from "#/capabilities/table/table-declaration.ts";
import {
  advanceAfterSchema,
  transitionSchema,
  transitions,
  type FlipTransition,
  type MorphTransition,
  type StandardTransition,
  type StripsDirection,
  type Transition,
  type TransitionDirection,
  type TransitionDuration,
  type TransitionSpeed,
} from "#/capabilities/transition/transition-api.ts";
import {
  createVideoNode,
  type VideoDeclarationProps,
  type VideoNode,
} from "#/capabilities/video/video-declaration.ts";
import {
  deckCorePropsObjectSchema,
  slideBackgroundSchema,
  slideCorePropsObjectSchema,
  slideDateTimeValueSchema,
  slideFooterValueSchema,
  slideNumberValueSchema,
  slideStyleSchema,
  type DeckCoreProps,
  type SlideBackground,
  type SlideCoreDataProps,
  type SlideDateTimeValue,
  type SlideFooterValue,
  type SlideNumberValue,
  type SlideStyle,
} from "#/kernel/author-schemas.ts";
import type { LinkTarget, TextStyle } from "#/kernel/capability.ts";
import {
  CommonNode,
  createDeckNode,
  createSectionNode,
  createSlideLayoutNode,
  createSlideMasterNode,
  createSlideNode,
  type CommonContainer,
  type ContextualContainer,
  type DeckContainer,
  type RichTextContainer,
  type RichTextItem,
  type SectionProps,
  type SlideContainer,
  type SlideLayoutContainer,
  type SlideMasterContainer,
} from "#/kernel/document.ts";
import {
  type ContentPlaceholderRole,
  type EmptyPlaceholderMap,
  type PlaceholderMap,
  type SlideLayoutType,
} from "#/kernel/index.ts";
import {
  defineSlideLayoutDefinition,
  footerPlaceholdersSchema,
  headerFooterSchema,
  isSlideLayoutDefinition as isCoreSlideLayoutDefinition,
  slideLayoutCoreDataPropsObjectSchema,
  slideMasterCoreDataPropsObjectSchema,
  type FooterPlaceholders,
  type HeaderFooter,
  type SlideLayoutCoreDataProps,
  type SlideLayoutDefinition as CoreLayoutDefinition,
  type SlideMasterCoreDataProps,
  type SlideMasterCoreProps,
} from "#/kernel/masters.ts";

import type { OfficialNodeKind } from "./node-placement.ts";

/**
 * External addresses such as link URLs are stored as address values at authoring time. Content
 * referenced by an address (including resource paths accepted by a capability) is read during each
 * formal build; creating an authoring node does not snapshot external file content.
 *
 * Image byte sources are isolated when accepted by `image()` or `set()`, so later changes to the
 * caller's buffer do not alter the document. Path and URL sources keep their address value instead
 * and are loaded again by every formal build.
 */

type AssertExact<A, B> =
  (<T>() => T extends A ? 1 : 2) extends <T>() => T extends B ? 1 : 2
    ? true
    : never;

export type { PrintDateTimeValue, PrintHeaderFooter, SlideStyle };

export type DeckProps = DeckCoreProps & {
  /** Header, date, footer and page number on the notes print master. */
  readonly notesHeaderFooter?: PrintHeaderFooter | undefined;
  /** Header, date, footer and page number on the handout print master. */
  readonly handoutHeaderFooter?: PrintHeaderFooter | undefined;
};

const rawDeckPropsSchema = deckCorePropsObjectSchema
  .extend({
    notesHeaderFooter: printHeaderFooterSchema.optional(),
    handoutHeaderFooter: printHeaderFooterSchema.optional(),
  })
  .readonly();
/** Complete root `DeckProps` schema including capability-owned print header/footer properties. */
export const deckPropsSchema: z.ZodType<DeckProps> =
  rawDeckPropsSchema satisfies z.ZodType<
    AssertExact<DeckProps, z.infer<typeof rawDeckPropsSchema>> extends true
      ? DeckProps
      : never
  >;

export { isPlaceholderRichTextNodeType, slideStyleSchema };

type AnimatedContainerProps = {
  readonly background?: SlideBackground | undefined;
  readonly style?: SlideStyle | undefined;
  readonly transition?: Transition | undefined;
  readonly advanceAfter?: number | undefined;
};

type MasterLayoutCapabilityProps = AnimatedContainerProps & {
  readonly headerFooter?: HeaderFooter | undefined;
  readonly footerPlaceholders?: FooterPlaceholders | undefined;
  readonly motion?: OwnerMotion | undefined;
};

const animatedContainerShape = {
  background: slideBackgroundSchema.optional(),
  style: slideStyleSchema.optional(),
  transition: transitionSchema.optional(),
  advanceAfter: advanceAfterSchema.optional(),
};

const masterLayoutCapabilityShape = {
  ...animatedContainerShape,
  headerFooter: headerFooterSchema.optional(),
  footerPlaceholders: footerPlaceholdersSchema.optional(),
  motion: ownerMotionSchema.optional(),
};

export type SlideMasterDataProps = SlideMasterCoreDataProps &
  MasterLayoutCapabilityProps;
export type SlideMasterProps = SlideMasterCoreProps &
  MasterLayoutCapabilityProps;

export type SlideLayoutDataProps<
  P extends PlaceholderMap = EmptyPlaceholderMap,
> = SlideLayoutCoreDataProps<P> & MasterLayoutCapabilityProps;

export type SlideLayoutDefinition<P extends PlaceholderMap = PlaceholderMap> =
  CoreLayoutDefinition<P, SlideLayoutDataProps<P>>;

/** Recognizes a reusable layout while preserving the complete author property type. */
export function isSlideLayoutDefinition(
  value: unknown,
): value is SlideLayoutDefinition {
  return isCoreSlideLayoutDefinition(value);
}

export type SlideLayoutProps<P extends PlaceholderMap = PlaceholderMap> =
  SlideLayoutDataProps<P> & {
    readonly layout?: SlideLayoutDefinition<P> | undefined;
  };

export type SlideLayoutSource<P extends PlaceholderMap = PlaceholderMap> =
  | SlideLayoutDefinition<P>
  | SlideLayoutContainer<P>;

export const slideMasterDataPropsSchema: z.ZodType<SlideMasterDataProps> =
  slideMasterCoreDataPropsObjectSchema
    .extend(masterLayoutCapabilityShape)
    .readonly();

export const slideLayoutDataPropsSchema: z.ZodType<
  SlideLayoutDataProps<PlaceholderMap>
> = slideLayoutCoreDataPropsObjectSchema
  .extend(masterLayoutCapabilityShape)
  .readonly();

/** Defines a reusable native layout with a typed placeholder map. */
export function defineSlideLayout<
  const P extends PlaceholderMap = EmptyPlaceholderMap,
>(spec: SlideLayoutDataProps<P>): SlideLayoutDefinition<P> {
  return defineSlideLayoutDefinition<P, SlideLayoutDataProps<P>>(
    spec,
    slideLayoutDataPropsSchema,
  );
}

export type DeckAuthorProps = DeckProps;
export type SlideMasterAuthorProps = SlideMasterProps;
export type SlideLayoutAuthorProps<P extends PlaceholderMap = PlaceholderMap> =
  SlideLayoutProps<P>;
export type SlideLayoutAuthorDataProps<
  P extends PlaceholderMap = EmptyPlaceholderMap,
> = SlideLayoutDataProps<P>;

export type InferPlaceholderMap<L> =
  L extends SlideLayoutSource<infer P> ? P : EmptyPlaceholderMap;

export type ImperativeTextPlaceholderValue =
  | string
  | TextNode
  | ParagraphNode
  | SpanNode
  | SupNode
  | SubNode
  | SlideNumberNode
  | DateTimeNode
  | readonly (
      | string
      | ParagraphNode
      | SpanNode
      | SupNode
      | SubNode
      | SlideNumberNode
      | DateTimeNode
    )[];

type ImperativePlaceholderFillByKind = {
  readonly text: ImperativeTextPlaceholderValue;
  readonly "slide-number": string | SlideNumberNode | TextNode;
  readonly image: ImageNode;
  readonly video: VideoNode;
  readonly table: TableNode;
  readonly chart: ChartNode;
  readonly placeholder: PlaceholderNode;
};

type ImperativePlaceholderFillByRole = {
  readonly [
    Role in ContentPlaceholderRole
  ]: ImperativePlaceholderFillByKind[PlaceholderFillKindForRole<Role>];
};

export type ImperativePlaceholderFillForRole<
  Role extends ContentPlaceholderRole,
> = ImperativePlaceholderFillByRole[Role];

export type ImperativePlaceholders<P extends PlaceholderMap> = {
  readonly [K in keyof P]?: ImperativePlaceholderFillForRole<P[K]["type"]>;
};

export type SlidePropsBase = SlideCoreDataProps &
  AnimatedContainerProps & {
    readonly motion?: OwnerMotion | undefined;
    readonly dateTime?: SlideDateTimeValue | undefined;
    readonly footer?: SlideFooterValue | undefined;
    readonly slideNumber?: SlideNumberValue | undefined;
  };

export type SlideLayoutBinding<L, Placeholders> = [L] extends [undefined]
  ? { readonly layout?: undefined; readonly placeholders?: never }
  :
      | {
          readonly layout: Exclude<L, undefined>;
          readonly placeholders?: Placeholders;
        }
      | (undefined extends L
          ? { readonly layout?: undefined; readonly placeholders?: never }
          : never);

export type SlideProps<
  L extends SlideLayoutSource | undefined = SlideLayoutSource | undefined,
> = SlidePropsBase &
  SlideLayoutBinding<
    L,
    ImperativePlaceholders<InferPlaceholderMap<Exclude<L, undefined>>>
  >;

export type SlideAuthorProps<L extends SlideLayoutSource = SlideLayoutSource> =
  SlidePropsBase & {
    readonly layout?: L | undefined;
    readonly placeholders?:
      | ImperativePlaceholders<InferPlaceholderMap<L>>
      | undefined;
  };

export const slidePropsSchema: z.ZodType<SlideAuthorProps> =
  slideCorePropsObjectSchema
    .extend({
      ...animatedContainerShape,
      motion: ownerMotionSchema.optional(),
      dateTime: slideDateTimeValueSchema.optional(),
      footer: slideFooterValueSchema.optional(),
      slideNumber: slideNumberValueSchema.optional(),
      placeholders: z
        .custom<ImperativePlaceholders<PlaceholderMap>>(
          (value) =>
            typeof value === "object" &&
            value !== null &&
            !Array.isArray(value),
        )
        .optional(),
    })
    .readonly();

export type SectionAuthorProps = SectionProps;

export type BoxAuthorProps = BoxDeclarationProps;
export type ImageAuthorProps = ImageDeclarationProps;
export type LineAuthorProps = LineDeclarationProps;
export type GroupAuthorProps = GroupDeclarationProps;
export type ShapeAuthorProps = ShapeDeclarationProps;
export type TextAuthorProps = TextDeclarationProps;
export type ParagraphAuthorProps = ParagraphDeclarationProps;
export type SpanAuthorProps = SpanDeclarationProps;
export type SupAuthorProps = SupDeclarationProps;
export type SubAuthorProps = SubDeclarationProps;
export type SlideNumberAuthorProps = SlideNumberDeclarationProps;
export type DateTimeAuthorProps = DateTimeDeclarationProps;
export type ChartAuthorProps = ChartProps;
export type TableAuthorProps = TableDeclarationProps;
export type RowAuthorProps = RowDeclarationProps;
export type CellAuthorProps = CellDeclarationProps;
export type NotesAuthorProps = NotesDeclarationProps;
export type PlaceholderAuthorProps = PlaceholderDeclarationProps;

export type DeckNode = DeckContainer<DeckProps, SlideMasterNode>;
export type SlideMasterNode = SlideMasterContainer<
  SlideMasterProps,
  SlideLayoutNode
>;
export type SlideLayoutNode<P extends PlaceholderMap = PlaceholderMap> =
  SlideLayoutContainer<P, SlideLayoutProps<P>>;
export type SlideNode = SlideContainer<SlideAuthorProps, SlideStyle>;
export type SectionNode = CommonContainer<"section", SectionAuthorProps>;
export type BoxNode = CommonContainer<
  "box",
  BoxAuthorProps,
  NonNullable<BoxDeclarationProps["style"]>
>;
export type ShapeNode = RichTextContainer<
  "shape",
  ShapeDeclarationProps,
  NonNullable<ShapeDeclarationProps["style"]>
>;
export type TextNode = RichTextContainer<
  "text",
  TextAuthorProps,
  NonNullable<TextDeclarationProps["style"]>
>;
export type NotesNode = RichTextContainer<"notes", NotesAuthorProps, TextStyle>;
export type ImageNode = CommonNode<
  "image",
  ImageDeclarationProps,
  NonNullable<ImageDeclarationProps["style"]>
>;
export type LineNode = CommonNode<
  "line",
  LineDeclarationProps,
  NonNullable<LineDeclarationProps["style"]>
>;
export type GroupNode = CommonContainer<
  "group",
  GroupDeclarationProps,
  NonNullable<GroupDeclarationProps["style"]>
>;
export type ParagraphNode = RichTextContainer<
  "paragraph",
  ParagraphAuthorProps,
  NonNullable<ParagraphDeclarationProps["style"]>
>;
export type SpanNode = RichTextContainer<
  "span",
  SpanAuthorProps,
  NonNullable<SpanDeclarationProps["style"]>
>;
export type SupNode = RichTextContainer<
  "sup",
  SupAuthorProps,
  NonNullable<SupDeclarationProps["style"]>
>;
export type SubNode = RichTextContainer<
  "sub",
  SubAuthorProps,
  NonNullable<SubDeclarationProps["style"]>
>;
export type DateTimeNode = CommonNode<
  "date-time",
  DateTimeAuthorProps,
  NonNullable<DateTimeDeclarationProps["style"]>
>;
export type SlideNumberNode = CommonNode<
  "slide-number",
  SlideNumberAuthorProps,
  NonNullable<SlideNumberDeclarationProps["style"]>
>;
export type MotionScopeNode = CommonContainer<
  "motion-scope",
  MotionScopeAuthorProps
>;
export type MotionStepNode = ContextualContainer<
  "motion-step",
  MotionStepAuthorProps
>;
export type { CellNode, ChartNode, RowNode, TableNode };
export type { PlaceholderNode };

type ContentFor<Parent extends OfficialNodeKind> =
  | RichTextItem<Parent>
  | readonly RichTextItem<Parent>[];
export type TextContent = ContentFor<"text">;
export type ParagraphContent = ContentFor<"paragraph">;
export type SpanContent = ContentFor<"span">;

function isPropsRecord(value: unknown): value is Record<string, unknown> {
  if (typeof value !== "object" || value === null || Array.isArray(value)) {
    return false;
  }
  if (value instanceof CommonNode) return false;

  // Factory props are structural records even when a caller uses a class to organize them.
  // Built-in opaque values keep their own tag and remain in the rich-text content position.
  return Object.prototype.toString.call(value) === "[object Object]";
}

function splitContent<Props extends object, Parent extends OfficialNodeKind>(
  args: readonly (ContentFor<Parent> | Props | undefined)[],
): {
  readonly content: readonly RichTextItem<Parent>[];
  readonly props: Props | undefined;
} {
  const last = args.at(-1);
  const hasProps = isPropsRecord(last);
  const values = hasProps ? args.slice(0, -1) : args;
  const content = values.flatMap((value) =>
    value === undefined
      ? []
      : Array.isArray(value)
        ? value
        : [value as RichTextItem<Parent>],
  );
  return {
    content,
    props: hasProps ? last : undefined,
  };
}

/** Creates the document root. Append SlideMaster, Section, or Slide children. */
export function deck(props: DeckAuthorProps = {}): DeckNode {
  return createDeckNode<DeckProps, SlideMasterNode>(props);
}

/** Creates a SlideMaster directly under Deck. Append SlideLayout definitions and shared canvas objects. */
export function slideMaster(
  props: SlideMasterAuthorProps = {},
): SlideMasterNode {
  return createSlideMasterNode<SlideMasterProps, SlideLayoutNode>(props);
}

/** Creates a SlideLayout directly under SlideMaster from inline props or a `defineSlideLayout` definition. Append its shared canvas objects here. */
export function slideLayout<
  const P extends PlaceholderMap = EmptyPlaceholderMap,
>(
  propsOrDefinition:
    | SlideLayoutAuthorDataProps<P>
    | SlideLayoutDefinition<P> = {},
): SlideLayoutNode<P> {
  return createSlideLayoutNode<P, SlideLayoutProps<P>>(propsOrDefinition);
}

export type ImperativeSlideProps<
  L extends SlideLayoutSource | undefined = SlideLayoutSource | undefined,
> = SlideProps<L>;

function isPlaceholderTextNode<T extends CommonNode>(
  value: T,
): value is Extract<T, { readonly kind: PlaceholderRichTextNodeType }> {
  return isPlaceholderRichTextNodeType(value.type);
}

/** Creates a Slide under Deck or Section. Append canvas objects, Notes, and Comment here. A direct Placeholder child binds to a slot in the selected SlideLayout. */
export function slide<
  const L extends SlideLayoutSource | undefined = undefined,
>(props: ImperativeSlideProps<L>): SlideNode {
  const { placeholders, ...rest } = props as SlideAuthorProps & {
    readonly placeholders?: Readonly<Record<string, unknown>>;
  };
  const entries =
    placeholders === undefined
      ? []
      : Object.entries(placeholders).filter(([, value]) => value !== undefined);
  const keepEmptyPlaceholders =
    placeholders !== undefined &&
    props.layout === undefined &&
    entries.length === 0;
  const node = createSlideNode<SlideAuthorProps, SlideStyle>(
    keepEmptyPlaceholders ? { ...rest, placeholders } : rest,
  );
  for (const [key, value] of entries) {
    if (typeof value === "string" || Array.isArray(value)) {
      node.append(text(value as TextContent, { placeholder: key }));
    } else if (value instanceof CommonNode) {
      if (isPlaceholderTextNode(value)) {
        node.append(text(value, { placeholder: key }));
      } else {
        value.set({ placeholder: key });
        node.append(value);
      }
    }
  }
  return node;
}

/** Creates a Section directly under Deck. Append the Slides in this section. */
export function section(props: SectionAuthorProps): SectionNode {
  return createSectionNode(props);
}

/** Creates a layout Box for canvas objects, nested containers, and motion declarations. Video and Audio can be direct children. */
export function box(props: BoxAuthorProps = {}): BoxNode {
  return createBoxNode(props);
}

/** Creates a native canvas Shape. Its text body accepts strings, inline runs, Paragraphs, and paragraph Steps. */
export function shape(props?: ShapeAuthorProps): ShapeNode;
export function shape(
  content?: TextContent,
  props?: ShapeAuthorProps,
): ShapeNode;
export function shape(...content: readonly TextContent[]): ShapeNode;
export function shape(
  ...args: [...(readonly TextContent[]), ShapeAuthorProps]
): ShapeNode;
export function shape(
  ...args: readonly (TextContent | ShapeAuthorProps | undefined)[]
): ShapeNode {
  const { content, props } = splitContent<ShapeAuthorProps, "shape">(args);
  const node = createShapeNode(props ?? {});
  node.content(...content);
  return node;
}

/** Creates an empty content Placeholder directly under Slide, bound to a slot in its SlideLayout. */
export function placeholder(
  props: PlaceholderAuthorProps = {},
): PlaceholderNode {
  return createPlaceholderNode(props);
}

/** Creates a native image whose source bytes, crop, fit, and visuals remain editable after attachment. */
export function image(props: ImageAuthorProps): ImageNode {
  return createImageNode(props);
}

/** Creates a 1D line or connector (`<p:cxnSp>`) with box-layout or anchored `from`/`to` positioning. */
export function line(props: LineAuthorProps = {}): LineNode {
  return createLineNode(props);
}

/** Creates a native Group of canvas objects. Media and page annotations require a Slide outside the group. */
export function group(props: GroupAuthorProps = {}): GroupNode {
  return createGroupNode(props);
}

/** Creates a native Table on the canvas. Its direct children are Rows. */
export function table(props: TableAuthorProps): TableNode {
  return createTableNode(props);
}

/** Creates a Row directly under Table. Append its Cells in column order. */
export function row(props: RowAuthorProps = {}): RowNode {
  return createRowNode(props);
}

/** Creates a Cell directly under Row. Its text body accepts strings, paragraphs, inline runs, and fields. */
export function cell(
  content?: ContentFor<"cell">,
  props?: CellAuthorProps,
): CellNode;
export function cell(...content: readonly ContentFor<"cell">[]): CellNode;
export function cell(
  ...args: readonly (ContentFor<"cell"> | CellAuthorProps | undefined)[]
): CellNode {
  const { content, props } = splitContent<CellAuthorProps, "cell">(args);
  const node = createCellNode(props ?? {});
  node.content(...content);
  return node;
}

/** Creates a native chart whose data, options, and styles remain editable after attachment. */
export const chart: ChartFactory<ChartNode> = createChartNode;

/** Creates a canvas Text box. Its text body accepts strings, inline runs, Paragraphs, and paragraph Steps. */
export function text(content?: TextContent, props?: TextAuthorProps): TextNode;
export function text(...content: readonly TextContent[]): TextNode;
export function text(
  ...args: readonly (TextContent | TextAuthorProps | undefined)[]
): TextNode {
  const { content, props } = splitContent<TextAuthorProps, "text">(args);
  const node = createTextNode(props ?? {});
  node.content(...content);
  return node;
}

/** Creates speaker Notes directly under Slide. Its text body accepts strings, paragraphs, inline runs, and fields. */
export function notes(
  content?: ContentFor<"notes">,
  props?: NotesAuthorProps,
): NotesNode;
export function notes(...content: readonly ContentFor<"notes">[]): NotesNode;
export function notes(
  ...args: readonly (ContentFor<"notes"> | NotesAuthorProps | undefined)[]
): NotesNode {
  const { content, props } = splitContent<NotesAuthorProps, "notes">(args);
  const node = createNotesNode(props ?? {});
  node.content(...content);
  return node;
}

/** Creates a Paragraph for Text, Shape, Cell, Notes, or a paragraph Step. Append strings, inline runs, and fields. */
export function paragraph(
  content?: ParagraphContent,
  props?: ParagraphAuthorProps,
): ParagraphNode;
export function paragraph(
  ...content: readonly ParagraphContent[]
): ParagraphNode;
export function paragraph(
  ...args: readonly (ParagraphContent | ParagraphAuthorProps | undefined)[]
): ParagraphNode {
  const { content, props } = splitContent<ParagraphAuthorProps, "paragraph">(
    args,
  );
  const node = createParagraphNode(props ?? {});
  node.content(...content);
  return node;
}

/** Creates an inline Span for a text body, Paragraph, or another inline run. Its content accepts strings, runs, and fields. */
export function span(content?: SpanContent, props?: SpanAuthorProps): SpanNode;
export function span(...content: readonly SpanContent[]): SpanNode;
export function span(
  ...args: readonly (SpanContent | SpanAuthorProps | undefined)[]
): SpanNode {
  const { content, props } = splitContent<SpanAuthorProps, "span">(args);
  const node = createSpanNode(props ?? {});
  node.content(...content);
  return node;
}

/** Creates an inline superscript run (`baseline="30000"`) in a text body, Paragraph, or inline run. Accepts strings, runs, and fields. */
export function sup(content?: SpanContent, props?: SupAuthorProps): SupNode;
export function sup(...content: readonly SpanContent[]): SupNode;
export function sup(
  ...args: readonly (SpanContent | SupAuthorProps | undefined)[]
): SupNode {
  const { content, props } = splitContent<SupAuthorProps, "sup">(args);
  const node = createSupNode(props ?? {});
  node.content(...content);
  return node;
}

/** Creates an inline subscript run (`baseline="-25000"`) in a text body, Paragraph, or inline run. Accepts strings, runs, and fields. */
export function sub(content?: SpanContent, props?: SubAuthorProps): SubNode;
export function sub(...content: readonly SpanContent[]): SubNode;
export function sub(
  ...args: readonly (SpanContent | SubAuthorProps | undefined)[]
): SubNode {
  const { content, props } = splitContent<SubAuthorProps, "sub">(args);
  const node = createSubNode(props ?? {});
  node.content(...content);
  return node;
}

/** Creates a childless date/time field in a text body, Paragraph, or inline run. Presentation applications can refresh the field. */
export function dateTime(props: DateTimeAuthorProps = {}): DateTimeNode {
  return createDateTimeNode(props);
}

/** Creates a childless slide-number field in a text body, Paragraph, or inline run. */
export function slideNumber(
  props: SlideNumberAuthorProps = {},
): SlideNumberNode {
  return createSlideNumberNode(props);
}

/** Creates a MotionScope on the canvas. Its parent chain and click step are derived at build time. */
export function motionScope(
  scope: MotionScopeHandle,
  props: Omit<MotionScopeAuthorProps, "scope"> = {},
): MotionScopeNode {
  return createMotionScopeNode({ ...props, scope });
}

/** Creates a click Step. On the canvas it wraps objects. Inside Text or Shape it owns only Paragraphs. */
export function step(props: MotionStepAuthorProps = {}): MotionStepNode {
  return createMotionStepNode({
    ...props,
    stepIdentity: createMotionStepIdentity(),
  });
}

export {
  createMotionScopeHandle,
  after,
  appear,
  breathe,
  collapse,
  disappear,
  fade,
  fadeOut,
  fillColor,
  floatDown,
  floatOut,
  floatUp,
  fly,
  flyOut,
  onStep,
  repeat,
  spinOptionsSchema,
  spin,
  spinIn,
  spinOut,
  stretch,
  wipe,
  wipeOut,
  zoom,
  zoomOut,
} from "#/capabilities/shared/motion-api.ts";
export { motionSchedule } from "#/capabilities/motion/motion-query.ts";
export { blockArc, path, preset } from "#/capabilities/shared/geometry.ts";
export {
  linearGradient,
  radialGradient,
} from "#/capabilities/shared/visual.ts";
export { font, fromFontCollection, transitions };
export type {
  ContentPlaceholderRole,
  EmptyPlaceholderMap,
  PlaceholderMap,
  SlideLayoutType,
};
export type {
  BreatheEffect,
  BreatheOptions,
  Easing,
  Effect,
  EffectOptions,
  EffectPreset,
  EmphasisEffect,
  EmphasisEffectDeclaration,
  EntranceEffect,
  EntranceEffectDeclaration,
  EntrancePreset,
  ExitEffect,
  ExitEffectDeclaration,
  ExitPreset,
  FillColorOptions,
  InstantEffectOptions,
  MotionCompletionState,
  MotionDirection,
  MotionGranularity,
  MotionMoment,
  MotionMomentOffset,
  MotionNativeProjection,
  MotionProps,
  MotionScopeAuthorProps,
  MotionScopeHandle,
  MotionScopeMode,
  MotionStartDependency,
  MotionStepAuthorProps,
  MotionTargetRange,
  MotionTiming,
  OwnerMotion,
  OwnerMotionEffect,
  OwnerMotionStep,
  OwnerMotionTarget,
  RepeatCount,
  RepeatedEffect,
  ResolvedMotionEffect,
  ResolvedMotionScope,
  ResolvedMotionStep,
  SpinOptions,
  SteppedEffect,
} from "#/capabilities/shared/motion-api.ts";
export type {
  EffectInstance,
  MotionCue,
  MotionCueRef,
  MotionDecision,
  MotionDependency,
  MotionDifference,
  MotionEffectRef,
  MotionIntervalRef,
  MotionMembership,
  MotionMomentRef,
  MotionSchedule,
  MotionScopeQueryMember,
  MotionScopeRef,
  MotionScopeSchedule,
  MotionStepQuery,
  MotionStepRef,
  MotionTime,
  ResolvedMotionMoment,
} from "#/capabilities/motion/motion-query.ts";
export type {
  CustomGeometry,
  Geometry,
  GeometryPath,
  PathCommand,
  PathOptions,
  PresetGeometry,
  PresetGeometryName,
} from "#/capabilities/shared/geometry.ts";
export type { ArrowType } from "#/capabilities/shared/visual.ts";
export type {
  LineAdjust,
  LineEndpoint,
  LineLayoutStyle,
  LinePort,
  LineRouting,
  LineStroke,
  LineStrokeValue,
  LineStyle,
  LineVisualStyle,
};
export type {
  ImageSource,
  ImageVisualStyle,
} from "#/capabilities/image/image-declaration.ts";
export type {
  ParagraphStyle,
  RunTextStyle,
  TextAlignment,
  TextList,
  TextStyle,
  TextFillValue,
} from "#/capabilities/shared/text-service.ts";
export type { ShapeTextStyle } from "#/capabilities/shared/text-declaration.ts";
export type { MorphProps } from "#/capabilities/shared/morph-api.ts";
export type {
  FlipTransition,
  LinkTarget,
  MorphTransition,
  StandardTransition,
  StripsDirection,
  Transition,
  TransitionDirection,
  TransitionDuration,
  TransitionSpeed,
};
export {
  comment,
  createCommentNode,
  type CommentAuthorProps,
  type CommentNode,
} from "#/capabilities/comment/comment-declaration.ts";
export type { NotesDeclarationProps } from "#/capabilities/notes/notes-declaration.ts";

export type {
  ChartAxis,
  ChartAxisCrossing,
  ChartAxisPosition,
  ChartAxisReferences,
  ChartDisplayUnit,
  ChartDisplayUnits,
  ChartDateAxis,
  IsoDateString,
  ChartTimeUnit,
  DateCategoryData,
  ChartCategoryAxis,
  ChartCategoryAxisReferences,
  ChartDataLabelOverride,
  ChartCustomErrorBars,
  ChartDataLabels,
  ChartDisplayBlanksAs,
  ChartErrorBarInclude,
  ChartErrorBars,
  ChartErrorBarValues,
  ChartGroup,
  ChartGroupData,
  ChartKind,
  ChartLine,
  ChartLineDash,
  ChartMarker,
  ChartMarkerSymbol,
  ChartPoint,
  ChartFactory,
  ChartProps,
  MarkerScatterPoint,
  LineScatterPoint,
  MarkerScatterSeries,
  LineScatterSeries,
  LineChartPoint,
  AreaChartPoint,
  LineChartSeries,
  StackedLineChartSeries,
  AreaChartSeries,
  StackedAreaChartSeries,
  CircularChartPoint,
  CircularChartSeries,
  BarColumnChartPoint,
  BarColumnChartSeries,
  StackedBarColumnChartSeries,
  ChartSeriesDataLabelOverride,
  ChartTickLabelPosition,
  ChartTickMark,
  ChartFill,
  ChartFrameLayout,
  ChartLegend,
  ChartLegendConfig,
  ChartLegendEntryConfig,
  ChartLegendPosition,
  ChartManualRect,
  ChartAnalysisLine,
  ChartUpDownBarStyle,
  ChartUpDownBars,
  ChartDataTable,
  ChartPlotArea,
  ChartTitle,
  ChartTrendline,
  ChartTrendlineType,
  ChartValueAxis,
  ChartXYAxisReferences,
  ColumnOrBarChartGroup,
  PieOfPieChartGroup,
  BarOfPieChartGroup,
  OfPieSplit,
  OfPieSummarySlice,
  DoughnutChartGroup,
  IndependentCategoryData,
  IndependentCategorySeries,
  ChartAxes,
  LineChartGroup,
  AreaChartGroup,
  LineOrAreaChartGroup,
  PieChartGroup,
  StockChartGroup,
  StockSeries,
  RadarChartGroup,
  RadarChartSeries,
  FilledRadarChartSeries,
  RadarChartPoint,
  FilledRadarChartPoint,
  PolarCategoryAxis,
  PolarValueAxis,
  BubbleChartGroup,
  BubbleChartPoint,
  BubbleChartSeries,
  ScatterChartGroup,
  ScatterChartPoint,
  ScatterChartSeries,
  ScatterData,
  ScatterDataLabelOverride,
  ScatterDataLabels,
  ScatterErrorBars,
  ScatterLine,
  SharedCategoryData,
} from "#/capabilities/chart/chart-declaration.ts";
export type {
  TableCellStyle,
  TableColumn,
  TableRowStyle,
  TableSpacing,
  TableStyle,
  TableTextStyle,
  TableVerticalAlign,
} from "#/capabilities/table/table-declaration.ts";

export {
  createBoxNode,
  createCellNode,
  createChartNode,
  createGroupNode,
  createImageNode,
  createLineNode,
  createMotionScopeNode,
  createMotionStepIdentity,
  createMotionStepNode,
  createNotesNode,
  createParagraphNode,
  createPlaceholderNode,
  createRowNode,
  createShapeNode,
  createDateTimeNode,
  createSlideNumberNode,
  createSpanNode,
  createSubNode,
  createSupNode,
  createTableNode,
  createTextNode,
  type BoxDeclarationProps,
  type CellDeclarationProps,
  type GroupDeclarationProps,
  type ImageDeclarationProps,
  type LineDeclarationProps,
  type ParagraphDeclarationProps,
  type PlaceholderDeclarationProps,
  type RowDeclarationProps,
  type ShapeDeclarationProps,
  type DateTimeDeclarationProps,
  type SlideNumberDeclarationProps,
  type SpanDeclarationProps,
  type SubDeclarationProps,
  type SupDeclarationProps,
  type TableDeclarationProps,
  type TextDeclarationProps,
};
export type { PlaceholderFillKindForRole };

/** Declares an MP4 or external video link on a Slide, directly or in a Box outside grouped or animated content. */
export function video(props: VideoDeclarationProps): VideoNode {
  return createVideoNode(props);
}

export { createVideoNode, type VideoNode, type VideoDeclarationProps };
export type { VideoSource } from "#/capabilities/video/video-declaration.ts";

/** Declares an audio clip or external link on a Slide, directly or in a Box outside grouped or animated content. */
export function audio(props: AudioDeclarationProps): AudioNode {
  return createAudioNode(props);
}

export { createAudioNode, type AudioNode, type AudioDeclarationProps };
export type { AudioSource } from "#/capabilities/audio/audio-declaration.ts";

export type {
  MediaPlaybackProps,
  MediaTrim,
} from "#/capabilities/shared/media-schemas.ts";
export type { DateTimeFormat } from "#/kernel/date-time-format.ts";
