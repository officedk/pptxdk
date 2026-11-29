import type { SpawnSyncReturns } from "node:child_process";

import type { Key, ReactNode, ReactElement } from "react";

import type {
  BoxAuthorProps,
  CellAuthorProps,
  ChartAuthorProps,
  DeckAuthorProps,
  GroupAuthorProps,
  ImageAuthorProps,
  LineAuthorProps,
  MotionScopeAuthorProps,
  MotionStepAuthorProps,
  NotesAuthorProps,
  ParagraphAuthorProps,
  PlaceholderAuthorProps,
  RowAuthorProps,
  ShapeAuthorProps,
  SlideLayoutAuthorProps,
  SlideMasterAuthorProps,
  SlideNumberAuthorProps,
  SpanAuthorProps,
  SubAuthorProps,
  SupAuthorProps,
  TableAuthorProps,
  TextAuthorProps,
  SectionAuthorProps,
  SlidePropsBase,
  SlideLayoutSource,
  MotionScopeHandle,
} from "#/document/document.ts";
import type {
  CommonContainer,
  CommonNode,
  PreviewError,
  PreviewPlaceholder,
  Rect,
  Resolution,
  ResolutionReport,
  ResolvedLayout,
  ResolvedObject,
  ScreenPoint,
  SlideLocator,
} from "#/kernel/index.ts";

export type ElementProps = { readonly children?: ReactNode };
export type SlideProps = SlidePropsBase & {
  readonly layout?: SlideLayoutSource | undefined;
  readonly placeholders?: Readonly<
    Record<
      string,
      | CommonNode
      | ReactElement
      | string
      | readonly (CommonNode | ReactElement | string)[]
      | undefined
    >
  >;
};

type AuthorComponent<Props> = (
  props: Props & ElementProps & { readonly key?: Key | null },
) => ReactNode;

type PreviewNode = Omit<ResolvedObject, "corners"> & {
  readonly path: string;
  readonly bounds?: Rect;
  readonly corners?: readonly ScreenPoint[];
};

export type PreviewPageResult = {
  readonly id: string;
  readonly page: number;
  readonly svg?: string;
  readonly png?: Uint8Array;
  readonly nodes: readonly PreviewNode[];
  readonly layouts: readonly ResolvedLayout[];
  readonly errors: readonly PreviewError[];
  readonly placeholders: readonly PreviewPlaceholder[];
};

export type PreviewResult = {
  readonly report: ResolutionReport;
  readonly pages: readonly PreviewPageResult[];
  readonly slides: readonly SlideLocator[];
  slide(id: string): SlideLocator;
};

export type PreviewOptions = {
  readonly pages?: readonly number[] | undefined;
  readonly signal?: AbortSignal | undefined;
};

type ExpandOptions = { readonly signal?: AbortSignal | undefined };
export let Box: AuthorComponent<BoxAuthorProps>;
export let Cell: AuthorComponent<CellAuthorProps>;
export let Chart: AuthorComponent<ChartAuthorProps>;
export let Deck: AuthorComponent<DeckAuthorProps>;
export let Group: AuthorComponent<GroupAuthorProps>;
export let Image: AuthorComponent<ImageAuthorProps>;
export let Line: (
  props: LineAuthorProps & { readonly children?: never },
) => ReactNode;
export let MotionScope: AuthorComponent<MotionScopeAuthorProps>;
export let Notes: AuthorComponent<NotesAuthorProps>;
export let P: AuthorComponent<ParagraphAuthorProps>;
export let Placeholder: AuthorComponent<PlaceholderAuthorProps>;
export let Row: AuthorComponent<RowAuthorProps>;
export let Section: AuthorComponent<SectionAuthorProps>;
export let Shape: AuthorComponent<ShapeAuthorProps>;
export let Slide: AuthorComponent<SlideProps>;
export let SlideLayout: AuthorComponent<SlideLayoutAuthorProps>;
export let SlideMaster: AuthorComponent<SlideMasterAuthorProps>;
export let SlideNumber: AuthorComponent<SlideNumberAuthorProps>;
export let Span: AuthorComponent<SpanAuthorProps>;
export let Step: AuthorComponent<MotionStepAuthorProps>;
export let Sub: AuthorComponent<SubAuthorProps>;
export let Sup: AuthorComponent<SupAuthorProps>;
export let Table: AuthorComponent<TableAuthorProps>;
export let Text: AuthorComponent<TextAuthorProps>;
export let expandDocument: (
  input: ReactNode,
  options?: ExpandOptions,
) => Promise<CommonContainer<"deck">>;
export let appendJSX: (
  node: CommonContainer,
  input: ReactNode,
  options?: ExpandOptions,
) => Promise<readonly CommonNode[]>;
export let useMotionScope: () => MotionScopeHandle;
export let paintSync: (
  resolution: Resolution,
  options?: PreviewOptions,
) => { readonly pages: readonly PreviewPageResult[] };
export let paint: (
  resolution: Resolution,
  options?: PreviewOptions,
) => Promise<{ readonly pages: readonly PreviewPageResult[] }>;
export let validatePaintOptions: (options: unknown) => PreviewOptions;
export let prepareConsumerNodeModules: (
  nodeModulesDir: string,
) => Promise<void>;
export let runSdkNode: (args: readonly string[]) => SpawnSyncReturns<string>;

type AcceptanceAdapters = {
  readonly Box: typeof Box;
  readonly Cell: typeof Cell;
  readonly Chart: typeof Chart;
  readonly Deck: typeof Deck;
  readonly Group: typeof Group;
  readonly Image: typeof Image;
  readonly Line: typeof Line;
  readonly MotionScope: typeof MotionScope;
  readonly Notes: typeof Notes;
  readonly P: typeof P;
  readonly Placeholder: typeof Placeholder;
  readonly Row: typeof Row;
  readonly Section: typeof Section;
  readonly Shape: typeof Shape;
  readonly Slide: typeof Slide;
  readonly SlideLayout: typeof SlideLayout;
  readonly SlideMaster: typeof SlideMaster;
  readonly SlideNumber: typeof SlideNumber;
  readonly Span: typeof Span;
  readonly Step: typeof Step;
  readonly Sub: typeof Sub;
  readonly Sup: typeof Sup;
  readonly Table: typeof Table;
  readonly Text: typeof Text;
  readonly expandDocument: typeof expandDocument;
  readonly appendJSX: typeof appendJSX;
  readonly useMotionScope: typeof useMotionScope;
  readonly paint: typeof paint;
  readonly paintSync: typeof paintSync;
  readonly validatePaintOptions: typeof validatePaintOptions;
  readonly prepareConsumerNodeModules: typeof prepareConsumerNodeModules;
  readonly runSdkNode: typeof runSdkNode;
};

/** Installs the real framework and raster adapters once in each acceptance worker. */
export function setupAcceptanceAdapters(adapters: AcceptanceAdapters): void {
  ({
    Box,
    Cell,
    Chart,
    Deck,
    Group,
    Image,
    Line,
    MotionScope,
    Notes,
    P,
    Placeholder,
    Row,
    Section,
    Shape,
    Slide,
    SlideLayout,
    SlideMaster,
    SlideNumber,
    Span,
    Step,
    Sub,
    Sup,
    Table,
    Text,
    expandDocument,
    appendJSX,
    useMotionScope,
    paint,
    paintSync,
    validatePaintOptions,
    prepareConsumerNodeModules,
    runSdkNode,
  } = adapters);
}
