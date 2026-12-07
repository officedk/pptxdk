import { resolve } from "node:path";
import { fileURLToPath } from "node:url";

import type { OfficialCapabilityName } from "@officedk/pptxdk/capabilities";
import {
  API,
  ElementFlags,
  SignatureKind,
  SymbolFlags,
  TypeFlags,
  type Checker,
  type IndexInfo,
  type Symbol as CompilerSymbol,
  type TupleType,
  type Type,
  type TypeReference,
} from "typescript-7/unstable/sync";

/** Scalar domains authored directly by public TypeScript types. */
export type ScalarDomainKind =
  | "string"
  | "number"
  | "boolean"
  | "hex-color"
  | "px-length"
  | "pt-length"
  | "percent-length"
  | "fr-length"
  | "iso-date";

/**
 * Runtime handles whose interior is not part of the authored data contract.
 * A coverage scenario only has to supply a legal handle value; its fields are
 * owned by the producing SDK API.
 */
export type OpaqueHandleKind =
  | "Uint8Array"
  | "Date"
  | "AbortSignal"
  | "URL"
  | "Theme"
  | "MorphKey"
  | "MotionScopeHandle"
  | "SlideLayoutDefinition"
  | "SlideLayoutContainer"
  | "FontProvider"
  | "CommonNode"
  | "CommonContainer"
  | "ReactElement";

export type PublicPropertyField = {
  readonly name: string;
  readonly optional: boolean;
  readonly type: PublicTypeNode;
};

/**
 * Normalized authored type tree. `typeId` is the compiler type identity; cycle
 * nodes point back to an ancestor so the tree stays finite without suppressing
 * shared types at sibling paths.
 */
export type PublicTypeNode =
  | {
      readonly kind: "literal";
      readonly typeId: number;
      readonly value: string | number | boolean;
    }
  | {
      readonly kind: "scalar";
      readonly typeId: number;
      readonly scalar: ScalarDomainKind;
    }
  | { readonly kind: "null"; readonly typeId: number }
  | { readonly kind: "never"; readonly typeId: number }
  | {
      readonly kind: "opaque";
      readonly typeId: number;
      readonly handle: OpaqueHandleKind;
    }
  | {
      readonly kind: "array";
      readonly typeId: number;
      readonly element: PublicTypeNode;
    }
  | {
      readonly kind: "tuple";
      readonly typeId: number;
      readonly elements: readonly {
        readonly flag: "required" | "optional" | "rest" | "variadic";
        readonly type: PublicTypeNode;
      }[];
    }
  | {
      readonly kind: "object";
      readonly typeId: number;
      readonly aliasName?: string | undefined;
      readonly properties: readonly PublicPropertyField[];
      readonly indexValue?: PublicTypeNode | undefined;
    }
  | {
      readonly kind: "union";
      readonly typeId: number;
      readonly discriminantKey?: string | undefined;
      readonly members: readonly PublicTypeNode[];
    }
  | { readonly kind: "cycle"; readonly targetTypeId: number };

export type PublicObjectNode = Extract<PublicTypeNode, { kind: "object" }>;

/** One top-level author property, attributed to the capability that must prove its values. */
export type PublicTypeRoot = {
  readonly capability: OfficialCapabilityName;
  /** Public declaration that mounts this root. */
  readonly declaration: string;
  /** Path relative to the declaration props, using `[]` for arrays and `*` for index keys. */
  readonly path: string;
  readonly type: PublicTypeNode;
};

export type PublicDeclarationEntry = {
  readonly entry: "react" | "vanilla";
  readonly module: PublicModuleName;
  readonly typeName: string;
  readonly props: PublicObjectNode;
};

/**
 * One public authoring declaration. Task 07 consumes `react.props`/`vanilla.props`
 * for generation; value coverage consumes the capability-attributed `roots`.
 */
export type PublicDeclarationSpec = {
  readonly kind: string;
  /** Primary capability, or undefined for framework-only bridge declarations. */
  readonly capability: OfficialCapabilityName | undefined;
  readonly react?: PublicDeclarationEntry | undefined;
  readonly vanilla?: PublicDeclarationEntry | undefined;
  readonly roots: readonly PublicTypeRoot[];
};

export type PublicModuleName =
  | "root"
  | "capabilities"
  | "react"
  | "vanilla"
  | "node"
  | "preview";

export type PublicOptionSpec = {
  readonly module: PublicModuleName;
  readonly typeName: string;
  readonly type: PublicTypeNode;
};

export type PublicTypeSurface = {
  readonly declarations: readonly PublicDeclarationSpec[];
  readonly options: readonly PublicOptionSpec[];
};

/** A public type construct the extractor cannot normalize without guessing. */
export class UnsupportedPublicTypeError extends Error {
  readonly entryName: string;
  readonly path: string;
  readonly flags: number;
  readonly flagName: string;
  readonly typeText: string;

  constructor(options: {
    readonly entryName: string;
    readonly path: string;
    readonly type: Type;
    readonly checker: Checker;
    readonly reason?: string | undefined;
  }) {
    const flagName = readFlagName(options.type.flags);
    const typeText = options.checker
      .typeToString(options.type)
      .replace(/\s+/gu, " ")
      .slice(0, 200);
    super(
      `Unsupported public type${options.reason === undefined ? "" : ` (${options.reason})`}: entry ${JSON.stringify(options.entryName)} path ${JSON.stringify(options.path)} has TypeFlags ${options.type.flags} (${flagName}): ${typeText}`,
    );
    this.name = "UnsupportedPublicTypeError";
    this.entryName = options.entryName;
    this.path = options.path;
    this.flags = options.type.flags;
    this.flagName = flagName;
    this.typeText = typeText;
  }
}

type DeclarationDefinition = {
  readonly kind: string;
  readonly capability: OfficialCapabilityName | undefined;
  readonly react?: {
    readonly typeName: string;
    readonly exportName: string;
  };
  readonly vanilla?: {
    readonly typeName: string;
    readonly exportName: string;
  };
  readonly defaultCapability?: OfficialCapabilityName | undefined;
  readonly propertyCapabilities?: Readonly<
    Record<string, OfficialCapabilityName>
  >;
  /** React framework slots are not part of the authored declaration surface. */
  readonly ignoredProperties?: readonly string[];
};

const motionControlCapabilities = {
  motion: "motion",
} as const;

const motionPropsCapabilities = {
  enter: "motion",
  emphasis: "motion",
  exit: "motion",
  startAt: "motion",
  publishStart: "motion",
  publishEnd: "motion",
  motion: "motion",
} as const;

const slideMasterCapabilities = {
  ...motionPropsCapabilities,
  placeholders: "placeholder",
  textStyles: "text",
  style: "text",
  background: "slide-background",
  transition: "transition",
  advanceAfter: "transition",
  footerPlaceholders: "footer-placeholder",
  colorMap: "masters",
  theme: "masters",
  headerFooter: "masters",
} as const;

const slideLayoutCapabilities = {
  ...slideMasterCapabilities,
  layout: "masters",
  colorMapOverride: "masters",
  themeOverride: "masters",
} as const;

const declarationDefinitions: readonly DeclarationDefinition[] = [
  {
    kind: "deck",
    capability: "masters",
    react: { typeName: "DeckProps", exportName: "Deck" },
    vanilla: { typeName: "DeckAuthorProps", exportName: "deck" },
    propertyCapabilities: {
      style: "text",
      notesHeaderFooter: "footer-placeholder",
      handoutHeaderFooter: "footer-placeholder",
    },
  },
  {
    kind: "slide-master",
    capability: "masters",
    react: { typeName: "SlideMasterProps", exportName: "SlideMaster" },
    vanilla: { typeName: "SlideMasterAuthorProps", exportName: "slideMaster" },
    propertyCapabilities: slideMasterCapabilities,
  },
  {
    kind: "slide-layout",
    capability: "masters",
    react: { typeName: "SlideLayoutProps", exportName: "SlideLayout" },
    vanilla: { typeName: "SlideLayoutAuthorProps", exportName: "slideLayout" },
    propertyCapabilities: slideLayoutCapabilities,
  },
  {
    kind: "slide",
    capability: "masters",
    react: { typeName: "SlideProps", exportName: "Slide" },
    vanilla: { typeName: "SlideAuthorProps", exportName: "slide" },
    // JSX/imperative placeholder fills are expanded into child nodes before a document is
    // observed, so only master and layout placeholder maps remain declarative props.
    ignoredProperties: ["placeholders"],
    propertyCapabilities: {
      placeholders: "placeholder",
      style: "text",
      background: "slide-background",
      transition: "transition",
      advanceAfter: "transition",
      dateTime: "footer-placeholder",
      footer: "footer-placeholder",
      slideNumber: "footer-placeholder",
      colorMapOverride: "masters",
      themeOverride: "masters",
    },
  },
  {
    kind: "section",
    capability: "notes",
    react: { typeName: "SectionProps", exportName: "Section" },
    vanilla: { typeName: "SectionAuthorProps", exportName: "section" },
  },
  {
    kind: "box",
    capability: "box",
    react: { typeName: "BoxProps", exportName: "Box" },
    vanilla: { typeName: "BoxAuthorProps", exportName: "box" },
    propertyCapabilities: motionPropsCapabilities,
  },
  {
    kind: "shape",
    capability: "shape",
    react: { typeName: "ShapeProps", exportName: "Shape" },
    vanilla: { typeName: "ShapeAuthorProps", exportName: "shape" },
    propertyCapabilities: motionPropsCapabilities,
  },
  {
    kind: "line",
    capability: "line",
    react: { typeName: "LineProps", exportName: "Line" },
    vanilla: { typeName: "LineAuthorProps", exportName: "line" },
    propertyCapabilities: motionPropsCapabilities,
  },
  {
    kind: "group",
    capability: "group",
    react: { typeName: "GroupProps", exportName: "Group" },
    vanilla: { typeName: "GroupAuthorProps", exportName: "group" },
    propertyCapabilities: motionPropsCapabilities,
  },
  {
    kind: "image",
    capability: "image",
    react: { typeName: "ImageProps", exportName: "Image" },
    vanilla: { typeName: "ImageAuthorProps", exportName: "image" },
    propertyCapabilities: motionPropsCapabilities,
  },
  {
    kind: "video",
    capability: "video",
    react: { typeName: "VideoProps", exportName: "Video" },
    vanilla: { typeName: "VideoDeclarationProps", exportName: "video" },
  },
  {
    kind: "audio",
    capability: "audio",
    react: { typeName: "AudioProps", exportName: "Audio" },
    vanilla: { typeName: "AudioDeclarationProps", exportName: "audio" },
  },
  {
    kind: "table",
    capability: "table",
    react: { typeName: "TableProps", exportName: "Table" },
    vanilla: { typeName: "TableAuthorProps", exportName: "table" },
    propertyCapabilities: motionPropsCapabilities,
  },
  {
    kind: "row",
    capability: "table",
    react: { typeName: "RowProps", exportName: "Row" },
    vanilla: { typeName: "RowAuthorProps", exportName: "row" },
  },
  {
    kind: "cell",
    capability: "table",
    react: { typeName: "CellProps", exportName: "Cell" },
    vanilla: { typeName: "CellAuthorProps", exportName: "cell" },
  },
  {
    kind: "chart",
    capability: "chart",
    react: { typeName: "ChartProps", exportName: "Chart" },
    vanilla: { typeName: "ChartAuthorProps", exportName: "chart" },
    propertyCapabilities: motionPropsCapabilities,
  },
  {
    kind: "text",
    capability: "text",
    react: { typeName: "TextProps", exportName: "Text" },
    vanilla: { typeName: "TextAuthorProps", exportName: "text" },
    propertyCapabilities: motionPropsCapabilities,
  },
  {
    kind: "paragraph",
    capability: "text",
    react: { typeName: "ParagraphProps", exportName: "P" },
    vanilla: { typeName: "ParagraphAuthorProps", exportName: "paragraph" },
    propertyCapabilities: motionPropsCapabilities,
  },
  {
    kind: "span",
    capability: "text",
    react: { typeName: "SpanProps", exportName: "Span" },
    vanilla: { typeName: "SpanAuthorProps", exportName: "span" },
  },
  {
    kind: "sup",
    capability: "text",
    react: { typeName: "SupProps", exportName: "Sup" },
    vanilla: { typeName: "SupAuthorProps", exportName: "sup" },
  },
  {
    kind: "sub",
    capability: "text",
    react: { typeName: "SubProps", exportName: "Sub" },
    vanilla: { typeName: "SubAuthorProps", exportName: "sub" },
  },
  {
    kind: "slide-number",
    capability: "text",
    react: { typeName: "SlideNumberProps", exportName: "SlideNumber" },
    vanilla: { typeName: "SlideNumberAuthorProps", exportName: "slideNumber" },
  },
  {
    kind: "date-time",
    capability: "text",
    react: { typeName: "DateTimeProps", exportName: "DateTime" },
    vanilla: { typeName: "DateTimeAuthorProps", exportName: "dateTime" },
  },
  {
    kind: "notes",
    capability: "notes",
    react: { typeName: "NotesProps", exportName: "Notes" },
    vanilla: { typeName: "NotesAuthorProps", exportName: "notes" },
  },
  {
    kind: "comment",
    capability: "comment",
    react: { typeName: "CommentProps", exportName: "Comment" },
    vanilla: { typeName: "CommentAuthorProps", exportName: "comment" },
  },
  {
    kind: "placeholder",
    capability: "placeholder",
    react: { typeName: "PlaceholderProps", exportName: "Placeholder" },
    vanilla: {
      typeName: "PlaceholderAuthorProps",
      exportName: "placeholder",
    },
  },
  {
    kind: "motion-scope",
    capability: "motion",
    react: { typeName: "MotionScopeProps", exportName: "MotionScope" },
    vanilla: {
      typeName: "MotionScopeAuthorProps",
      exportName: "motionScope",
    },
    propertyCapabilities: motionControlCapabilities,
  },
  {
    kind: "motion-step",
    capability: "motion",
    react: { typeName: "StepProps", exportName: "Step" },
    vanilla: { typeName: "MotionStepAuthorProps", exportName: "step" },
  },
  {
    kind: "mount",
    capability: undefined,
    react: { typeName: "MountProps", exportName: "Mount" },
  },
];

const optionDefinitions: readonly {
  readonly module: PublicModuleName;
  readonly typeName: string;
}[] = [
  { module: "root", typeName: "ResolveOptions" },
  { module: "root", typeName: "EmitOptions" },
  { module: "root", typeName: "BuildOptions" },
  { module: "root", typeName: "PreviewOptions" },
  { module: "root", typeName: "CodegenOptions" },
  { module: "root", typeName: "ImportOptions" },
  { module: "root", typeName: "FontOptions" },
  { module: "root", typeName: "PathOptions" },
  { module: "root", typeName: "EffectOptions" },
  { module: "root", typeName: "InstantEffectOptions" },
  { module: "root", typeName: "SpinOptions" },
  { module: "root", typeName: "BreatheOptions" },
  { module: "root", typeName: "FillColorOptions" },
  { module: "preview", typeName: "PaintOptions" },
  { module: "preview", typeName: "PreviewOptions" },
  { module: "node", typeName: "PngPaintOptions" },
  { module: "node", typeName: "NodeResolveOptions" },
  { module: "node", typeName: "NodeBuildOptions" },
  { module: "node", typeName: "NodePreviewOptions" },
  { module: "node", typeName: "BuildFromSourceOptions" },
  { module: "node", typeName: "PreviewFromSourceOptions" },
  { module: "node", typeName: "ResolveFromSourceOptions" },
  { module: "react", typeName: "ExpandDocumentOptions" },
  { module: "react", typeName: "ExpandFragmentOptions" },
  { module: "react", typeName: "AppendJSXOptions" },
];

/** Internal helper type aliases that intentionally are not authoring entries. */
const allowedSharedPropTypes: ReadonlySet<string> = new Set([
  "ElementProps",
  "MorphProps",
  "MotionProps",
  "MediaPlaybackProps",
  "VanillaFactoryProps",
  "DocumentProps",
  "NotesDeclarationProps",
  "SlideLayoutDataProps",
]);

const allowedVanillaPropAliases: ReadonlySet<string> = new Set([
  "DeckProps",
  "SlideLayoutProps",
  "SlideMasterProps",
  "SlideProps",
]);

const moduleSpecifiers: Readonly<Record<PublicModuleName, string>> = {
  root: "@officedk/pptxdk",
  capabilities: "@officedk/pptxdk/capabilities",
  react: "@officedk/pptxdk/react",
  vanilla: "@officedk/pptxdk/vanilla",
  node: "@officedk/pptxdk/node",
  preview: "@officedk/pptxdk/preview",
};

const moduleAliases: Readonly<Record<PublicModuleName, string>> = {
  root: "RootApi",
  capabilities: "CapabilitiesApi",
  react: "ReactApi",
  vanilla: "VanillaApi",
  node: "NodeApi",
  preview: "PreviewApi",
};

const opaqueHandleNames: Readonly<Record<string, OpaqueHandleKind>> = {
  Uint8Array: "Uint8Array",
  Date: "Date",
  AbortSignal: "AbortSignal",
  URL: "URL",
  Theme: "Theme",
  MorphKey: "MorphKey",
  MotionScopeHandle: "MotionScopeHandle",
  SlideLayoutDefinition: "SlideLayoutDefinition",
  SlideLayoutContainer: "SlideLayoutContainer",
  FontProvider: "FontProvider",
  CommonNode: "CommonNode",
  TextNode: "CommonNode",
  ParagraphNode: "CommonNode",
  SpanNode: "CommonNode",
  SupNode: "CommonNode",
  SubNode: "CommonNode",
  SlideNumberNode: "CommonNode",
  DateTimeNode: "CommonNode",
  ChartNode: "CommonNode",
  TableNode: "CommonNode",
  RowNode: "CommonNode",
  CellNode: "CommonNode",
  ImageNode: "CommonNode",
  VideoNode: "CommonNode",
  AudioNode: "CommonNode",
  GroupNode: "CommonNode",
  ShapeNode: "CommonNode",
  LineNode: "CommonNode",
  PlaceholderNode: "CommonNode",
  NotesNode: "CommonNode",
  CommentNode: "CommonNode",
  MotionScopeNode: "CommonNode",
  MotionStepNode: "CommonNode",
  DeckNode: "CommonNode",
  SectionNode: "CommonNode",
  SlideNode: "CommonNode",
  SlideMasterNode: "CommonNode",
  SlideLayoutNode: "CommonNode",
  CommonContainer: "CommonContainer",
  DeckContainer: "CommonContainer",
  SlideContainer: "CommonContainer",
  SlideMasterContainer: "CommonContainer",
  RichTextContainer: "CommonContainer",
  ReactElement: "ReactElement",
  ReactNode: "ReactElement",
  ReactPortal: "ReactElement",
  TypedElement: "ReactElement",
  UnbrandedElement: "ReactElement",
};

const allowedTemplateLiterals: readonly {
  readonly texts: readonly string[];
  readonly types: readonly ScalarDomainKind[];
  readonly scalar: ScalarDomainKind;
}[] = [
  { texts: ["#", ""], types: ["string"], scalar: "hex-color" },
  { texts: ["", "px"], types: ["number"], scalar: "px-length" },
  { texts: ["", "pt"], types: ["number"], scalar: "pt-length" },
  { texts: ["", "%"], types: ["number"], scalar: "percent-length" },
  { texts: ["", "fr"], types: ["number"], scalar: "fr-length" },
  {
    texts: ["", "-", "-", ""],
    types: ["number", "number", "number"],
    scalar: "iso-date",
  },
];

type ExtractContext = {
  readonly entryName: string;
  readonly checker: Checker;
  /** Allocates negative ids for normalized nodes that have no compiler identity. */
  readonly nextSyntheticTypeId: () => number;
};

function createExtractContext(
  entryName: string,
  checker: Checker,
): ExtractContext {
  let nextSyntheticTypeId = -1;
  return {
    entryName,
    checker,
    nextSyntheticTypeId: () => nextSyntheticTypeId--,
  };
}

const canonicalTypeFlags: readonly (readonly [string, number])[] = [
  ["Any", TypeFlags.Any],
  ["Unknown", TypeFlags.Unknown],
  ["Undefined", TypeFlags.Undefined],
  ["Null", TypeFlags.Null],
  ["Void", TypeFlags.Void],
  ["String", TypeFlags.String],
  ["Number", TypeFlags.Number],
  ["BigInt", TypeFlags.BigInt],
  ["Boolean", TypeFlags.Boolean],
  ["ESSymbol", TypeFlags.ESSymbol],
  ["StringLiteral", TypeFlags.StringLiteral],
  ["NumberLiteral", TypeFlags.NumberLiteral],
  ["BigIntLiteral", TypeFlags.BigIntLiteral],
  ["BooleanLiteral", TypeFlags.BooleanLiteral],
  ["UniqueESSymbol", TypeFlags.UniqueESSymbol],
  ["EnumLiteral", TypeFlags.EnumLiteral],
  ["Enum", TypeFlags.Enum],
  ["NonPrimitive", TypeFlags.NonPrimitive],
  ["Never", TypeFlags.Never],
  ["TypeParameter", TypeFlags.TypeParameter],
  ["Object", TypeFlags.Object],
  ["Index", TypeFlags.Index],
  ["TemplateLiteral", TypeFlags.TemplateLiteral],
  ["StringMapping", TypeFlags.StringMapping],
  ["Substitution", TypeFlags.Substitution],
  ["IndexedAccess", TypeFlags.IndexedAccess],
  ["Conditional", TypeFlags.Conditional],
  ["Union", TypeFlags.Union],
  ["Intersection", TypeFlags.Intersection],
];

function readFlagName(flags: number): string {
  const names = canonicalTypeFlags
    .filter(([, value]) => (flags & value) === value)
    .map(([name]) => name);
  return names.length === 0 ? `0x${flags.toString(16)}` : names.join(" | ");
}

function symbolName(type: Type): string | undefined {
  return (type.getAliasSymbol() ?? type.getSymbol())?.name;
}

function opaqueHandleOf(type: Type): OpaqueHandleKind | undefined {
  const name = symbolName(type);
  return name === undefined ? undefined : opaqueHandleNames[name];
}

function isEmptyObjectType(type: Type, checker: Checker): boolean {
  return (
    (type.flags & TypeFlags.Object) !== 0 &&
    checker.getPropertiesOfType(type).length === 0 &&
    checker.getIndexInfosOfType(type).length === 0 &&
    checker.getSignaturesOfType(type, SignatureKind.Call).length === 0 &&
    checker.getSignaturesOfType(type, SignatureKind.Construct).length === 0
  );
}

function literalValue(type: Type): string | number | boolean {
  const value = (type as { readonly value?: string | number | boolean }).value;
  if (
    typeof value !== "string" &&
    typeof value !== "number" &&
    typeof value !== "boolean"
  ) {
    throw new Error(`Literal type ${type.id} has no printable scalar value.`);
  }
  return value;
}

function isUndefinedMember(type: Type): boolean {
  return (type.flags & TypeFlags.Undefined) !== 0;
}

function hasBooleanPair(members: readonly Type[]): boolean {
  const values = new Set(
    members
      .filter((member) => (member.flags & TypeFlags.BooleanLiteral) !== 0)
      .map((member) => literalValue(member)),
  );
  return values.size === 2 && values.has(false) && values.has(true);
}

function templateLiteralScalar(
  type: Type,
  checker: Checker,
  context: ExtractContext,
  path: string,
): ScalarDomainKind {
  const template = type as unknown as {
    readonly texts: readonly string[];
    getTypes(): readonly Type[];
  };
  const texts = template.texts;
  const types = template.getTypes();
  for (const allowed of allowedTemplateLiterals) {
    if (
      allowed.texts.length !== texts.length ||
      allowed.types.length !== types.length
    ) {
      continue;
    }
    if (!allowed.texts.every((text, index) => text === texts[index])) continue;
    if (
      !allowed.types.every(
        (kind, index) => scalarFlagKind(types[index]!.flags) === kind,
      )
    ) {
      continue;
    }
    return allowed.scalar;
  }
  throw new UnsupportedPublicTypeError({
    entryName: context.entryName,
    path,
    type,
    checker,
    reason:
      "template literal is outside the six supported color, unit, and ISO date shapes",
  });
}

function scalarFlagKind(flags: number): ScalarDomainKind | undefined {
  if ((flags & TypeFlags.String) !== 0) return "string";
  if ((flags & TypeFlags.Number) !== 0) return "number";
  if ((flags & TypeFlags.Boolean) !== 0) return "boolean";
  return undefined;
}

function makeUnion(
  typeId: number,
  members: readonly PublicTypeNode[],
): PublicTypeNode {
  if (members.length === 0) return { kind: "never", typeId };
  if (members.length === 1) return members[0]!;
  const objects = members.filter(
    (member): member is PublicObjectNode => member.kind === "object",
  );
  const discriminantKey =
    objects.length === members.length
      ? findDiscriminantKey(objects)
      : undefined;
  return {
    kind: "union",
    typeId,
    ...(discriminantKey === undefined ? {} : { discriminantKey }),
    members,
  };
}

function findDiscriminantKey(
  objects: readonly PublicObjectNode[],
): string | undefined {
  if (objects.length < 2) return undefined;
  const first = objects[0]!;
  const candidates = first.properties
    .filter((property) => !property.optional)
    .map((property) => property.name);
  for (const key of candidates.sort()) {
    const values: string[] = [];
    let valid = true;
    for (const object of objects) {
      const field = object.properties.find((property) => property.name === key);
      if (
        field === undefined ||
        field.optional ||
        field.type.kind !== "literal"
      ) {
        valid = false;
        break;
      }
      values.push(`${typeof field.type.value}:${String(field.type.value)}`);
    }
    if (valid && new Set(values).size === values.length) return key;
  }
  return undefined;
}

function mergePropertyTypes(
  types: readonly PublicTypeNode[],
  nextSyntheticTypeId: () => number,
): PublicTypeNode {
  const unique = [
    ...new Map(types.map((type) => [typeIdOf(type), type])).values(),
  ];
  if (unique.length === 1) return unique[0]!;
  return {
    kind: "union",
    typeId: nextSyntheticTypeId(),
    members: unique,
  };
}

function typeIdOf(type: PublicTypeNode): number {
  return type.kind === "cycle" ? type.targetTypeId : type.typeId;
}

function mergeObjectNodes(
  nodes: readonly PublicObjectNode[],
  typeId: number,
  mode: "union" | "intersection",
  nextSyntheticTypeId: () => number,
): PublicObjectNode {
  const names = new Set<string>();
  for (const node of nodes) {
    for (const property of node.properties) names.add(property.name);
  }
  const properties: PublicPropertyField[] = [];
  for (const name of [...names].sort()) {
    const fields = nodes
      .map((node) => node.properties.find((property) => property.name === name))
      .filter((field): field is PublicPropertyField => field !== undefined);
    const optional =
      mode === "union"
        ? fields.length < nodes.length ||
          fields.every((field) => field.optional)
        : fields.every((field) => field.optional);
    properties.push({
      name,
      optional,
      type: mergePropertyTypes(
        fields.map((field) => field.type),
        nextSyntheticTypeId,
      ),
    });
  }
  const indexValues = nodes
    .map((node) => node.indexValue)
    .filter((value): value is PublicTypeNode => value !== undefined);
  const indexValue =
    indexValues.length === 0
      ? undefined
      : mergePropertyTypes(indexValues, nextSyntheticTypeId);
  const aliasName = nodes
    .map((node) => node.aliasName)
    .find((name) => name !== undefined && name !== "__type");
  return {
    kind: "object",
    typeId,
    ...(aliasName === undefined ? {} : { aliasName }),
    properties,
    ...(indexValue === undefined ? {} : { indexValue }),
  };
}

function collectIntersectionBranches(type: Type): Type[][] {
  if (type.isUnionType()) {
    return type
      .getTypes()
      .filter((member) => !isUndefinedMember(member))
      .flatMap((member) => collectIntersectionBranches(member));
  }
  if (!type.isIntersectionType()) return [[type]];
  let combinations: Type[][] = [[]];
  for (const member of type.getTypes()) {
    if ((member.flags & TypeFlags.Never) !== 0) return [];
    const branches = collectIntersectionBranches(member);
    if (branches.length === 0) return [];
    combinations = combinations.flatMap((prefix) =>
      branches.map((branch) => [...prefix, ...branch]),
    );
  }
  return combinations;
}

function extractType(
  type: Type,
  path: string,
  ancestors: ReadonlySet<number>,
  context: ExtractContext,
): PublicTypeNode {
  const { checker, entryName } = context;
  if (type.isErrorType()) {
    throw new UnsupportedPublicTypeError({
      entryName,
      path,
      type,
      checker,
      reason: "compiler error type",
    });
  }
  const opaque = opaqueHandleOf(type);
  if (opaque !== undefined) {
    return { kind: "opaque", typeId: type.id, handle: opaque };
  }

  const flags = type.flags;

  if (type.isUnionType()) {
    const members = type.getTypes();
    const defined = members.filter((member) => !isUndefinedMember(member));
    if (defined.length === 0) return { kind: "never", typeId: type.id };
    const booleanPair = hasBooleanPair(defined);
    if (booleanPair && defined.length === 2) {
      return { kind: "scalar", typeId: type.id, scalar: "boolean" };
    }
    const nodes = defined
      .filter(
        (member) =>
          !booleanPair || (member.flags & TypeFlags.BooleanLiteral) === 0,
      )
      .map((member) => extractType(member, path, ancestors, context));
    if (booleanPair) {
      nodes.push({
        kind: "scalar",
        typeId: context.nextSyntheticTypeId(),
        scalar: "boolean",
      });
    }
    return makeUnion(type.id, nodes);
  }

  if (type.isIntersectionType()) {
    return extractIntersection(type, path, ancestors, context);
  }

  if ((flags & TypeFlags.StringLiteral) !== 0) {
    return {
      kind: "literal",
      typeId: type.id,
      value: literalValue(type) as string,
    };
  }
  if ((flags & TypeFlags.NumberLiteral) !== 0) {
    return {
      kind: "literal",
      typeId: type.id,
      value: literalValue(type) as number,
    };
  }
  if ((flags & TypeFlags.BooleanLiteral) !== 0) {
    return {
      kind: "literal",
      typeId: type.id,
      value: literalValue(type) as boolean,
    };
  }
  if ((flags & TypeFlags.EnumLiteral) !== 0) {
    return {
      kind: "literal",
      typeId: type.id,
      value: literalValue(type) as string | number,
    };
  }
  if ((flags & TypeFlags.String) !== 0) {
    return { kind: "scalar", typeId: type.id, scalar: "string" };
  }
  if ((flags & TypeFlags.Number) !== 0) {
    return { kind: "scalar", typeId: type.id, scalar: "number" };
  }
  if ((flags & TypeFlags.Boolean) !== 0) {
    return { kind: "scalar", typeId: type.id, scalar: "boolean" };
  }
  if ((flags & TypeFlags.TemplateLiteral) !== 0) {
    return {
      kind: "scalar",
      typeId: type.id,
      scalar: templateLiteralScalar(type, checker, context, path),
    };
  }
  if ((flags & TypeFlags.Null) !== 0) return { kind: "null", typeId: type.id };
  if ((flags & TypeFlags.Never) !== 0)
    return { kind: "never", typeId: type.id };
  if ((flags & TypeFlags.Undefined) !== 0) {
    return { kind: "never", typeId: type.id };
  }

  if ((flags & TypeFlags.Enum) !== 0) {
    if (type.isUnionType()) {
      const nodes = type
        .getTypes()
        .filter((member) => !isUndefinedMember(member))
        .map((member) => extractType(member, path, ancestors, context));
      return makeUnion(type.id, nodes);
    }
    throw new UnsupportedPublicTypeError({
      entryName,
      path,
      type,
      checker,
      reason: "computed enum cannot be enumerated",
    });
  }

  if (checker.isTupleType(type)) {
    const tuple = (
      type.isTypeReference() ? type.getTarget() : type
    ) as TupleType;
    const elements = checker.getTypeArguments(type as never);
    const flagsList = tuple.elementFlags ?? [];
    const next = withAncestor(ancestors, type.id);
    return {
      kind: "tuple",
      typeId: type.id,
      elements: elements.map((element, index) => ({
        flag: elementFlag(flagsList[index] ?? ElementFlags.Required),
        type: extractType(element, `${path}[]`, next, context),
      })),
    };
  }

  if (checker.isArrayType(type)) {
    const [element] = checker.getTypeArguments(type as TypeReference);
    if (element === undefined) {
      throw new UnsupportedPublicTypeError({
        entryName,
        path,
        type,
        checker,
        reason: "array element type is missing",
      });
    }
    return {
      kind: "array",
      typeId: type.id,
      element: extractType(element, `${path}[]`, ancestors, context),
    };
  }

  if ((flags & TypeFlags.Object) !== 0) {
    if (ancestors.has(type.id)) {
      return { kind: "cycle", targetTypeId: type.id };
    }
    if (checker.getSignaturesOfType(type, SignatureKind.Call).length > 0) {
      throw new UnsupportedPublicTypeError({
        entryName,
        path,
        type,
        checker,
        reason: "callable object is not a declared opaque handle",
      });
    }
    if (checker.getSignaturesOfType(type, SignatureKind.Construct).length > 0) {
      throw new UnsupportedPublicTypeError({
        entryName,
        path,
        type,
        checker,
        reason: "constructable object is not a declared opaque handle",
      });
    }
    return extractObjectProperties(type, path, ancestors, context);
  }

  throw new UnsupportedPublicTypeError({ entryName, path, type, checker });
}

function extractObjectProperties(
  type: Type,
  path: string,
  ancestors: ReadonlySet<number>,
  context: ExtractContext,
): PublicObjectNode {
  const { checker } = context;
  const next = withAncestor(ancestors, type.id);
  const properties = checker
    .getPropertiesOfType(type)
    .filter(
      (property) =>
        property.name !== "children" &&
        property.name !== "key" &&
        !property.name.startsWith("__@"),
    )
    .map((property): PublicPropertyField => {
      const propertyType = checker.getTypeOfSymbol(property);
      if (propertyType === undefined) {
        throw new Error(`Missing type for property ${property.name}.`);
      }
      return {
        name: property.name,
        optional: isOptionalProperty(property, propertyType),
        type: extractType(
          propertyType,
          path === "" ? property.name : `${path}.${property.name}`,
          next,
          context,
        ),
      };
    })
    .sort((left, right) => left.name.localeCompare(right.name));
  const indexInfos = checker.getIndexInfosOfType(type);
  const indexValue =
    indexInfos.length === 0
      ? undefined
      : extractIndexValue(indexInfos, path, next, context);
  const aliasName = type.getAliasSymbol()?.name ?? type.getSymbol()?.name;
  return {
    kind: "object",
    typeId: type.id,
    ...(aliasName === undefined || aliasName === "__type" ? {} : { aliasName }),
    properties,
    ...(indexValue === undefined ? {} : { indexValue }),
  };
}

function extractIndexValue(
  indexInfos: readonly IndexInfo[],
  path: string,
  ancestors: ReadonlySet<number>,
  context: ExtractContext,
): PublicTypeNode {
  const nodes = indexInfos.map((info) =>
    extractType(
      info.valueType,
      path === "" ? "*" : `${path}.*`,
      ancestors,
      context,
    ),
  );
  return makeUnion(context.nextSyntheticTypeId(), nodes);
}

function isOptionalProperty(
  property: CompilerSymbol,
  propertyType: Type,
): boolean {
  if ((property.flags & SymbolFlags.Optional) !== 0) return true;
  return (
    propertyType.isUnionType() &&
    propertyType.getTypes().some((member) => isUndefinedMember(member))
  );
}

function withAncestor(
  ancestors: ReadonlySet<number>,
  typeId: number,
): ReadonlySet<number> {
  if (ancestors.has(typeId)) return ancestors;
  const next = new Set(ancestors);
  next.add(typeId);
  return next;
}

function elementFlag(
  flag: (typeof ElementFlags)[keyof typeof ElementFlags],
): "required" | "optional" | "rest" | "variadic" {
  if ((flag & ElementFlags.Optional) !== 0) return "optional";
  if ((flag & ElementFlags.Rest) !== 0) return "rest";
  if ((flag & ElementFlags.Variadic) !== 0) return "variadic";
  return "required";
}

function extractIntersection(
  type: Type,
  path: string,
  ancestors: ReadonlySet<number>,
  context: ExtractContext,
): PublicTypeNode {
  const { checker, entryName } = context;
  const members = type.isIntersectionType() ? type.getTypes() : [];
  if (members.some((member) => (member.flags & TypeFlags.Never) !== 0)) {
    return { kind: "never", typeId: type.id };
  }
  const scalars = members.filter(
    (member) => scalarFlagKind(member.flags) !== undefined,
  );
  const emptyObjects = members.filter((member) =>
    isEmptyObjectType(member, checker),
  );
  if (scalars.length === 1 && emptyObjects.length === members.length - 1) {
    return {
      kind: "scalar",
      typeId: type.id,
      scalar: scalarFlagKind(scalars[0]!.flags)!,
    };
  }

  const combinations = collectIntersectionBranches(type);
  if (combinations.length === 0) {
    return { kind: "never", typeId: type.id };
  }
  const branches: PublicTypeNode[] = [];
  for (const combination of combinations) {
    const objects = combination.filter(
      (member) =>
        (member.flags & TypeFlags.Object) !== 0 &&
        !isEmptyObjectType(member, checker),
    );
    if (objects.length !== combination.length) {
      throw new UnsupportedPublicTypeError({
        entryName,
        path,
        type,
        checker,
        reason: "intersection mixes objects with non-object members",
      });
    }
    const nodes = combination.map((member) =>
      extractType(member, path, ancestors, context),
    );
    if (nodes.some((node) => node.kind !== "object")) {
      throw new UnsupportedPublicTypeError({
        entryName,
        path,
        type,
        checker,
        reason: "intersection branch is not an object",
      });
    }
    branches.push(
      mergeObjectNodes(
        nodes.filter(
          (node): node is PublicObjectNode => node.kind === "object",
        ),
        type.id,
        "intersection",
        context.nextSyntheticTypeId,
      ),
    );
  }
  return makeUnion(type.id, branches);
}

/** Flattens a normalized declaration tree into its top-level object branches. */
export function publicObjectBranches(
  node: PublicTypeNode,
): readonly PublicObjectNode[] {
  if (node.kind === "object") return [node];
  if (node.kind === "union") {
    return node.members.flatMap((member) => publicObjectBranches(member));
  }
  return [];
}

/** Top-level properties merged across every object branch of a declaration. */
export function publicTopLevelFields(
  node: PublicTypeNode,
): readonly PublicPropertyField[] {
  const branches = publicObjectBranches(node);
  if (branches.length === 0) return [];
  let syntheticTypeId = -1;
  const merged = mergeObjectNodes(
    branches,
    typeIdOf(node),
    "union",
    () => syntheticTypeId--,
  );
  return merged.properties;
}

function moduleImportLines(): string {
  const modules = Object.keys(moduleSpecifiers) as PublicModuleName[];
  const imports = modules
    .map(
      (module) =>
        `import type * as ${moduleAliases[module]} from ${JSON.stringify(moduleSpecifiers[module])};`,
    )
    .join("\n");
  const reExports = `export type { ${modules.map((module) => moduleAliases[module]).join(", ")} };`;
  return `${imports}\n${reExports}`;
}

function surfaceSource(): string {
  const lines = [moduleImportLines(), "", "export type Surface = {"];
  for (const definition of declarationDefinitions) {
    if (definition.react !== undefined) {
      lines.push(
        `  ${JSON.stringify(`react:${definition.kind}`)}: ${moduleAliases.react}.${definition.react.typeName};`,
      );
    }
    if (definition.vanilla !== undefined) {
      lines.push(
        `  ${JSON.stringify(`vanilla:${definition.kind}`)}: ${moduleAliases.vanilla}.${definition.vanilla.typeName};`,
      );
    }
  }
  for (const option of optionDefinitions) {
    lines.push(
      `  ${JSON.stringify(`option:${option.module}:${option.typeName}`)}: ${moduleAliases[option.module]}.${option.typeName};`,
    );
  }
  lines.push("};", "");
  return lines.join("\n");
}

type CompilerSession = {
  readonly checker: Checker;
  readonly entrySource: unknown;
};

function diagnosticMessageText(diagnostic: {
  readonly messageText?: unknown;
}): string {
  const message = diagnostic.messageText;
  if (typeof message === "string") return message;
  if (
    typeof message === "object" &&
    message !== null &&
    "messageText" in message &&
    typeof (message as { readonly messageText: unknown }).messageText ===
      "string"
  ) {
    return (message as { readonly messageText: string }).messageText;
  }
  return String(message);
}

function openCompilerSession(options: {
  readonly packageRoot: string;
  readonly entrySource: string;
}): { session: CompilerSession; close(): void } {
  const virtualDirectory = `${options.packageRoot}/__public_type_extractor__`;
  const configPath = `${virtualDirectory}/tsconfig.json`;
  const entryPath = `${virtualDirectory}/entry.ts`;
  const overlay = new Map<string, string>([
    [
      configPath,
      JSON.stringify({
        compilerOptions: {
          strict: true,
          module: "NodeNext",
          moduleResolution: "NodeNext",
          target: "ES2022",
          lib: ["ES2022", "DOM"],
          jsx: "react-jsx",
          types: [],
          customConditions: [],
          exactOptionalPropertyTypes: true,
          noEmit: true,
          skipLibCheck: true,
        },
        files: ["entry.ts"],
      }),
    ],
    [entryPath, options.entrySource],
  ]);
  const api = new API({
    cwd: options.packageRoot,
    fs: {
      fileExists: (fileName) => (overlay.has(fileName) ? true : undefined),
      readFile: (fileName) => overlay.get(fileName),
    },
  });
  try {
    const snapshot = api.updateSnapshot({ openProjects: [configPath] });
    const project = snapshot.getProject(configPath);
    if (project === undefined) {
      throw new Error(
        `Unable to open the public type extraction project at ${configPath}.`,
      );
    }
    const diagnostics = project.program.getSemanticDiagnostics();
    if (diagnostics.length > 0) {
      throw new Error(
        `Public type extraction project has semantic diagnostics:\n${diagnostics
          .map(
            (diagnostic) =>
              `- ${diagnosticMessageText(diagnostic as unknown as { readonly messageText?: unknown })}`,
          )
          .join("\n")}`,
      );
    }
    const entrySource = project.program.getSourceFile(entryPath);
    if (entrySource === undefined) {
      throw new Error(`Unable to load the extraction entry ${entryPath}.`);
    }
    return {
      session: { checker: project.checker, entrySource },
      close: () => {
        snapshot.dispose();
        api.close();
      },
    };
  } catch (error) {
    api.close();
    throw error;
  }
}

function surfaceProperties(
  session: CompilerSession,
  surfaceName = "Surface",
): ReadonlyMap<string, Type> {
  const { checker, entrySource } = session;
  const moduleSymbol = checker.getSymbolAtLocation(entrySource as never);
  if (moduleSymbol === undefined) {
    throw new Error("Unable to resolve the extraction module.");
  }
  const exports = checker.getExportsOfModule(moduleSymbol);
  const surfaceSymbol = exports.find((symbol) => symbol.name === surfaceName);
  if (surfaceSymbol === undefined) {
    throw new Error(`Unable to find exported type ${surfaceName}.`);
  }
  const surfaceType = checker.getDeclaredTypeOfSymbol(surfaceSymbol);
  const properties = new Map<string, Type>();
  for (const property of checker.getPropertiesOfType(surfaceType)) {
    const type = checker.getTypeOfSymbol(property);
    if (type === undefined) {
      throw new Error(`Missing extracted type for ${property.name}.`);
    }
    properties.set(property.name, type);
  }
  return properties;
}

function declarationRoots(
  definition: DeclarationDefinition,
  props: PublicObjectNode,
): PublicTypeRoot[] {
  const capability = definition.defaultCapability ?? definition.capability;
  if (capability === undefined) return [];
  const ignored = new Set([
    "children",
    "key",
    ...(definition.ignoredProperties ?? []),
  ]);
  const roots: PublicTypeRoot[] = [];
  for (const field of publicTopLevelFields(props)) {
    if (ignored.has(field.name)) continue;
    roots.push({
      capability: definition.propertyCapabilities?.[field.name] ?? capability,
      declaration: definition.kind,
      path: field.name,
      type: field.type,
    });
  }
  return roots;
}

function comparePropertyNames(
  left: PublicObjectNode,
  right: PublicObjectNode,
): string | undefined {
  const ignored = new Set(["children", "key"]);
  const leftNames = publicTopLevelFields(left)
    .map((field) => field.name)
    .filter((name) => !ignored.has(name))
    .sort();
  const rightNames = publicTopLevelFields(right)
    .map((field) => field.name)
    .filter((name) => !ignored.has(name))
    .sort();
  if (
    leftNames.length === rightNames.length &&
    leftNames.every((name, index) => name === rightNames[index])
  ) {
    return undefined;
  }
  return `React props [${leftNames.join(", ")}] differ from Vanilla author props [${rightNames.join(", ")}]`;
}

function verifyModuleExports(checker: Checker, entrySource: unknown): void {
  const optionModules = new Set<PublicModuleName>([
    "root",
    "capabilities",
    "react",
    "vanilla",
    "node",
    "preview",
  ]);
  const moduleAliasesToCheck = new Map<string, PublicModuleName>();
  for (const [module, alias] of Object.entries(moduleAliases) as readonly [
    PublicModuleName,
    string,
  ][]) {
    if (
      module === "react" ||
      module === "vanilla" ||
      optionModules.has(module)
    ) {
      moduleAliasesToCheck.set(alias, module);
    }
  }
  const entryModule = checker.getSymbolAtLocation(entrySource as never);
  if (entryModule === undefined) return;
  const aliases = checker.getExportsOfModule(entryModule);
  const targetModules = new Map<PublicModuleName, CompilerSymbol>();
  for (const alias of aliases) {
    const module = moduleAliasesToCheck.get(alias.name);
    if (module === undefined) continue;
    targetModules.set(module, checker.getAliasedSymbol(alias));
  }
  const canonicalOptionSymbols = new Set<CompilerSymbol>();
  for (const definition of optionDefinitions) {
    const target = targetModules.get(definition.module);
    if (target === undefined) continue;
    const member = checker.getMemberInModuleExports(
      target,
      definition.typeName,
    );
    if (member === undefined) continue;
    canonicalOptionSymbols.add(
      (member.flags & SymbolFlags.Alias) !== 0
        ? checker.getAliasedSymbol(member)
        : member,
    );
  }
  for (const [module, target] of targetModules) {
    const registeredComponents = new Set(
      declarationDefinitions
        .map((definition) =>
          module === "react"
            ? definition.react?.exportName
            : module === "vanilla"
              ? definition.vanilla?.exportName
              : undefined,
        )
        .filter((name): name is string => name !== undefined),
    );
    if (module === "react" || module === "vanilla") {
      for (const definition of declarationDefinitions) {
        const exportName =
          module === "react"
            ? definition.react?.exportName
            : definition.vanilla?.exportName;
        if (exportName === undefined) continue;
        if (
          checker.getMemberInModuleExports(target, exportName) === undefined
        ) {
          throw new Error(
            `Registered public ${module} entry ${JSON.stringify(exportName)} for ${JSON.stringify(definition.kind)} is not exported by ${moduleSpecifiers[module]}.`,
          );
        }
      }
    }
    if (optionModules.has(module)) {
      for (const definition of optionDefinitions) {
        if (definition.module !== module) continue;
        if (
          checker.getMemberInModuleExports(target, definition.typeName) ===
          undefined
        ) {
          throw new Error(
            `Registered public ${module} option type ${JSON.stringify(definition.typeName)} is not exported by ${moduleSpecifiers[module]}.`,
          );
        }
      }
    }
    for (const exported of checker.getExportsOfModule(target)) {
      if (optionModules.has(module) && exported.name.endsWith("Options")) {
        const canonical =
          (exported.flags & SymbolFlags.Alias) !== 0
            ? checker.getAliasedSymbol(exported)
            : exported;
        const registered =
          optionDefinitions.some(
            (definition) =>
              definition.module === module &&
              definition.typeName === exported.name,
          ) || canonicalOptionSymbols.has(canonical);
        if (!registered) {
          throw new Error(
            `Unregistered public ${module} option type ${JSON.stringify(exported.name)}. Add it to the public type extractor option table.`,
          );
        }
      }
      if (
        (module === "react" || module === "vanilla") &&
        exported.name.endsWith("Props") &&
        !allowedSharedPropTypes.has(exported.name) &&
        !(module === "vanilla" && allowedVanillaPropAliases.has(exported.name))
      ) {
        const registered = declarationDefinitions.some(
          (definition) =>
            (module === "react" &&
              definition.react?.typeName === exported.name) ||
            (module === "vanilla" &&
              definition.vanilla?.typeName === exported.name),
        );
        if (!registered) {
          throw new Error(
            `Unregistered public ${module} props type ${JSON.stringify(exported.name)}. Add it to the public type extractor entry table.`,
          );
        }
      }
      if (
        module !== "react" ||
        registeredComponents.has(exported.name) ||
        !/^[A-Z]/u.test(exported.name)
      ) {
        continue;
      }
      let symbol = exported;
      if ((symbol.flags & SymbolFlags.Alias) !== 0) {
        symbol = checker.getAliasedSymbol(symbol);
      }
      const valueFlags =
        SymbolFlags.Function | SymbolFlags.Variable | SymbolFlags.Class;
      if ((symbol.flags & valueFlags) === 0) continue;
      const type = checker.getTypeOfSymbol(symbol);
      if (type === undefined) continue;
      if (
        checker.getSignaturesOfType(type, SignatureKind.Construct).length > 0
      ) {
        continue;
      }
      if (checker.getSignaturesOfType(type, SignatureKind.Call).length === 0) {
        continue;
      }
      throw new Error(
        `Unregistered public react component ${JSON.stringify(exported.name)}. Add it to the public type extractor entry table.`,
      );
    }
  }
}

const publicTypeSurfaceCache = new Map<string, PublicTypeSurface>();

/** Recursively freezes an extracted surface so callers can share one immutable instance. */
function deepFreezeSurface<T>(value: T): T {
  if (typeof value !== "object" || value === null || Object.isFrozen(value)) {
    return value;
  }
  Object.freeze(value);
  for (const child of Object.values(value)) deepFreezeSurface(child);
  return value;
}

/**
 * Normalizes every public authoring declaration and stage option type from the
 * built `@officedk/pptxdk` declarations. Throws `UnsupportedPublicTypeError`
 * for any compiler construct that is not explicitly supported.
 *
 * Results are memoized per resolved package root and deeply frozen: every caller
 * in one process shares the same immutable surface without restarting the
 * compiler, and mutation attempts fail immediately instead of drifting between
 * the generator, certifier, and value-coverage layers.
 */
export function extractPublicTypes(options?: {
  readonly packageRoot?: string;
}): PublicTypeSurface {
  const packageRoot = resolve(
    options?.packageRoot ?? fileURLToPath(new URL("../../", import.meta.url)),
  );
  const cached = publicTypeSurfaceCache.get(packageRoot);
  if (cached !== undefined) return cached;
  const opened = openCompilerSession({
    packageRoot,
    entrySource: surfaceSource(),
  });
  try {
    const session = opened.session;
    const checker = session.checker;
    const properties = surfaceProperties(session);
    const declarations: PublicDeclarationSpec[] = [];
    for (const definition of declarationDefinitions) {
      const reactType = properties.get(`react:${definition.kind}`);
      const vanillaType = properties.get(`vanilla:${definition.kind}`);
      const react =
        reactType === undefined
          ? undefined
          : {
              entry: "react" as const,
              module: "react" as const,
              typeName: definition.react?.typeName ?? "",
              props: requireObjectNode(
                extractType(
                  reactType,
                  "",
                  new Set(),
                  createExtractContext(`react:${definition.kind}`, checker),
                ),
                definition,
                "react",
              ),
            };
      const vanilla =
        vanillaType === undefined
          ? undefined
          : {
              entry: "vanilla" as const,
              module: "vanilla" as const,
              typeName: definition.vanilla?.typeName ?? "",
              props: requireObjectNode(
                extractType(
                  vanillaType,
                  "",
                  new Set(),
                  createExtractContext(`vanilla:${definition.kind}`, checker),
                ),
                definition,
                "vanilla",
              ),
            };
      if (react !== undefined && vanilla !== undefined) {
        const difference = comparePropertyNames(react.props, vanilla.props);
        if (difference !== undefined) {
          throw new Error(
            `Public declaration ${JSON.stringify(definition.kind)} is out of sync: ${difference}.`,
          );
        }
      }
      const props = react?.props ?? vanilla?.props;
      declarations.push({
        kind: definition.kind,
        capability: definition.capability,
        ...(react === undefined ? {} : { react }),
        ...(vanilla === undefined ? {} : { vanilla }),
        roots: props === undefined ? [] : declarationRoots(definition, props),
      });
    }

    const options: PublicOptionSpec[] = [];
    for (const definition of optionDefinitions) {
      const type = properties.get(
        `option:${definition.module}:${definition.typeName}`,
      );
      if (type === undefined) {
        throw new Error(
          `Missing public option type ${definition.module}:${definition.typeName}.`,
        );
      }
      options.push({
        module: definition.module,
        typeName: definition.typeName,
        type: extractType(
          type,
          definition.typeName,
          new Set(),
          createExtractContext(
            `${definition.module}:${definition.typeName}`,
            checker,
          ),
        ),
      });
    }

    verifyModuleExports(checker, session.entrySource);
    const surface = deepFreezeSurface<PublicTypeSurface>({
      declarations,
      options,
    });
    publicTypeSurfaceCache.set(packageRoot, surface);
    return surface;
  } finally {
    opened.close();
  }
}

function requireObjectNode(
  node: PublicTypeNode,
  definition: DeclarationDefinition,
  entry: string,
): PublicObjectNode {
  if (node.kind === "object") return node;
  if (node.kind === "union") {
    const branches = publicObjectBranches(node);
    if (branches.length > 0) {
      let syntheticTypeId = -1;
      return mergeObjectNodes(
        branches,
        node.typeId,
        "union",
        () => syntheticTypeId--,
      );
    }
  }
  throw new Error(
    `Public declaration ${JSON.stringify(definition.kind)} ${entry} props normalized to ${node.kind}, expected object branches.`,
  );
}

/**
 * Test seam: normalizes one exported type from a synthetic source module. The
 * source is overlaid on the real built package, so unsupported constructs fail
 * with the same code path used by `extractPublicTypes`. Declared type aliases
 * and generic interfaces are read without instantiation, which keeps
 * unbound type parameters visible to the fail-closed checks.
 */
export function extractPublicTypeFromSource(
  source: string,
  typeName = "Target",
  options?: { readonly packageRoot?: string },
): PublicTypeNode {
  const packageRoot = resolve(
    options?.packageRoot ?? fileURLToPath(new URL("../../", import.meta.url)),
  );
  const opened = openCompilerSession({
    packageRoot,
    entrySource: source,
  });
  try {
    const session = opened.session;
    const checker = session.checker;
    const moduleSymbol = checker.getSymbolAtLocation(
      session.entrySource as never,
    );
    if (moduleSymbol === undefined) {
      throw new Error("Unable to resolve the synthetic extraction module.");
    }
    const symbol = checker
      .getExportsOfModule(moduleSymbol)
      .find((exported) => exported.name === typeName);
    if (symbol === undefined) {
      throw new Error(
        `Unable to extract ${typeName} from the synthetic source.`,
      );
    }
    return extractType(
      checker.getDeclaredTypeOfSymbol(symbol),
      "",
      new Set(),
      createExtractContext(typeName, checker),
    );
  } finally {
    opened.close();
  }
}
