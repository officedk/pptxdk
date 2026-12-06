import {
  Align,
  Direction,
  Display,
  Edge,
  FlexDirection,
  Gutter,
  Justify,
  MeasureMode,
  PositionType,
  Unit,
  Wrap,
  type MeasureFunction,
  type Node as YogaNode,
  type Yoga,
} from "yoga-layout/load";

import { BuildError, toBuildDiagnostic } from "#/kernel/diagnostics.ts";
import {
  expandedSpacing,
  parseLayoutNumber,
  type CustomContainerMode,
  type CustomContainerSolver,
  type LayoutCommitMetadata,
  type LayoutGridTracks,
  type LayoutNodeMeasure,
  type LayoutSolver,
  type LayoutSolverNode,
  type LayoutSolverPort,
} from "#/kernel/layout-protocol.ts";
import {
  flexContainerStyleKeys,
  flexItemStyleKeys,
  paddingStyleShape,
} from "#/kernel/layout-schemas.ts";
import type {
  LayoutLength,
  LayoutStyle,
  PaddingStyle,
  Rect,
} from "#/kernel/types.ts";

export const paddingStyleKeys = Object.keys(
  paddingStyleShape,
) as readonly (keyof PaddingStyle)[];

const f32Buf = new Float32Array(1);
const u32Buf = new Uint32Array(f32Buf.buffer);

/** Rounds positive finite numbers up to the nearest representable IEEE-754 float32 so Yoga never truncates intrinsic sizes downward. */
function ceilFloat32(value: number): number {
  if (!(value > 0) || !Number.isFinite(value)) return value;
  f32Buf[0] = value;
  if (f32Buf[0] < value) {
    u32Buf[0] = u32Buf[0]! + 1;
  }
  return f32Buf[0];
}

function fail(
  path: string,
  code: string,
  message: string,
  details?: Readonly<Record<string, unknown>>,
): never {
  throw new BuildError([toBuildDiagnostic(path, code, message, details)]);
}

export function isStyleRecord(
  value: unknown,
): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

export function parseLayoutLength(
  value: unknown,
  name: string,
  path: string,
  nonNegative = true,
): number | undefined {
  if (value === undefined || value === "auto") return undefined;
  if (typeof value === "string") {
    const percent = /^(-?(?:\d+(?:\.\d*)?|\.\d+))%$/u.exec(value);
    if (percent === null) {
      fail(
        path,
        "invalid-layout-style",
        `${name} must be a pixel number, percentage, or auto`,
      );
    }
    const amount = Number(percent[1]);
    if (!Number.isFinite(amount) || (nonNegative && amount < 0)) {
      fail(path, "invalid-layout-style", `${name} cannot be less than 0`);
    }
    return undefined;
  }
  const amount = parseLayoutNumber(value, name, path);
  if (nonNegative && amount < 0) {
    fail(path, "invalid-layout-style", `${name} cannot be less than 0`);
  }
  return amount;
}

export function styleLength(
  value: LayoutLength | undefined,
): number | undefined {
  return typeof value === "number" ? value : undefined;
}

/**
 * Validates container-level Block/Flex display and container-only property eligibility.
 */
export function validateBlockFlexContainerContext(
  value: Record<string, unknown>,
  path: string,
  isContainer: boolean,
  customContainers: readonly CustomContainerMode[] = [],
): NonNullable<LayoutStyle["display"]> {
  const customContainerKeys = customContainers.flatMap(
    (mode) => mode.containerStyleKeys,
  );
  if (
    !isContainer &&
    ((value["display"] !== undefined &&
      value["display"] !== "none" &&
      value["display"] !== "block") ||
      Object.keys(value).some(
        (key) =>
          (flexContainerStyleKeys as readonly string[]).includes(key) ||
          customContainerKeys.includes(key),
      ))
  ) {
    fail(
      path,
      "invalid-layout-context",
      "Container-only styles cannot be used on objects without layout children",
    );
  }
  const display = value["display"];
  const customDisplays = customContainers.map((mode) => mode.display);
  if (
    display !== undefined &&
    display !== "block" &&
    display !== "flex" &&
    display !== "none" &&
    !customDisplays.includes(display as NonNullable<LayoutStyle["display"]>)
  ) {
    const supported = ["block", "flex", ...customDisplays, "none"];
    const list =
      supported.length <= 2
        ? supported.join(" or ")
        : `${supported.slice(0, -1).join(", ")}, or ${supported.at(-1)}`;
    fail(path, "unsupported-layout-value", `display only supports ${list}`);
  }
  return (
    (display as NonNullable<LayoutStyle["display"]> | undefined) ?? "block"
  );
}

export function validateBlockFlexContainerProperties(
  value: Record<string, unknown>,
  resolvedDisplay: NonNullable<LayoutStyle["display"]>,
  path: string,
  customContainers: readonly CustomContainerMode[] = [],
): void {
  const activeCustomMode = customContainers.find(
    (mode) => mode.display === resolvedDisplay,
  );
  for (const key of flexContainerStyleKeys) {
    if (
      value[key] !== undefined &&
      resolvedDisplay !== "flex" &&
      !(activeCustomMode?.sharedContainerProperties.includes(key) ?? false)
    ) {
      const supported = [
        "flex",
        ...customContainers
          .filter((mode) => mode.sharedContainerProperties.includes(key))
          .map((mode) => mode.display),
      ];
      const label = supported.map((mode) => `"${mode}"`).join(" or ");
      // Property mode mismatches are style-level mistakes. The internal `invalid-layout-style`
      // code is mapped by diagnostics.ts to the public `invalid-style` diagnostic code, the same
      // code used for any other value that the active display mode cannot honor.
      fail(
        path,
        "invalid-layout-style",
        `${key} is only applicable to display: ${label} containers`,
        { field: `style.${key}` },
      );
    }
  }
}

/**
 * Rejects flex item properties on objects whose parent does not establish a flex formatting
 * context, and self alignment on parents that are neither flex nor grid.
 */
export function validateBlockFlexItemProperties(
  style: LayoutStyle,
  parentStyle: LayoutStyle,
  path: string,
): void {
  const parentDisplay = parentStyle.display ?? "block";
  for (const key of flexItemStyleKeys) {
    if (style[key] === undefined || parentDisplay === "flex") continue;
    fail(
      path,
      "invalid-layout-style",
      `${key} is only applicable to children of display: "flex" containers`,
      { field: `style.${key}` },
    );
  }
  if (
    style.alignSelf !== undefined &&
    parentDisplay !== "flex" &&
    parentDisplay !== "grid"
  ) {
    fail(
      path,
      "invalid-layout-style",
      'alignSelf is only applicable to children of display: "flex" or "grid" containers',
      { field: "style.alignSelf" },
    );
  }
  // Absolutely positioned children leave the flex formatting context, so flex item properties
  // cannot participate in layout. Match grid behavior and reject them instead of ignoring them.
  if (parentDisplay === "flex" && style.position === "absolute") {
    for (const key of [...flexItemStyleKeys, "alignSelf"] as const) {
      if (style[key] === undefined) continue;
      fail(
        path,
        "invalid-layout-style",
        `${key} is not applicable to position: "absolute" children of display: "flex" containers`,
        { field: `style.${key}` },
      );
    }
  }
}

export function validateBlockFlexLayoutContextBounds(
  value: Record<string, unknown>,
  allowsPadding: boolean,
  path: string,
): void {
  const position =
    (value["position"] as LayoutStyle["position"] | undefined) ?? "static";
  if (
    position === "static" &&
    ["inset", "left", "top", "right", "bottom"].some(
      (key) => value[key] !== undefined,
    )
  ) {
    fail(
      path,
      "invalid-layout-context",
      "Position offsets are only applicable to relative or absolute elements",
    );
  }
  if (
    !allowsPadding &&
    paddingStyleKeys.some((key) => value[key] !== undefined)
  ) {
    fail(
      path,
      "invalid-layout-context",
      "padding is only applicable to layout containers",
    );
  }
  const minWidth = value["minWidth"];
  const maxWidth = value["maxWidth"];
  if (
    typeof minWidth === "number" &&
    typeof maxWidth === "number" &&
    minWidth > maxWidth
  ) {
    fail(
      path,
      "invalid-layout-style",
      "minWidth cannot be greater than maxWidth",
    );
  }
  const minHeight = value["minHeight"];
  const maxHeight = value["maxHeight"];
  if (
    typeof minHeight === "number" &&
    typeof maxHeight === "number" &&
    minHeight > maxHeight
  ) {
    fail(
      path,
      "invalid-layout-style",
      "minHeight cannot be greater than maxHeight",
    );
  }
}

function yogaJustify(
  value: NonNullable<LayoutStyle["justifyContent"]>,
): Justify {
  switch (value) {
    case "start":
    case "flex-start":
      return Justify.FlexStart;
    case "end":
    case "flex-end":
      return Justify.FlexEnd;
    case "center":
      return Justify.Center;
    case "space-between":
      return Justify.SpaceBetween;
    case "space-around":
      return Justify.SpaceAround;
    case "space-evenly":
      return Justify.SpaceEvenly;
  }
  const exhaustiveCheck: never = value;
  throw new Error(`Unsupported justifyContent: ${String(exhaustiveCheck)}`);
}

function yogaAlign(
  value: NonNullable<LayoutStyle["alignItems"]> | "auto",
): Align {
  switch (value) {
    case "auto":
      return Align.Auto;
    case "start":
    case "flex-start":
      return Align.FlexStart;
    case "end":
    case "flex-end":
      return Align.FlexEnd;
    case "center":
      return Align.Center;
    case "stretch":
      return Align.Stretch;
    case "baseline":
      return Align.Baseline;
  }
  const exhaustiveCheck: never = value;
  throw new Error(`Unsupported alignItems: ${String(exhaustiveCheck)}`);
}

function yogaAlignContent(
  value: NonNullable<LayoutStyle["alignContent"]>,
): Align {
  switch (value) {
    case "start":
    case "flex-start":
      return Align.FlexStart;
    case "end":
    case "flex-end":
      return Align.FlexEnd;
    case "center":
      return Align.Center;
    case "space-between":
      return Align.SpaceBetween;
    case "space-around":
      return Align.SpaceAround;
    case "space-evenly":
      return Align.SpaceEvenly;
    case "stretch":
      return Align.Stretch;
  }
  const exhaustiveCheck: never = value;
  throw new Error(`Unsupported alignContent: ${String(exhaustiveCheck)}`);
}

const yogaFlexDirections = {
  row: FlexDirection.Row,
  column: FlexDirection.Column,
  "row-reverse": FlexDirection.RowReverse,
  "column-reverse": FlexDirection.ColumnReverse,
} satisfies Readonly<
  Record<NonNullable<LayoutStyle["flexDirection"]>, FlexDirection>
>;

const yogaDisplays = {
  block: Display.Flex,
  flex: Display.Flex,
  grid: Display.Flex,
  none: Display.None,
} satisfies Readonly<Record<NonNullable<LayoutStyle["display"]>, Display>>;

const yogaPositions = {
  absolute: PositionType.Absolute,
  relative: PositionType.Relative,
  static: PositionType.Static,
} satisfies Readonly<
  Record<NonNullable<LayoutStyle["position"]>, PositionType>
>;

const yogaWraps = {
  nowrap: Wrap.NoWrap,
  wrap: Wrap.Wrap,
} satisfies Readonly<Record<NonNullable<LayoutStyle["flexWrap"]>, Wrap>>;

function rowDirection(style: LayoutStyle): boolean {
  const direction = yogaFlexDirections[style.flexDirection ?? "row"];
  return (
    direction === FlexDirection.Row || direction === FlexDirection.RowReverse
  );
}

function reverseDirection(style: LayoutStyle): boolean {
  const direction = yogaFlexDirections[style.flexDirection ?? "row"];
  return (
    direction === FlexDirection.RowReverse ||
    direction === FlexDirection.ColumnReverse
  );
}

function setLength(
  yoga: YogaNode,
  property:
    | "width"
    | "height"
    | "minWidth"
    | "minHeight"
    | "maxWidth"
    | "maxHeight"
    | "flexBasis",
  value: LayoutLength | undefined,
): void {
  const setters = {
    width: ["setWidth", "setWidthPercent"],
    height: ["setHeight", "setHeightPercent"],
    minWidth: ["setMinWidth", "setMinWidthPercent"],
    minHeight: ["setMinHeight", "setMinHeightPercent"],
    maxWidth: ["setMaxWidth", "setMaxWidthPercent"],
    maxHeight: ["setMaxHeight", "setMaxHeightPercent"],
    flexBasis: ["setFlexBasis", "setFlexBasisPercent"],
  } as const;
  const [pointSetter, percentSetter] = setters[property];
  const percent =
    typeof value === "string" ? /^(\d+(?:\.\d*)?|\.\d+)%$/u.exec(value) : null;
  if (percent !== null) {
    yoga[percentSetter](Number(percent[1]));
    return;
  }
  if (typeof value === "number") {
    yoga[pointSetter](value);
    return;
  }
  if (value === "auto") {
    const autoSetter = {
      width: "setWidthAuto",
      height: "setHeightAuto",
      minWidth: "setMinWidth",
      minHeight: "setMinHeight",
      maxWidth: "setMaxWidth",
      maxHeight: "setMaxHeight",
      flexBasis: "setFlexBasisAuto",
    }[property] as keyof YogaNode;
    const setter = yoga[autoSetter] as ((amount?: number) => void) | undefined;
    if (setter !== undefined) setter.call(yoga);
  }
}

function setPosition(
  yoga: YogaNode,
  edge: Edge,
  value: LayoutLength | undefined,
): void {
  if (value === undefined || value === "auto") return;
  yoga.setPosition(edge, value);
}

type BlockFlexNode = {
  readonly view: LayoutSolverNode;
  readonly path: string;
  readonly style: LayoutStyle;
  readonly yoga: YogaNode;
  readonly isRoot: boolean;
  readonly isContainer: boolean;
  readonly propagatesBaseline: boolean;
  readonly preservesIntrinsicSize?: boolean | undefined;
  readonly contentMinimumsEnforced?: boolean | undefined;
  readonly measure?: LayoutNodeMeasure | undefined;
  readonly customHandler?: CustomContainerSolver | undefined;
  parent?: BlockFlexNode;
  readonly children: BlockFlexNode[];
  readonly escaped: BlockFlexNode[];
  measureFunction?: MeasureFunction;
  baselineContent?: YogaNode;
  baseline?: number | undefined;
  allocatedHeight?: number | undefined;
  gridTracks?: LayoutGridTracks | undefined;
  relativeGridArea?: Rect | undefined;
};

const hasIntrinsicMeasurement = (n: BlockFlexNode): boolean =>
  n.measure !== undefined ||
  n.customHandler !== undefined ||
  Boolean(n.contentMinimumsEnforced);

const needsCeilFloat32 = (n: BlockFlexNode): boolean =>
  n.measure !== undefined || Boolean(n.contentMinimumsEnforced);

function applyBlockFlexStyle(
  yoga: YogaNode,
  style: LayoutStyle,
  parent: LayoutStyle,
  isRoot: boolean,
  isContainer: boolean,
  isCustomContainer: boolean,
): void {
  const display = style.display ?? "block";
  yoga.setDisplay(yogaDisplays[display]);
  const position = yogaPositions[style.position ?? "static"];
  const positioned = position !== PositionType.Static || isRoot;
  yoga.setPositionType(
    isRoot && position === PositionType.Static
      ? PositionType.Relative
      : position,
  );
  if (!positioned && isCustomContainer) {
    // Delegated custom containers place items with local absolute positions.
    // A static container must still form a containing block so those positions resolve locally,
    // while author absolute descendants escape to the nearest positioned ancestor before layout.
    yoga.setAlwaysFormsContainingBlock(true);
  }
  for (const [edge, value] of [
    [Edge.Left, style.left ?? style.inset],
    [Edge.Top, style.top ?? style.inset],
    [Edge.Right, style.right ?? style.inset],
    [Edge.Bottom, style.bottom ?? style.inset],
  ] as const) {
    setPosition(yoga, edge, value);
  }
  if (style.aspectRatio !== undefined) yoga.setAspectRatio(style.aspectRatio);
  const flex = display === "flex";
  yoga.setFlexDirection(
    flex
      ? yogaFlexDirections[style.flexDirection ?? "row"]
      : FlexDirection.Column,
  );
  if (flex && style.flexWrap !== undefined) {
    yoga.setFlexWrap(yogaWraps[style.flexWrap]);
  }
  if (flex && style.justifyContent !== undefined) {
    const align = style.justifyContent;
    const isReversed = reverseDirection(style);
    const physicalAlign: NonNullable<LayoutStyle["justifyContent"]> =
      align === "start"
        ? isReversed
          ? "flex-end"
          : "flex-start"
        : align === "end"
          ? isReversed
            ? "flex-start"
            : "flex-end"
          : align;
    yoga.setJustifyContent(yogaJustify(physicalAlign));
  }
  if (flex && style.alignItems !== undefined) {
    yoga.setAlignItems(yogaAlign(style.alignItems));
  }
  if (flex && style.alignContent !== undefined) {
    yoga.setAlignContent(yogaAlignContent(style.alignContent));
  } else if (flex && style.flexWrap === "wrap") {
    // Yoga stacks flex lines from start edge by default; CSS stretches lines with remaining space by default.
    yoga.setAlignContent(Align.Stretch);
  }
  if ((flex || isCustomContainer) && style.gap !== undefined) {
    yoga.setGap(Gutter.All, style.gap);
  }
  if ((flex || isCustomContainer) && style.rowGap !== undefined) {
    yoga.setGap(Gutter.Row, style.rowGap);
  }
  if ((flex || isCustomContainer) && style.columnGap !== undefined) {
    yoga.setGap(Gutter.Column, style.columnGap);
  }
  for (const key of [
    "width",
    "height",
    "minWidth",
    "minHeight",
    "maxWidth",
    "maxHeight",
  ] as const) {
    setLength(yoga, key, style[key]);
  }
  const padding = expandedSpacing(style, "padding");
  yoga.setPadding(Edge.Top, padding.top);
  yoga.setPadding(Edge.Right, padding.right);
  yoga.setPadding(Edge.Bottom, padding.bottom);
  yoga.setPadding(Edge.Left, padding.left);
  if (!isRoot) {
    const margin = expandedSpacing(style, "margin");
    yoga.setMargin(Edge.Top, margin.top);
    yoga.setMargin(Edge.Right, margin.right);
    yoga.setMargin(Edge.Bottom, margin.bottom);
    yoga.setMargin(Edge.Left, margin.left);
    if (parent.display === "flex") {
      yoga.setFlexShrink(style.flexShrink ?? 1);
      if (style.flex !== undefined) {
        yoga.setFlexGrow(style.flex);
        yoga.setFlexShrink(style.flexShrink ?? 1);
        yoga.setFlexBasis(0);
      }
      if (style.flexGrow !== undefined) yoga.setFlexGrow(style.flexGrow);
      if (style.flexBasis !== undefined) {
        setLength(yoga, "flexBasis", style.flexBasis);
      }
      if (style.alignSelf !== undefined) {
        yoga.setAlignSelf(yogaAlign(style.alignSelf));
      }
    } else {
      yoga.setFlexShrink(0);
    }
  }
  if (isContainer && style.display !== "flex") {
    yoga.setAlignItems(Align.Stretch);
  }
}

/**
 * Creates the Block & Flex layout solver backed by Yoga, handling CSS-subset block/flex defaults,
 * automatic minimum sizes, text baseline alignment & propagation, containing-block escaping,
 * loose canvas geometry, and delegated custom container collaboration.
 */
export function createBlockFlexLayoutSolver(options: {
  readonly yoga: Yoga;
  readonly dimensions: { readonly width: number; readonly height: number };
  readonly customContainers?: readonly CustomContainerSolver[];
}): LayoutSolver {
  const { yoga: Yoga, dimensions, customContainers = [] } = options;
  const config = Yoga.Config.create();
  config.setPointScaleFactor(0);
  const internalNodes = new WeakMap<LayoutSolverNode, BlockFlexNode>();
  const orphanNodes = new Set<BlockFlexNode>();
  let rootNode: BlockFlexNode | undefined;
  let disposed = false;

  const findCustomHandler = (
    display: LayoutStyle["display"],
  ): CustomContainerSolver | undefined =>
    customContainers.find((handler) => handler.handlesDisplay(display));

  const asInternal = (node: LayoutSolverNode): BlockFlexNode => {
    const internal = internalNodes.get(node);
    if (internal === undefined) {
      throw new Error(`Unknown layout solver node: ${node.path}`);
    }
    return internal;
  };

  const containingBlock = (parent: BlockFlexNode): BlockFlexNode => {
    let current: BlockFlexNode | undefined = parent;
    while (current !== undefined) {
      if (current.isRoot) return current;
      if (
        current.style.position === "relative" ||
        current.style.position === "absolute"
      ) {
        return current;
      }
      current = current.parent;
    }
    return fail(
      parent.path,
      "layout-unavailable",
      "Positioned object is not within slide canvas",
    );
  };

  const isCrossStretchedInRowFlex = (
    node: BlockFlexNode,
    parent: BlockFlexNode,
  ): boolean => {
    if (node.style.aspectRatio !== undefined) return false;
    const effectiveAlign =
      node.style.alignSelf === undefined || node.style.alignSelf === "auto"
        ? (parent.style.alignItems ?? "stretch")
        : node.style.alignSelf;
    return effectiveAlign === "stretch";
  };

  /** Recursively determines whether a node's height is definite under CSS/Flex/Grid sizing rules. */
  const hasDefiniteNodeHeight = (n: BlockFlexNode): boolean => {
    if (n.isRoot || n.parent === undefined || n.allocatedHeight !== undefined) {
      return true;
    }
    if (typeof n.style.height === "number") return true;
    if (typeof n.style.height === "string" && n.style.height.endsWith("%")) {
      const ref =
        n.style.position === "absolute" ? containingBlock(n.parent) : n.parent;
      return ref !== undefined && hasDefiniteNodeHeight(ref);
    }
    if (n.style.position === "absolute") {
      const topOff = n.style.top ?? n.style.inset;
      const bottomOff = n.style.bottom ?? n.style.inset;
      if (
        topOff !== undefined &&
        topOff !== "auto" &&
        bottomOff !== undefined &&
        bottomOff !== "auto"
      ) {
        const ref = containingBlock(n.parent);
        return ref !== undefined && hasDefiniteNodeHeight(ref);
      }
      return false;
    }
    if (
      n.parent.style.display === "flex" &&
      (n.style.height === undefined || n.style.height === "auto")
    ) {
      if (rowDirection(n.parent.style)) {
        return (
          isCrossStretchedInRowFlex(n, n.parent) &&
          hasDefiniteNodeHeight(n.parent)
        );
      }
      return (
        ((typeof n.style.flex === "number" && n.style.flex > 0) ||
          (typeof n.style.flexGrow === "number" && n.style.flexGrow > 0) ||
          typeof n.style.flexBasis === "number" ||
          (typeof n.style.flexBasis === "string" &&
            n.style.flexBasis.endsWith("%"))) &&
        hasDefiniteNodeHeight(n.parent)
      );
    }
    return false;
  };

  const minContent = (
    node: BlockFlexNode,
    axis: "width" | "height",
  ): number | undefined => {
    if (!node.isContainer) {
      const padding = expandedSpacing(node.style, "padding");
      const computedWidth = node.yoga.getComputedWidth();
      const rawWidth = node.style.width;
      const measuredWidth =
        typeof rawWidth === "string" && rawWidth.endsWith("%")
          ? undefined
          : Math.max(0, computedWidth - padding.left - padding.right);
      const measured = node.measure?.(
        measuredWidth === undefined ? {} : { availableWidth: measuredWidth },
      );
      const result =
        axis === "width"
          ? measured?.minContentWidth
          : measured?.minContentHeight;
      if (result === undefined) return undefined;
      return (
        result +
        (axis === "width"
          ? padding.left + padding.right
          : padding.top + padding.bottom)
      );
    }
    const horizontal = axis === "width";
    if (node.customHandler !== undefined) {
      return node.customHandler.measureMinContent(node.view, axis, port);
    }
    const flexRow =
      node.style.display === "flex" &&
      rowDirection(node.style) &&
      node.style.flexWrap !== "wrap";
    const flexColumn =
      node.style.display === "flex" && !rowDirection(node.style);
    let content: number;
    if (horizontal && flexRow) {
      content = node.children.reduce(
        (total, child) => total + minContentContribution(child, axis),
        0,
      );
      content +=
        (node.style.columnGap ?? node.style.gap ?? 0) *
        Math.max(0, node.children.length - 1);
    } else if (!horizontal && (flexColumn || node.style.display !== "flex")) {
      content = node.children.reduce(
        (total, child) => total + minContentContribution(child, axis),
        0,
      );
      if (node.style.display === "flex") {
        content +=
          (node.style.rowGap ?? node.style.gap ?? 0) *
          Math.max(0, node.children.length - 1);
      }
    } else {
      content = Math.max(
        0,
        ...node.children.map((child) => minContentContribution(child, axis)),
      );
    }
    if (!horizontal && flexRow) {
      content = baselineContentHeight(node) ?? content;
    }
    if (horizontal) {
      const padding = expandedSpacing(node.style, "padding");
      content += padding.left + padding.right;
      if (!node.contentMinimumsEnforced) {
        const declared = styleLength(node.style.width);
        const maximum = styleLength(node.style.maxWidth);
        if (declared !== undefined) content = Math.min(content, declared);
        if (maximum !== undefined) content = Math.min(content, maximum);
      }
    } else {
      const padding = expandedSpacing(node.style, "padding");
      content += padding.top + padding.bottom;
      if (!node.contentMinimumsEnforced) {
        const declared = styleLength(node.style.height);
        const maximum = styleLength(node.style.maxHeight);
        if (declared !== undefined) content = Math.min(content, declared);
        if (maximum !== undefined) content = Math.min(content, maximum);
      }
    }
    return content;
  };

  const isPercentLength = (value: LayoutLength | undefined): boolean =>
    typeof value === "string" && value.endsWith("%");

  const minContentContribution = (
    node: BlockFlexNode,
    axis: "width" | "height",
  ): number => {
    const content = minContent(node, axis) ?? 0;
    const rawDimension = node.style[axis];
    const percentSizedIntrinsic =
      node.preservesIntrinsicSize === true && isPercentLength(rawDimension);
    let size = percentSizedIntrinsic
      ? 0
      : (parseLayoutLength(rawDimension, axis, node.path) ?? content);
    if (node.contentMinimumsEnforced) {
      size = Math.max(size, content);
    }
    const minimum =
      axis === "width"
        ? styleLength(node.style.minWidth)
        : styleLength(node.style.minHeight);
    const maximum =
      axis === "width"
        ? styleLength(node.style.maxWidth)
        : styleLength(node.style.maxHeight);
    if (minimum !== undefined) size = Math.max(size, minimum);
    if (maximum !== undefined && !node.contentMinimumsEnforced) {
      size = Math.min(size, maximum);
    }
    const margin = expandedSpacing(node.style, "margin");
    const total =
      size +
      (axis === "width"
        ? margin.left + margin.right
        : margin.top + margin.bottom);
    return hasIntrinsicMeasurement(node) &&
      (node.style[axis] === undefined || node.style[axis] === "auto")
      ? ceilFloat32(total)
      : total;
  };

  const automaticMinimum = (
    node: BlockFlexNode,
    axis: "width" | "height",
  ): number | undefined => {
    const rawDimension = node.style[axis];
    if (node.preservesIntrinsicSize && isPercentLength(rawDimension)) {
      return 0;
    }
    const content = minContent(node, axis);
    if (content === undefined) return undefined;
    const maximum =
      axis === "width"
        ? styleLength(node.style.maxWidth)
        : styleLength(node.style.maxHeight);
    const declared = parseLayoutLength(rawDimension, axis, node.path);
    return Math.min(
      content,
      ...(declared === undefined ? [] : [declared]),
      ...(maximum === undefined ? [] : [maximum]),
    );
  };

  const applyAutomaticMinimums = (root: BlockFlexNode): boolean => {
    let changed = false;
    const flex = root.style.display === "flex";
    if (flex) {
      const horizontal = rowDirection(root.style);
      for (const child of root.children) {
        const explicitMinimum = horizontal
          ? child.style.minWidth
          : child.style.minHeight;
        if (
          child.style.position === "absolute" ||
          (explicitMinimum !== undefined && explicitMinimum !== "auto")
        ) {
          continue;
        }
        const axis = horizontal ? "width" : "height";
        const minimum = automaticMinimum(child, axis);
        if (minimum === undefined || minimum <= 0) continue;
        const ceilChildMinimum =
          hasIntrinsicMeasurement(child) &&
          (child.style[axis] === undefined || child.style[axis] === "auto");
        if (horizontal) {
          child.yoga.setMinWidth(
            ceilChildMinimum ? ceilFloat32(minimum) : minimum,
          );
        } else {
          child.yoga.setMinHeight(
            ceilChildMinimum ? ceilFloat32(minimum) : minimum,
          );
        }
        changed = true;
      }
    }
    for (const child of root.children) {
      if (applyAutomaticMinimums(child)) changed = true;
    }
    return changed;
  };

  const resolvedChildAlignment = (
    node: BlockFlexNode,
    child: BlockFlexNode,
  ): Align => {
    // Use properties applied to Yoga to replicate its column baseline fallback to flex-start.
    const childAlignment = child.yoga.getAlignSelf();
    const alignment =
      childAlignment === Align.Auto
        ? node.yoga.getAlignItems()
        : childAlignment;
    const direction = node.yoga.getFlexDirection();
    if (
      alignment === Align.Baseline &&
      (direction === FlexDirection.Column ||
        direction === FlexDirection.ColumnReverse)
    ) {
      return Align.FlexStart;
    }
    return alignment;
  };

  const baselineParticipants = (node: BlockFlexNode): BlockFlexNode[] => {
    // Resolve participants using actual properties of layout node, ignoring raw styles dropped by non-flex parents.
    return node.children.filter(
      (child) => resolvedChildAlignment(node, child) === Align.Baseline,
    );
  };

  const hasVerticalOffset = (node: BlockFlexNode): boolean => {
    return (
      node.style.top !== undefined ||
      node.style.marginTop !== undefined ||
      node.style.bottom !== undefined ||
      node.style.marginBottom !== undefined
    );
  };

  const resolveBaselineLeaf = (node: BlockFlexNode): BlockFlexNode => {
    if (!node.isContainer || !node.propagatesBaseline) {
      if (node.measure === undefined) {
        fail(
          node.path,
          "unsupported-baseline-context",
          "Baseline alignment requires a text-bearing capability with baseline support",
        );
      }
      return node;
    }
    if (node.children.length !== 1) {
      fail(
        node.path,
        "unsupported-baseline-context",
        "Text baseline currently only propagates along single-child Box chains",
      );
    }
    const child = node.children[0]!;
    const simpleRow =
      node.style.display === "flex" &&
      node.style.flexWrap !== "wrap" &&
      rowDirection(node.style) &&
      !reverseDirection(node.style);
    const childAlign = child.style.alignSelf;
    const parentAlign = node.style.alignItems;
    const alignedAtStart =
      childAlign === "start" ||
      childAlign === "flex-start" ||
      ((childAlign === undefined || childAlign === "auto") &&
        (parentAlign === "start" || parentAlign === "flex-start"));
    const childHeight = child.style.height;
    const stretchedFixedHeight =
      (childAlign === undefined ||
        childAlign === "auto" ||
        childAlign === "stretch") &&
      (parentAlign === undefined || parentAlign === "stretch") &&
      typeof childHeight === "number";
    if (!simpleRow || (!alignedAtStart && !stretchedFixedHeight)) {
      fail(
        node.path,
        "unsupported-baseline-context",
        "Text baseline requires a nowrap row Box with the only child fixed at the top of the cross axis",
      );
    }
    return resolveBaselineLeaf(child);
  };

  const installBaselineMarker = (node: BlockFlexNode): void => {
    if (node.baselineContent !== undefined) return;
    const measureFunction = node.measureFunction;
    if (measureFunction === undefined || node.measure === undefined) {
      fail(
        node.path,
        "unsupported-baseline-context",
        "Baseline alignment requires a text-bearing capability with baseline support",
      );
    }
    const rawWidth = node.style.width;
    const availableWidth = parseLayoutLength(rawWidth, "width", node.path);
    const padding = expandedSpacing(node.style, "padding");
    const measurement = node.measure(
      availableWidth === undefined
        ? { purpose: "baseline" }
        : {
            availableWidth: Math.max(
              0,
              availableWidth - padding.left - padding.right,
            ),
            purpose: "baseline",
          },
    );
    if (measurement?.baseline === undefined) {
      fail(
        node.path,
        "unsupported-baseline-context",
        "Baseline alignment requires a text-bearing capability with baseline support",
      );
    }
    if (measurement.baseline === "unavailable" || hasVerticalOffset(node)) {
      fail(
        node.path,
        "baseline-measurement-unavailable",
        "Baseline alignment requires a single text run, top anchor, and explicit font resource",
      );
    }

    const content = Yoga.Node.create(config);
    content.setFlexShrink(1);
    content.setMeasureFunc(measureFunction);
    const marker = Yoga.Node.create(config);
    marker.setWidth(0);
    marker.setHeight(0);
    marker.setPositionType(PositionType.Relative);
    marker.setPosition(Edge.Top, measurement.baseline);
    // Zero-size relative positioning marker only provides content baseline to Yoga; does not enter semantic layout tree or PPTX.
    marker.setIsReferenceBaseline(true);

    node.yoga.unsetMeasureFunc();
    node.yoga.setFlexDirection(FlexDirection.Row);
    node.yoga.setAlignItems(Align.FlexStart);
    node.yoga.insertChild(content, 0);
    node.yoga.insertChild(marker, 1);
    node.baseline = measurement.baseline + padding.top;
    node.baselineContent = content;
  };

  const prepareTextBaselines = (node: BlockFlexNode): void => {
    const flexRow = node.style.display === "flex" && rowDirection(node.style);
    const participants = baselineParticipants(node);
    if (flexRow && participants.length > 0) {
      if (node.style.flexWrap === "wrap") {
        fail(
          node.path,
          "unsupported-baseline-context",
          "Text baseline currently requires a nowrap row flex container",
        );
      }
      for (const participant of participants) {
        installBaselineMarker(resolveBaselineLeaf(participant));
      }
    }
    for (const child of node.children) prepareTextBaselines(child);
    for (const child of node.escaped) prepareTextBaselines(child);
  };

  const markBaselineMeasurementsDirty = (node: BlockFlexNode): boolean => {
    let changed = false;
    if (node.baselineContent !== undefined) {
      node.baselineContent.markDirty();
      changed = true;
    }
    for (const child of node.children) {
      if (markBaselineMeasurementsDirty(child)) changed = true;
    }
    return changed;
  };

  const baselineOffsetWithin = (node: BlockFlexNode): number => {
    if (node.baseline !== undefined) return node.baseline;
    if (node.children.length === 0) return node.yoga.getComputedHeight();

    // Same as Yoga Baseline.cpp: take baseline or reference child of this line first, else first item.
    const participants = new Set(baselineParticipants(node));
    const baselineChild = node.children.find(
      (child) => child.yoga.isReferenceBaseline() || participants.has(child),
    );
    const child = baselineChild ?? node.children[0];
    if (child === undefined) {
      fail(
        node.path,
        "unsupported-baseline-context",
        "Layout subtree has no propagatable text baseline",
      );
    }
    if (
      node.style.flexWrap === "wrap" &&
      baselineChild !== undefined &&
      baselineChild !== node.children[0]
    ) {
      fail(
        node.path,
        "unsupported-baseline-context",
        "Cannot reliably determine text baseline row in wrapping Box",
      );
    }
    return child.yoga.getComputedTop() + baselineOffsetWithin(child);
  };

  const baselineContentHeight = (node: BlockFlexNode): number | undefined => {
    const participants = baselineParticipants(node);
    if (participants.length === 0) return undefined;
    // Baseline line height is composed from max ascent and max descent, not written back as a fixed height constraint.
    let ascent = 0;
    let descent = 0;
    for (const child of participants) {
      const margin = expandedSpacing(child.style, "margin");
      const contribution = minContentContribution(child, "height");
      const height = Math.max(0, contribution - margin.top - margin.bottom);
      const baseline = baselineOffsetWithin(child);
      ascent = Math.max(ascent, margin.top + baseline);
      descent = Math.max(descent, margin.bottom + height - baseline);
    }
    const nonParticipantsHeight = Math.max(
      0,
      ...node.children
        .filter((child) => !participants.includes(child))
        .map((child) => minContentContribution(child, "height")),
    );
    return Math.max(ascent + descent, nonParticipantsHeight);
  };

  const port: LayoutSolverPort = {
    getComputedSize(node) {
      const internal = asInternal(node);
      return {
        width: internal.yoga.getComputedWidth(),
        height: internal.yoga.getComputedHeight(),
      };
    },
    getAllocatedHeight(node) {
      return asInternal(node).allocatedHeight;
    },
    setAllocatedHeight(node, height) {
      asInternal(node).allocatedHeight = height;
    },
    setContainerSize(node, size) {
      const internal = asInternal(node);
      if (size.width !== undefined) internal.yoga.setWidth(size.width);
      if (size.height !== undefined) internal.yoga.setHeight(size.height);
    },
    measureNaturalSize(node, availableWidth) {
      const internal = asInternal(node);
      internal.yoga.calculateLayout(availableWidth, undefined, Direction.LTR);
      const yogaWidth = internal.yoga.getComputedWidth();
      const yogaHeight = internal.yoga.getComputedHeight();
      if (internal.contentMinimumsEnforced && internal.measure !== undefined) {
        const explicitHeight =
          internal.yoga.getHeight().unit === Unit.Point
            ? internal.yoga.getHeight().value
            : undefined;
        const queryWidth =
          availableWidth ?? (yogaWidth > 0 ? yogaWidth : undefined);
        const measured = internal.measure({
          ...(queryWidth === undefined
            ? {}
            : {
                availableWidth: queryWidth,
                widthMode: availableWidth !== undefined ? "exactly" : "at-most",
              }),
          ...(explicitHeight === undefined
            ? {}
            : { availableHeight: explicitHeight, heightMode: "exactly" }),
        });
        if (measured !== undefined) {
          return {
            width: measured.width ?? yogaWidth,
            height: measured.height ?? yogaHeight,
          };
        }
      }
      return {
        width: yogaWidth,
        height: yogaHeight,
      };
    },
    measureMinContentContribution(node, axis) {
      return minContentContribution(asInternal(node), axis);
    },
    setChildConstraints(node, constraints) {
      const internal = asInternal(node);
      const autoWidth =
        internal.style.width === undefined || internal.style.width === "auto";
      const autoHeight =
        internal.style.height === undefined || internal.style.height === "auto";
      if (constraints.width !== undefined) {
        internal.yoga.setWidth(
          needsCeilFloat32(internal) && autoWidth
            ? ceilFloat32(constraints.width)
            : constraints.width,
        );
      }
      if (constraints.height === "auto") {
        internal.yoga.setHeightAuto();
      } else if (constraints.height !== undefined) {
        internal.yoga.setHeight(
          needsCeilFloat32(internal) && autoHeight
            ? ceilFloat32(constraints.height)
            : constraints.height,
        );
      }
      if (constraints.minWidth !== undefined) {
        internal.yoga.setMinWidth(constraints.minWidth);
      }
      if (constraints.maxWidth !== undefined) {
        internal.yoga.setMaxWidth(constraints.maxWidth);
      }
      if (constraints.minHeight !== undefined) {
        internal.yoga.setMinHeight(constraints.minHeight);
      }
      if (constraints.maxHeight !== undefined) {
        internal.yoga.setMaxHeight(constraints.maxHeight);
      }
    },
    placeChild(node, position) {
      const internal = asInternal(node);
      internal.yoga.setPositionType(PositionType.Absolute);
      internal.yoga.setPosition(Edge.Left, position.x);
      internal.yoga.setPosition(Edge.Top, position.y);
    },
    participatesInParentFlexHeight(node) {
      const internal = asInternal(node);
      const parent = internal.parent;
      if (
        parent === undefined ||
        parent.style.display !== "flex" ||
        internal.style.position === "absolute" ||
        (internal.style.height !== undefined &&
          internal.style.height !== "auto")
      ) {
        return false;
      }
      if (rowDirection(parent.style)) {
        return isCrossStretchedInRowFlex(internal, parent)
          ? "cross-stretch"
          : false;
      }
      const grows =
        (typeof internal.style.flex === "number" && internal.style.flex > 0) ||
        (typeof internal.style.flexGrow === "number" &&
          internal.style.flexGrow > 0);
      return grows ? "main-flex" : false;
    },
    hasDefiniteParentHeight(node) {
      const parent = asInternal(node).parent;
      return parent !== undefined && hasDefiniteNodeHeight(parent);
    },
    setGridTracks(node, tracks) {
      asInternal(node).gridTracks = tracks;
    },
    setGridCellArea(node, area) {
      asInternal(node).relativeGridArea = area;
    },
  };

  const syncContentMinimumNodes = (node: BlockFlexNode): boolean => {
    let changed = false;
    if (
      node.contentMinimumsEnforced &&
      node.measure !== undefined &&
      node.parent?.customHandler === undefined
    ) {
      const candW = node.yoga.getComputedWidth();
      const candH = node.yoga.getComputedHeight();
      const measured = node.measure({
        ...(candW > 0
          ? { availableWidth: candW, widthMode: "exactly" as const }
          : { widthMode: "at-most" as const }),
        ...(candH > 0
          ? { availableHeight: candH, heightMode: "exactly" as const }
          : { heightMode: "at-most" as const }),
      });
      if (
        measured?.width !== undefined &&
        measured.height !== undefined &&
        (Math.abs(measured.width - candW) > 0.01 ||
          Math.abs(measured.height - candH) > 0.01)
      ) {
        const autoWidth =
          node.style.width === undefined || node.style.width === "auto";
        const autoHeight =
          node.style.height === undefined || node.style.height === "auto";
        const nextWidth = autoWidth
          ? ceilFloat32(measured.width)
          : measured.width;
        const nextHeight = autoHeight
          ? ceilFloat32(measured.height)
          : measured.height;
        node.yoga.setWidth(nextWidth);
        node.yoga.setMinWidth(nextWidth);
        const maxW = node.yoga.getMaxWidth();
        if (maxW.unit === Unit.Point && maxW.value < nextWidth) {
          node.yoga.setMaxWidth(undefined);
        }
        node.yoga.setHeight(nextHeight);
        node.yoga.setMinHeight(nextHeight);
        const maxH = node.yoga.getMaxHeight();
        if (maxH.unit === Unit.Point && maxH.value < nextHeight) {
          node.yoga.setMaxHeight(undefined);
        }
        changed = true;
      }
    }
    for (const child of node.children) {
      if (syncContentMinimumNodes(child)) changed = true;
    }
    return changed;
  };

  const resolveCustomContainers = (node: BlockFlexNode): void => {
    node.customHandler?.placeContainer(node.view, port);
    for (const child of node.children) resolveCustomContainers(child);
  };

  const placeEscaped = (
    node: BlockFlexNode,
    containingBox: Rect,
    onCommit: (
      committed: LayoutSolverNode,
      box: Rect,
      meta?: LayoutCommitMetadata,
    ) => void,
  ): void => {
    const container = Yoga.Node.create(config);
    container.setWidth(containingBox.width);
    container.setHeight(containingBox.height);
    container.setPositionType(PositionType.Relative);
    container.insertChild(node.yoga, 0);
    try {
      markBaselineMeasurementsDirty(node);
      for (let pass = 0; pass < 3; pass += 1) {
        container.calculateLayout(
          containingBox.width,
          containingBox.height,
          Direction.LTR,
        );
        resolveCustomContainers(node);
      }
      if (applyAutomaticMinimums(node)) {
        container.calculateLayout(
          containingBox.width,
          containingBox.height,
          Direction.LTR,
        );
        resolveCustomContainers(node);
        container.calculateLayout(
          containingBox.width,
          containingBox.height,
          Direction.LTR,
        );
      }
      if (syncContentMinimumNodes(node)) {
        container.calculateLayout(
          containingBox.width,
          containingBox.height,
          Direction.LTR,
        );
        resolveCustomContainers(node);
        container.calculateLayout(
          containingBox.width,
          containingBox.height,
          Direction.LTR,
        );
      }
      container.calculateLayout(
        containingBox.width,
        containingBox.height,
        Direction.LTR,
      );
      commit(node, { x: containingBox.x, y: containingBox.y }, onCommit);
    } finally {
      container.removeChild(node.yoga);
      container.free();
    }
  };

  const commit = (
    node: BlockFlexNode,
    origin: { readonly x: number; readonly y: number },
    onCommit: (
      committed: LayoutSolverNode,
      box: Rect,
      meta?: LayoutCommitMetadata,
    ) => void,
  ): void => {
    // Keep the solver's precision: Yoga stores 32-bit floats, so restore exact 64-bit numbers when Yoga returns the untouched fround value.
    const preserveDouble = (
      computed: number,
      declared: LayoutLength | undefined,
    ): number =>
      typeof declared === "number" && computed === Math.fround(declared)
        ? declared
        : computed;
    const rawWidth = node.yoga.getComputedWidth();
    const rawHeight = node.yoga.getComputedHeight();
    const box: Rect = {
      x: origin.x + node.yoga.getComputedLeft(),
      y: origin.y + node.yoga.getComputedTop(),
      width: preserveDouble(rawWidth, node.style.width),
      height: preserveDouble(rawHeight, node.style.height),
    };
    const gridArea: Rect | undefined =
      node.relativeGridArea === undefined
        ? undefined
        : {
            x: origin.x + node.relativeGridArea.x,
            y: origin.y + node.relativeGridArea.y,
            width: node.relativeGridArea.width,
            height: node.relativeGridArea.height,
          };
    const meta: LayoutCommitMetadata | undefined =
      node.gridTracks !== undefined || gridArea !== undefined
        ? {
            ...(node.gridTracks === undefined
              ? {}
              : { gridTracks: node.gridTracks }),
            ...(gridArea === undefined ? {} : { gridArea }),
          }
        : undefined;
    onCommit(node.view, box, meta);
    for (const child of node.children) {
      commit(child, { x: box.x, y: box.y }, onCommit);
    }
    for (const child of node.escaped) {
      placeEscaped(child, box, onCommit);
    }
  };

  const freeEscaped = (node: BlockFlexNode): void => {
    for (const child of node.escaped) {
      freeEscaped(child);
      child.yoga.freeRecursive();
    }
    for (const child of node.children) freeEscaped(child);
  };

  const dispose = (): void => {
    if (disposed) return;
    disposed = true;
    if (rootNode !== undefined) {
      freeEscaped(rootNode);
      rootNode.yoga.freeRecursive();
      rootNode = undefined;
    }
    for (const orphan of orphanNodes) {
      freeEscaped(orphan);
      orphan.yoga.freeRecursive();
    }
    orphanNodes.clear();
    config.free();
  };

  return {
    createRoot(spec) {
      const yoga = Yoga.Node.create(config);
      const customHandler = findCustomHandler(spec.style.display);
      try {
        yoga.setWidth(dimensions.width);
        yoga.setHeight(dimensions.height);
        yoga.setPositionType(PositionType.Relative);
        applyBlockFlexStyle(
          yoga,
          spec.style,
          { display: "block" },
          true,
          true,
          customHandler !== undefined,
        );
      } catch (error) {
        yoga.free();
        throw error;
      }
      const childViews: LayoutSolverNode[] = [];
      const view: LayoutSolverNode = {
        path: spec.path,
        style: spec.style,
        isRoot: true,
        isContainer: true,
        children: childViews,
      };
      const root: BlockFlexNode = {
        view,
        yoga,
        path: spec.path,
        style: spec.style,
        isRoot: true,
        isContainer: true,
        propagatesBaseline: true,
        customHandler,
        children: [],
        escaped: [],
      };
      internalNodes.set(view, root);
      rootNode = root;
      return view;
    },

    createNode(spec, parent) {
      const parentInternal = asInternal(parent);
      const yoga = Yoga.Node.create(config);
      const customHandler = spec.isContainer
        ? findCustomHandler(spec.style.display)
        : undefined;
      try {
        applyBlockFlexStyle(
          yoga,
          spec.style,
          parentInternal.style,
          false,
          spec.isContainer,
          customHandler !== undefined,
        );
        if (!spec.isContainer && spec.padding !== undefined) {
          yoga.setPadding(Edge.Top, spec.padding.top);
          yoga.setPadding(Edge.Right, spec.padding.right);
          yoga.setPadding(Edge.Bottom, spec.padding.bottom);
          yoga.setPadding(Edge.Left, spec.padding.left);
        }
        const width = spec.style.width;
        const height = spec.style.height;
        if (width !== undefined) setLength(yoga, "width", width);
        if (height !== undefined) setLength(yoga, "height", height);
        if (
          spec.preservesIntrinsicSize &&
          parentInternal.style.display !== "flex" &&
          parentInternal.customHandler === undefined &&
          (width === undefined || width === "auto") &&
          spec.style.alignSelf === undefined &&
          !(
            spec.style.position === "absolute" &&
            (spec.style.left ?? spec.style.inset) !== undefined &&
            (spec.style.left ?? spec.style.inset) !== "auto" &&
            (spec.style.right ?? spec.style.inset) !== undefined &&
            (spec.style.right ?? spec.style.inset) !== "auto"
          )
        ) {
          yoga.setAlignSelf(Align.FlexStart);
        }
      } catch (error) {
        yoga.free();
        throw error;
      }
      const childViews: LayoutSolverNode[] = [];
      const view: LayoutSolverNode = {
        path: spec.path,
        style: spec.style,
        isRoot: false,
        isContainer: spec.isContainer,
        ...(spec.contentMinimumsEnforced
          ? { contentMinimumsEnforced: true }
          : {}),
        ...(spec.padding === undefined ? {} : { padding: spec.padding }),
        children: childViews,
      };
      const node: BlockFlexNode = {
        view,
        yoga,
        path: spec.path,
        style: spec.style,
        isRoot: false,
        isContainer: spec.isContainer,
        propagatesBaseline: spec.propagatesBaseline ?? false,
        ...(spec.preservesIntrinsicSize
          ? { preservesIntrinsicSize: true }
          : {}),
        ...(spec.contentMinimumsEnforced
          ? { contentMinimumsEnforced: true }
          : {}),
        ...(spec.measure === undefined ? {} : { measure: spec.measure }),
        ...(customHandler === undefined ? {} : { customHandler }),
        parent: parentInternal,
        children: [],
        escaped: [],
      };
      internalNodes.set(view, node);
      orphanNodes.add(node);
      if (spec.measure !== undefined) {
        const measure = spec.measure;
        const measureFunction: MeasureFunction = (
          availWidth,
          widthMode,
          _availHeight,
          heightMode,
        ) => {
          const measured = measure(
            widthMode === MeasureMode.Undefined
              ? {}
              : {
                  availableWidth: availWidth,
                  widthMode:
                    widthMode === MeasureMode.Exactly ? "exactly" : "at-most",
                },
          );
          return {
            width:
              widthMode === MeasureMode.Exactly
                ? availWidth
                : ceilFloat32(measured?.width ?? 0),
            height:
              heightMode === MeasureMode.Exactly
                ? (measured?.height ?? 0)
                : ceilFloat32(measured?.height ?? 0),
          };
        };
        node.measureFunction = measureFunction;
        yoga.setMeasureFunc(measureFunction);
      }
      return view;
    },

    appendChild(parent, child) {
      const parentInternal = asInternal(parent);
      const childInternal = asInternal(child);
      childInternal.parent = parentInternal;
      if (childInternal.style.position === "absolute") {
        const cb = containingBlock(parentInternal);
        if (cb !== parentInternal) {
          orphanNodes.delete(childInternal);
          cb.escaped.push(childInternal);
          return;
        }
      }
      orphanNodes.delete(childInternal);
      if (
        parentInternal.customHandler !== undefined &&
        childInternal.style.position !== "absolute"
      ) {
        childInternal.yoga.setPositionType(PositionType.Absolute);
      }
      parentInternal.yoga.insertChild(
        childInternal.yoga,
        parentInternal.children.length,
      );
      parentInternal.children.push(childInternal);
      (parentInternal.view.children as LayoutSolverNode[]).push(child);
    },

    solve(onCommit) {
      if (rootNode === undefined) {
        throw new Error("Layout solver root has not been initialized");
      }
      const root = rootNode;
      try {
        prepareTextBaselines(root);
        // Fixed-size parent nodes may skip creating a new measure tree; solve initially, then mark measurement leaves dirty and recalculate.
        root.yoga.calculateLayout(
          dimensions.width,
          dimensions.height,
          Direction.LTR,
        );
        for (let pass = 0; pass < 3; pass += 1) {
          resolveCustomContainers(root);
          root.yoga.calculateLayout(
            dimensions.width,
            dimensions.height,
            Direction.LTR,
          );
        }
        if (markBaselineMeasurementsDirty(root)) {
          root.yoga.calculateLayout(
            dimensions.width,
            dimensions.height,
            Direction.LTR,
          );
        }
        if (applyAutomaticMinimums(root)) {
          root.yoga.calculateLayout(
            dimensions.width,
            dimensions.height,
            Direction.LTR,
          );
          resolveCustomContainers(root);
          root.yoga.calculateLayout(
            dimensions.width,
            dimensions.height,
            Direction.LTR,
          );
        }
        if (syncContentMinimumNodes(root)) {
          root.yoga.calculateLayout(
            dimensions.width,
            dimensions.height,
            Direction.LTR,
          );
          resolveCustomContainers(root);
          root.yoga.calculateLayout(
            dimensions.width,
            dimensions.height,
            Direction.LTR,
          );
        }
        commit(root, { x: 0, y: 0 }, onCommit);
      } finally {
        dispose();
      }
    },

    dispose,
  };
}
