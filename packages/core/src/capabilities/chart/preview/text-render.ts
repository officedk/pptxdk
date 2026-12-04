import { chartTextBody } from "#/capabilities/shared/text-service.ts";
import {
  measureParagraphs,
  parseTextContent,
  renderTextOutlinesSvg,
  withPreviewFontBoundary,
  type FontSize,
  type MeasuredTextLayout,
  type Paragraph,
  type ResolvedTextStyle,
  type TextStyle,
} from "#/capabilities/shared/text-service.ts";
import {
  isTextGradient,
  type Rect,
  type ThemeContext,
} from "#/kernel/capability.ts";

export type ChartTextClipAllocator = {
  readonly defs: string[];
  nextClipId(): string;
};

export function createChartClipAllocator(
  slideNumber: number,
  objectId: number,
): ChartTextClipAllocator {
  let seq = 0;
  return {
    defs: [],
    nextClipId() {
      seq += 1;
      return `rp-chart-clip-${slideNumber}-${objectId}-${seq}`;
    },
  };
}

/** Converts a FontSize token into CSS/SVG pixels, falling back to 14px when omitted. */
export function resolveChartFontSizePixels(
  fontSize: FontSize | undefined,
): number {
  if (fontSize === undefined) return 14;
  if (typeof fontSize === "number") return fontSize;
  const parsed = Number.parseFloat(fontSize);
  if (!Number.isFinite(parsed) || parsed <= 0) return 14;
  return fontSize.endsWith("pt") ? (parsed * 4) / 3 : parsed;
}

export function mergeChartTextStyle(
  base: TextStyle | undefined,
  override: TextStyle | undefined,
): TextStyle | undefined {
  if (base === undefined) return override;
  if (override === undefined) return base;
  return { ...base, ...override };
}

export type MeasuredChartText = {
  readonly paragraphs: readonly Paragraph[];
  readonly resolvedStyle: ResolvedTextStyle;
  readonly width: number;
  readonly height: number;
  readonly layout: MeasuredTextLayout;
  readonly rotation?: number | undefined;
};

/** Measures text using the shared text-service without mutating or inventing glyphs. */
export function measureChartText(options: {
  readonly text: string;
  readonly style:
    | (TextStyle & { readonly rotation?: number | undefined })
    | undefined;
  readonly theme: ThemeContext;
  readonly slideNumber: number;
  readonly labelPath: string;
  readonly availableWidth?: number;
  readonly rotationDegrees?: number | undefined;
}): MeasuredChartText {
  const { paragraphs, style: resolvedStyle } = parseTextContent(
    [{ type: "#text", text: options.text }],
    chartTextBody(options.style).textStyle,
    options.theme,
    { slideNumber: options.slideNumber },
    options.labelPath,
  );
  return reflowChartText(
    {
      paragraphs,
      resolvedStyle,
      rotation: options.style?.rotation ?? options.rotationDegrees,
    },
    options.availableWidth,
  );
}

export function reflowChartText(
  text: Pick<MeasuredChartText, "paragraphs" | "resolvedStyle" | "rotation">,
  width?: number,
): MeasuredChartText {
  const layout = withPreviewFontBoundary(() =>
    measureParagraphs(text.paragraphs, width),
  );
  const radians = ((text.rotation ?? 0) * Math.PI) / 180;
  const x = Math.abs(Math.cos(radians)),
    y = Math.abs(Math.sin(radians));
  return {
    rotation: text.rotation,
    paragraphs: text.paragraphs,
    resolvedStyle: text.resolvedStyle,
    width: layout.width * x + layout.height * y,
    height: layout.width * y + layout.height * x,
    layout,
  };
}

/**
 * Renders vector glyph outlines inside `box`, adapting cleanly via optional line wrapping
 * and SVG clipPath bounds without ever emitting overflow errors or synthetic ellipsis glyphs.
 */
export function renderChartTextSvg(options: {
  readonly text: string;
  readonly box: Rect;
  readonly style:
    | (TextStyle & { readonly rotation?: number | undefined })
    | undefined;
  readonly theme: ThemeContext;
  readonly slideNumber: number;
  readonly labelPath: string;
  readonly align?: "left" | "center" | "right";
  readonly verticalAlign?: "top" | "middle" | "bottom";
  readonly wrap?: boolean;
  readonly clipBox?: Rect;
  readonly clipAllocator?: ChartTextClipAllocator;
  readonly rotationDegrees?: -90 | 90;
  readonly measured?: MeasuredChartText;
}): string {
  if (options.text === "") return "";

  const align = options.align ?? options.style?.align ?? "center";
  const verticalAlign =
    options.verticalAlign ?? options.style?.verticalAlign ?? "middle";
  const rotation = options.style?.rotation ?? options.rotationDegrees ?? 0;
  const rawWidth = Math.max(1, options.box.width);
  const rawHeight = Math.max(1, options.box.height);

  let layoutBox: Rect;
  if (Math.abs(rotation) === 90) {
    const cx = options.box.x + options.box.width / 2;
    const cy = options.box.y + options.box.height / 2;
    layoutBox = {
      x: cx - rawHeight / 2,
      y: cy - rawWidth / 2,
      width: rawHeight,
      height: rawWidth,
    };
  } else {
    layoutBox = {
      x: options.box.x,
      y: options.box.y,
      width: rawWidth,
      height: rawHeight,
    };
  }

  const allowWrap = options.wrap ?? false;
  const measured =
    options.measured ??
    measureChartText({
      ...options,
      ...(allowWrap ? { availableWidth: layoutBox.width } : {}),
    });
  const { resolvedStyle, layout } = measured;
  const paragraphs = measured.paragraphs.map((paragraph) => ({
    ...paragraph,
    style: { ...paragraph.style, align },
  }));
  let effectiveLayoutBox = layoutBox;

  if (!allowWrap && layout.width > layoutBox.width) {
    const neededWidth = layout.width + 1;
    const delta = neededWidth - layoutBox.width;
    const shiftedX =
      align === "right"
        ? layoutBox.x - delta
        : align === "center"
          ? layoutBox.x - delta / 2
          : layoutBox.x;
    effectiveLayoutBox = {
      ...layoutBox,
      x: shiftedX,
      width: neededWidth,
    };
  }

  const idPrefix =
    options.clipAllocator !== undefined &&
    (resolvedStyle.textShadow !== undefined ||
      isTextGradient(resolvedStyle.color))
      ? options.clipAllocator.nextClipId()
      : `rp-chart-txt-${options.slideNumber}`;
  let content = withPreviewFontBoundary(() =>
    renderTextOutlinesSvg({
      paragraphs,
      measuredLayout: layout,
      box: effectiveLayoutBox,
      verticalAlign,
      theme: options.theme,
      idPrefix,
      rotate: rotation,
    }),
  );
  if (content === "") return "";
  if (rotation !== 0) {
    const cx = options.box.x + options.box.width / 2;
    const cy = options.box.y + options.box.height / 2;
    content = `<g transform="rotate(${rotation} ${cx} ${cy})">${content}</g>`;
  }

  const clipTarget = options.clipBox ?? options.box;
  const overflowsBounds =
    Math.abs(rotation) !== 90
      ? layout.width > clipTarget.width + 0.5 ||
        layout.height > clipTarget.height + 0.5
      : layout.width > clipTarget.height + 0.5 ||
        layout.height > clipTarget.width + 0.5;

  if (
    overflowsBounds &&
    options.clipAllocator !== undefined &&
    Number.isFinite(clipTarget.x) &&
    Number.isFinite(clipTarget.y) &&
    Number.isFinite(clipTarget.width) &&
    Number.isFinite(clipTarget.height) &&
    clipTarget.width > 1e-6 &&
    clipTarget.height > 1e-6
  ) {
    const clipId = options.clipAllocator.nextClipId();
    options.clipAllocator.defs.push(
      `<clipPath id="${clipId}" clipPathUnits="userSpaceOnUse"><rect x="${clipTarget.x}" y="${clipTarget.y}" width="${clipTarget.width}" height="${clipTarget.height}"/></clipPath>`,
    );
    return `<g clip-path="url(#${clipId})">${content}</g>`;
  }

  return content;
}
