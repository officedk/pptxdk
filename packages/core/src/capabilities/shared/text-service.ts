// @ts-expect-error -- linebreak does not provide types; declare the breakpoint interface used below.
import LineBreakerImplementation from "linebreak";

import {
  formatDateTime,
  type DateTimeFormat,
} from "#/capabilities/shared/date-time.ts";
import {
  fontPresentationContributions,
  requiresFontGlyph,
  requiresVisibleFontGlyph,
  type FontEmbeddingMode,
  type FontEmbeddingUse,
} from "#/capabilities/shared/font/font-embedding.ts";
import {
  findMissingFontGlyphs,
  declaredFontBold,
  declaredFontCoverage,
  hasVariableFontFace,
  inspectFontCandidate,
  isTrueTypeFontEmbeddable,
  openMeasureFontFace,
  matchingDeclaredFontResources,
  shapeFontAdvances,
  shapeFontOutlines,
  unkernedFontAdvances,
  validateFontFaceResource,
  type FontMeasureFace,
  type ShapedOutlineGlyph,
} from "#/capabilities/shared/font/font-engine.ts";
import {
  isHarfBuzzSubsetLoaded,
  prewarmHarfBuzzSubset,
} from "#/capabilities/shared/font/font-subset.ts";
import {
  parseStepDeclarationProps,
  pickMotionProps,
  validateMotionFlag,
  type StepDeclaration,
} from "#/capabilities/shared/motion-api.ts";
import { motionPropKeySet } from "#/capabilities/shared/motion-schemas.ts";
import {
  CapabilityError,
  componentLabel,
  maximumParagraphIndentPx,
  type DeclarationNode,
  isFont,
  isTextGradient,
  paddingStyleKeys,
  resolveFontClassification,
  type LinearGradient,
  type RadialGradient,
  textStyleKeys,
  validateTextStyle,
  type CapabilityFontUsageClaim,
  type CapabilityPresentationContribution,
  type CapabilityResourceClaim,
  type TextFillValue,
  type Font,
  type FontFaceStyle,
  type FontReference,
  type FontSize,
  type LineHeight,
  type Rect,
  type PlaceholderResolutionContext,
  type ResolvedColor,
  type Shadow,
  type TextAlignment,
  type TextMetrics,
  type TextStyle,
  type ThemeContext,
  type UnmeasuredFontIssue,
} from "#/kernel/capability.ts";
import { namedFacePreparation } from "#/kernel/font-environment.ts";
import {
  paragraphIndentToEmu,
  pxToEmu,
  textDecorationAttributes,
  textFillXml,
  textStrokeXml,
  xmlEscape,
} from "#/kernel/pptx-write/xml.ts";
import { finishResolveWork, type ResolveWork } from "#/kernel/resolve-work.ts";
import { referenceDateTimestamp } from "#/kernel/stage-options.ts";
import { themeContextOverride, type ThemeFontSlot } from "#/kernel/theme.ts";

import {
  hasLocalDeclaration,
  localDeclaredKeySet,
  resolvePlaceholderBaseTextStyle,
  resolvePlaceholderLevelTextStyle,
} from "./style-inheritance.ts";
import {
  dateTimeAuthorPropsKeys,
  dateTimeAuthorPropsObjectSchema,
  isInlineRichTextNodeType,
  isInlineTextFieldNodeType,
  paragraphStyleSchema,
  parseBaselineShiftThousandths,
  parseParagraphStyle,
  parseRunStyle,
  parseTextExtent,
  parseTextInsets,
  runStyleSchema,
  spanAuthorPropsKeys,
  textListSchema,
  type ParagraphStyle,
  type RunTextStyle,
  type TextList,
} from "./text-schemas.ts";
import {
  borderAttributes,
  gradientDefSvg,
  resolveGradientSpec,
  resolveShadow,
  resolveTextStroke,
  textShadowXml,
  type ResolvedShadow,
} from "./visual.ts";
export { requiresFontGlyph } from "#/capabilities/shared/font/font-embedding.ts";
export { paragraphStyleSchema, runStyleSchema, textListSchema };
export type {
  FontReference,
  FontSize,
  LineHeight,
  TextAlignment,
  TextStyle,
  TextFillValue,
} from "#/kernel/capability.ts";
export type { ParagraphStyle, RunTextStyle, TextList };

export type TextResourceClaim = CapabilityResourceClaim & {
  readonly kind: "font-face";
  /** Text characters actually emitted for this font style, reused for subsequent font processing. */
  readonly characters: string;
};

export type MissingGlyphIssue = {
  readonly message: string;
  readonly font: {
    readonly family: string;
    readonly weight: number;
    readonly style: "normal" | "italic";
  };
  readonly characters: readonly string[];
};

/** Resolve-stage text facts cached inside capability closures for independent emit and paint. */
export type ResolvedTextBody = {
  readonly paragraphs: readonly Paragraph[];
  readonly style: ResolvedTextStyle | TextStyle;
  readonly verticalAlign: TextStyle["verticalAlign"];
  readonly layout?: TextLayoutRequest;
  readonly destination: TextBodyDestination;
  readonly isPlaceholder?: boolean;
  readonly localBodyDeclared?: ReadonlySet<string>;
  readonly inheritBodyProperties?: boolean;
  readonly text: string;
  readonly paragraphCount: number;
  readonly resourceClaims: readonly TextResourceClaim[];
  readonly fontUses: readonly FontEmbeddingUse[];
  readonly measurement?: { readonly width: number; readonly height: number };
  readonly measuredLayout?: MeasuredTextLayout;
  readonly measurementError?: CapabilityError;
  readonly missingGlyphErrors: readonly MissingGlyphIssue[];
  readonly textMetrics?: TextMetrics;
  readonly fontUsages: readonly CapabilityFontUsageClaim[];
  readonly unmeasuredIssues: {
    readonly missingResourceFonts: readonly UnmeasuredFontIssue[];
    readonly missingGlyphFonts: readonly UnmeasuredFontIssue[];
    readonly referencedFonts: readonly UnmeasuredFontIssue[];
  };
};

export type EmittedTextBody = {
  readonly xml: string;
  readonly presentationContributions: readonly CapabilityPresentationContribution[];
};

export type TextLayoutMeasurement = {
  readonly width: number;
  readonly height: number;
  readonly minContentWidth: number;
  readonly minContentHeight: number;
  readonly baseline?: number | "unavailable";
};

type HostText = { readonly type: "#text"; readonly text: string };
type HostElement = DeclarationNode;
type TextChild = HostText | HostElement;
type RunStyle = {
  readonly fontFamily?: FontReference | undefined;
  readonly eastAsianFontFamily?: FontReference | undefined;
  readonly fontSize?: FontSize | undefined;
  readonly fontWeight?: TextStyle["fontWeight"] | undefined;
  readonly fontStyle?: FontFaceStyle | undefined;
  readonly color?: TextFillValue | ResolvedColor | undefined;
  readonly themeFont?: "major" | "minor" | undefined;
  readonly eastAsianThemeFont?: "major" | "minor" | undefined;
  readonly letterSpacing?: number | undefined;
  readonly textTransform?: TextStyle["textTransform"] | undefined;
  readonly textDecoration?: TextStyle["textDecoration"] | undefined;
  readonly textShadow?: Shadow | "none" | undefined;
  readonly textStroke?: TextStyle["textStroke"];
  readonly lang?: string | undefined;
  readonly baselineShift?: `${number}%` | undefined;
};
export type Run = {
  readonly text: string;
  readonly style: RunStyle;
  readonly localDeclared?: RunStyle;
  readonly field?: {
    readonly id: string;
    readonly type: "slidenum" | DateTimeFormat;
  };
};
export type TextFieldContext = {
  readonly slideNumber: number;
  readonly createId?: () => string;
  readonly referenceDate?: Date | string | undefined;
};

/**
 * Author metadata accepted on paragraphs and inline text declarations.
 *
 * Scoped id validation belongs to the formal build around these nodes; the shared text parser must
 * skip the field while resolving styles instead of reporting it as an unimplemented parameter.
 */
const textAuthorMetadataKeys: ReadonlySet<string> = new Set(
  Object.keys(dateTimeAuthorPropsObjectSchema.pick({ id: true }).shape),
);
const spanAllowedPropKeySet: ReadonlySet<string> = new Set(spanAuthorPropsKeys);
const dateTimeAllowedPropKeySet: ReadonlySet<string> = new Set(
  dateTimeAuthorPropsKeys,
);

export type ResolvedListIndent = {
  readonly marginLeft: number;
  readonly indent: number;
};

export type Paragraph = {
  readonly runs: readonly Run[];
  readonly style: ParagraphStyle;
  readonly localStyle?: ParagraphStyle;
  readonly endStyle: RunStyle;
  readonly localEndStyle?: RunStyle;
  readonly wrap: "normal" | "nowrap";
  readonly resolvedListIndent?: ResolvedListIndent | undefined;
};
type NormalizedFont = {
  readonly family: string;
  readonly weight: number;
  readonly style: FontFaceStyle;
  readonly substitute: boolean;
  readonly embeddable: boolean;
  readonly hasResource: boolean;
  readonly bold: boolean;
  readonly identity: string;
  readonly data?: Uint8Array;
};

type TextLayoutRequest = {
  readonly width: number | "max-content";
  readonly height?: number;
  readonly contentSized?: boolean;
  readonly insets?: {
    readonly top: number;
    readonly right: number;
    readonly bottom: number;
    readonly left: number;
  };
};

type TextBodyDestination = "text-box" | "table-cell";

type MeasureFace = FontMeasureFace;

type MeasurePiece = {
  readonly text: string;
  readonly style: RunStyle;
  readonly start: number;
  readonly end: number;
  readonly face: MeasureFace;
  readonly bold: boolean;
};

/** UTF-16 ranges retain the formal wrapping decision for derived static drawing. */
export type MeasuredLine = {
  readonly start: number;
  readonly end: number;
  readonly width: number;
};

export type MeasuredParagraph = {
  readonly lineCount: number;
  readonly lines: readonly MeasuredLine[];
  readonly text: string;
  readonly pieces: readonly MeasurePiece[];
  readonly width: number;
  readonly lineHeight: number;
  readonly spacingAfter: number;
};

export type MeasuredTextLayout = {
  readonly width: number;
  readonly height: number;
  readonly paragraphs: readonly MeasuredParagraph[];
};

export type ResolvedTextDecoration = "none" | "underline" | "line-through";
export type ResolvedTextTransform = "none" | "uppercase";
export type ResolvedTextAlign = "left" | "center" | "right" | "justify";
export type ResolvedVerticalAlign = "top" | "middle" | "bottom";
export type ResolvedTextWrap = "normal" | "nowrap";
export type ResolvedTextList =
  | {
      readonly type: "bullet";
      readonly character: string;
      readonly level: number;
    }
  | {
      readonly type: "number";
      readonly style: "arabicPeriod";
      readonly startAt: number;
      readonly level: number;
    };
export type ResolvedTextShadow =
  | { readonly kind: "none" }
  | { readonly kind: "shadow"; readonly shadow: ResolvedShadow };

export type PreviewDecoration = {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly color: RunStyle["color"];
  readonly textShadow?: Shadow | "none" | undefined;
  readonly textStroke?: TextStyle["textStroke"];
  readonly glyphStart?: number;
  readonly glyphEnd?: number;
};

export type PreviewGlyph = {
  readonly path: string;
  readonly x: number;
  readonly y: number;
  readonly scale: number;
  readonly color: RunStyle["color"];
  readonly textShadow?: Shadow | "none" | undefined;
  readonly textStroke?: TextStyle["textStroke"];
  readonly advance: number;
  readonly ascent: number;
  readonly descent: number;
  readonly isSpace?: boolean;
  readonly clusterKey?: string;
};

export type PreviewLineOutlines = {
  readonly start: number;
  readonly end: number;
  readonly width: number;
  readonly glyphs: readonly PreviewGlyph[];
  readonly decorations?: readonly PreviewDecoration[];
  readonly ascent: number;
  readonly descent: number;
  readonly advance: number;
  readonly canJustify?: boolean;
};

export type PreviewParagraphOutlines = {
  readonly lines: readonly PreviewLineOutlines[];
  readonly lineHeight: number;
  readonly spacingAfter: number;
  readonly baseDir: "ltr" | "rtl";
};

export type PreviewTextOutlinesLine = {
  readonly start: number;
  readonly end: number;
  readonly baseline: number;
  readonly glyphs: readonly PreviewGlyph[];
  readonly decorations?: readonly PreviewDecoration[];
};

type LineBreakerConstructor = new (text: string) => {
  nextBreak(): { readonly position: number; readonly required: boolean } | null;
};

const LineBreaker = LineBreakerImplementation as LineBreakerConstructor;
const graphemes = new Intl.Segmenter(undefined, { granularity: "grapheme" });

const defaultTextStyle: TextStyle = Object.freeze({
  fontFamily: "minor",
  eastAsianFontFamily: "minor",
  fontSize: 24,
  fontWeight: "normal",
  fontStyle: "normal",
  color: "tx1",
});

function record(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function escapedXml(value: string, field?: string): string {
  try {
    return xmlEscape(value);
  } catch {
    throw new CapabilityError(
      "invalid-xml-character",
      "Text content or font name contains characters not allowed in XML 1.0",
      undefined,
      { field },
    );
  }
}

function isHostText(child: TextChild): child is HostText {
  return child.type === "#text" && "text" in child;
}

function hostChild(value: unknown): value is TextChild {
  if (!record(value) || typeof value["type"] !== "string") return false;
  if (value["type"] === "#text") return typeof value["text"] === "string";
  return (
    value["type"].trim() !== "" &&
    record(value["props"]) &&
    Array.isArray(value["children"])
  );
}

function styleRecord(value: unknown, label: string): Record<string, unknown> {
  if (value === undefined) return {};
  if (!record(value)) {
    throw new CapabilityError("invalid-style", `${label} must be an object`);
  }
  return value;
}

function onlyKnownKeys(
  value: Record<string, unknown>,
  allowed: readonly string[],
  label: string,
): void {
  const unknown = Object.keys(value).find((key) => !allowed.includes(key));
  if (unknown !== undefined) {
    throw new CapabilityError(
      "unknown-style-property",
      `${label} contains unimplemented style ${unknown}`,
    );
  }
}

function positiveLength(value: unknown, label: string): number {
  let pixels: number;
  if (typeof value === "number") pixels = value;
  else if (typeof value === "string") {
    const match = /^(\d+(?:\.\d+)?)(px|pt)$/u.exec(value);
    if (match === null) {
      throw new CapabilityError(
        "invalid-text-length",
        `${label} must be a positive pixel value or px/pt length`,
      );
    }
    const amount = Number(match[1]);
    pixels = match[2] === "pt" ? (amount * 4) / 3 : amount;
  } else {
    throw new CapabilityError(
      "invalid-text-length",
      `${label} must be a positive pixel value or px/pt length`,
    );
  }
  if (!Number.isFinite(pixels) || pixels <= 0) {
    throw new CapabilityError(
      "invalid-text-length",
      `${label} must be greater than 0`,
    );
  }
  return pixels;
}

const lineHeightPercentPattern = /^(\d+(?:\.\d+)?)%$/u;

function isLineHeightPercent(value: unknown): value is `${number}%` {
  return typeof value === "string" && value.endsWith("%");
}

function lineHeightPercentThousandths(value: string): number {
  const match = lineHeightPercentPattern.exec(value);
  if (match === null) {
    throw new CapabilityError(
      "invalid-text-length",
      "lineHeight percentage must be greater than 0% and within DrawingML ST_TextSpacingPercent range (up to 13200%)",
    );
  }
  const pct = Number(match[1]);
  const thousandths = Math.round(pct * 1000);
  if (!Number.isFinite(pct) || thousandths < 1 || thousandths > 13_200_000) {
    throw new CapabilityError(
      "invalid-text-length",
      "lineHeight percentage must be greater than 0% and within DrawingML ST_TextSpacingPercent range (up to 13200%)",
    );
  }
  return thousandths;
}

function lineSpacingXml(value: LineHeight | undefined): string {
  if (value === undefined) return "";
  if (isLineHeightPercent(value)) {
    return `<a:lnSpc><a:spcPct val="${lineHeightPercentThousandths(value)}"/></a:lnSpc>`;
  }
  return `<a:lnSpc><a:spcPts val="${spacingCentipoints(positiveLength(value, "lineHeight"), "lineHeight")}"/></a:lnSpc>`;
}

function centipoints(value: number): number {
  return Math.round(value * 100);
}

function spacingCentipoints(
  pixels: number,
  label: "lineHeight" | "spacingAfter",
): number {
  const value = Math.round(pixels * 75);
  if (value < 0 || value > 158_400) {
    throw new CapabilityError(
      label === "lineHeight"
        ? "invalid-text-length"
        : "invalid-paragraph-spacing",
      `${label} converted value must be within DrawingML range of 0 to 1584pt`,
    );
  }
  return value;
}

function letterSpacingCentipoints(value: number): number {
  const points = Math.round(value * 75);
  if (!Number.isFinite(value) || points < -400_000 || points > 400_000) {
    throw new CapabilityError(
      "invalid-letter-spacing",
      "letterSpacing converted value must be within DrawingML range of -4000 to 4000pt",
    );
  }
  return points;
}

function fontSizePoints(value: FontSize | undefined): number {
  let points: number;
  if (value === undefined) {
    points = positiveLength(defaultTextStyle.fontSize, "fontSize") * 0.75;
  } else if (typeof value === "string" && value.endsWith("pt")) {
    points = Number(value.slice(0, -2));
    if (!Number.isFinite(points) || points <= 0) {
      throw new CapabilityError(
        "invalid-font-size",
        "fontSize must be greater than 0",
      );
    }
  } else {
    points = positiveLength(value, "fontSize") * 0.75;
  }
  const serialized = centipoints(points);
  if (serialized < 100 || serialized > 400_000) {
    throw new CapabilityError(
      "invalid-font-size",
      "fontSize converted value must be within DrawingML range of 1 to 4000pt",
    );
  }
  return serialized / 100;
}

function weightValue(value: TextStyle["fontWeight"]): number {
  if (value === undefined || value === "normal") return 400;
  if (value === "bold") return 700;
  return value;
}

function fontFamilyValue(value: FontReference | undefined): Font {
  if (value === undefined) return { family: "Noto Sans SC" };
  return typeof value === "string" ? { family: value } : value;
}

function normalizedFonts(style: RunStyle): NormalizedFont[] {
  const family = fontFamilyValue(style.fontFamily);
  const weight = weightValue(style.fontWeight);
  const faceStyle = style.fontStyle ?? "normal";
  const faces = family.faces ?? [];
  const resources = matchingDeclaredFontResources(faces, {
    family: family.family,
    weight,
    style: faceStyle,
  });
  if (resources.length === 0) {
    return [
      {
        family: family.family,
        weight,
        style: faceStyle,
        substitute: family.substitute ?? false,
        embeddable: family.embeddable ?? true,
        hasResource: false,
        identity: "missing",
        bold: weight >= 600,
      },
    ];
  }
  return resources.map((resource) => {
    const substitute = resource.substitute ?? family.substitute ?? false;
    const embeddable =
      (family.embeddable ?? true) && (resource.embeddable ?? true);
    return {
      family: family.family,
      weight,
      style: faceStyle,
      substitute,
      embeddable,
      hasResource: true,
      identity: resource.sha256,
      bold: substitute ? weight >= 600 : resource.bold,
      data: resource.bytes,
    };
  });
}

function isEastAsianCodePoint(cp: number): boolean {
  return (
    (cp >= 0x2e80 && cp <= 0x2eff) ||
    (cp >= 0x2f00 && cp <= 0x2fdf) ||
    (cp >= 0x2ff0 && cp <= 0x303f) ||
    (cp >= 0x3040 && cp <= 0x30ff) ||
    (cp >= 0x3100 && cp <= 0x312f) ||
    (cp >= 0x3130 && cp <= 0x318f) ||
    (cp >= 0x31a0 && cp <= 0x31bf) ||
    (cp >= 0x31f0 && cp <= 0x31ff) ||
    (cp >= 0x3200 && cp <= 0x33ff) ||
    (cp >= 0x3400 && cp <= 0x4dbf) ||
    (cp >= 0x4e00 && cp <= 0x9fff) ||
    (cp >= 0x1100 && cp <= 0x11ff) ||
    (cp >= 0xa960 && cp <= 0xa97f) ||
    (cp >= 0xac00 && cp <= 0xd7ff) ||
    (cp >= 0xf900 && cp <= 0xfaff) ||
    (cp >= 0xfe10 && cp <= 0xfe1f) ||
    (cp >= 0xfe30 && cp <= 0xfe6f) ||
    (cp >= 0xff01 && cp <= 0xff60) ||
    (cp >= 0xff61 && cp <= 0xffdf) ||
    (cp >= 0xffe0 && cp <= 0xffe6) ||
    (cp >= 0x1b000 && cp <= 0x1b16f) ||
    (cp >= 0x20000 && cp <= 0x323af)
  );
}

/**
 * East Asian ambiguous punctuation and symbols (UAX #11 subset) routed to the East Asian
 * font slot under `zh*`/`ja*`/`ko*` `lang` or adjacent East Asian context when covered by
 * the EA face. Excludes Greek, Cyrillic, ASCII, `U+2013` (`–`), `U+00B7` (`·`), and `U+00B0` (`°`).
 */
function isAmbiguousEastAsianCodePoint(cp: number): boolean {
  return (
    cp === 0x00a1 ||
    cp === 0x00a4 ||
    (cp >= 0x00a7 && cp <= 0x00a8) ||
    cp === 0x00aa ||
    (cp >= 0x00ad && cp <= 0x00ae) ||
    (cp >= 0x00b1 && cp <= 0x00b4) ||
    cp === 0x00b6 ||
    (cp >= 0x00b8 && cp <= 0x00ba) ||
    (cp >= 0x00bc && cp <= 0x00bf) ||
    cp === 0x00d7 ||
    cp === 0x00f7 ||
    (cp >= 0x2014 && cp <= 0x2016) ||
    (cp >= 0x2018 && cp <= 0x201f) ||
    (cp >= 0x2020 && cp <= 0x2021) ||
    (cp >= 0x2025 && cp <= 0x2026) ||
    cp === 0x2030 ||
    (cp >= 0x2032 && cp <= 0x2033) ||
    cp === 0x2035 ||
    cp === 0x203b ||
    cp === 0x2103 ||
    cp === 0x2105 ||
    cp === 0x2109 ||
    cp === 0x2116 ||
    cp === 0x2121 ||
    cp === 0x212b ||
    (cp >= 0x2160 && cp <= 0x216b) ||
    (cp >= 0x2170 && cp <= 0x2179) ||
    (cp >= 0x2190 && cp <= 0x2199) ||
    (cp >= 0x21b8 && cp <= 0x21b9) ||
    cp === 0x21d2 ||
    cp === 0x21d4 ||
    cp === 0x21e7 ||
    cp === 0x2200 ||
    (cp >= 0x2202 && cp <= 0x2203) ||
    (cp >= 0x2207 && cp <= 0x2208) ||
    cp === 0x220b ||
    cp === 0x220f ||
    cp === 0x2211 ||
    cp === 0x2215 ||
    cp === 0x221a ||
    (cp >= 0x221d && cp <= 0x2220) ||
    cp === 0x2223 ||
    cp === 0x2225 ||
    (cp >= 0x2227 && cp <= 0x222c) ||
    cp === 0x222e ||
    (cp >= 0x2234 && cp <= 0x2237) ||
    (cp >= 0x223c && cp <= 0x223d) ||
    cp === 0x2248 ||
    cp === 0x224c ||
    cp === 0x2252 ||
    (cp >= 0x2260 && cp <= 0x2261) ||
    (cp >= 0x2264 && cp <= 0x2267) ||
    (cp >= 0x226a && cp <= 0x226b) ||
    (cp >= 0x226e && cp <= 0x226f) ||
    (cp >= 0x2282 && cp <= 0x2283) ||
    (cp >= 0x2286 && cp <= 0x2287) ||
    cp === 0x2295 ||
    cp === 0x2299 ||
    cp === 0x22a5 ||
    cp === 0x22bf ||
    cp === 0x2312 ||
    (cp >= 0x2460 && cp <= 0x24e9) ||
    (cp >= 0x24eb && cp <= 0x24ff) ||
    (cp >= 0x2500 && cp <= 0x2573) ||
    (cp >= 0x2580 && cp <= 0x2595) ||
    (cp >= 0x25a0 && cp <= 0x25a1) ||
    (cp >= 0x25a3 && cp <= 0x25a9) ||
    (cp >= 0x25b2 && cp <= 0x25b3) ||
    (cp >= 0x25b6 && cp <= 0x25b7) ||
    (cp >= 0x25bc && cp <= 0x25bd) ||
    (cp >= 0x25c0 && cp <= 0x25c1) ||
    (cp >= 0x25c6 && cp <= 0x25c8) ||
    cp === 0x25cb ||
    (cp >= 0x25ce && cp <= 0x25d1) ||
    (cp >= 0x25e2 && cp <= 0x25e5) ||
    cp === 0x25ef ||
    (cp >= 0x2605 && cp <= 0x2606) ||
    cp === 0x2609 ||
    (cp >= 0x260e && cp <= 0x260f) ||
    cp === 0x261c ||
    cp === 0x261e ||
    cp === 0x2640 ||
    cp === 0x2642 ||
    (cp >= 0x2660 && cp <= 0x2661) ||
    (cp >= 0x2663 && cp <= 0x2665) ||
    (cp >= 0x2667 && cp <= 0x266a) ||
    (cp >= 0x266c && cp <= 0x266d) ||
    cp === 0x266f ||
    (cp >= 0x2776 && cp <= 0x277f)
  );
}

const eastAsianLangPattern = /^(?:zh|ja|ko)(?:$|-)/iu;

function isNeutralScriptChar(ch: string, cp: number): boolean {
  return (
    cp !== 0x3000 &&
    /^[\p{White_Space}\p{Cc}\p{Default_Ignorable_Code_Point}]$/u.test(ch)
  );
}

function sameFontReference(
  left: FontReference | undefined,
  right: FontReference | undefined,
): boolean {
  if (left === right) return true;
  if (left === undefined || right === undefined) return false;
  if (typeof left === "string" && typeof right === "string") {
    return left === right;
  }
  return false;
}

function effectiveEastAsianRunStyle(style: RunStyle): RunStyle {
  if (
    style.eastAsianFontFamily === undefined ||
    sameFontReference(style.eastAsianFontFamily, style.fontFamily)
  ) {
    return style;
  }
  return {
    ...style,
    fontFamily: style.eastAsianFontFamily,
    themeFont: style.eastAsianThemeFont,
  };
}

function createEastAsianCoverageChecker(
  style: RunStyle,
): ((cp: number) => boolean) | undefined {
  if (style.eastAsianFontFamily === undefined) return undefined;
  const family = fontFamilyValue(style.eastAsianFontFamily);
  return declaredFontCoverage(family.faces ?? [], {
    family: family.family,
    weight: weightValue(style.fontWeight),
    style: style.fontStyle ?? "normal",
  });
}

type ScriptSegment = {
  readonly script: "latin" | "ea";
  readonly text: string;
  readonly style: RunStyle;
};

/**
 * Segments all runs of a single paragraph into effective Latin / East Asian script segments.
 *
 * Uses paragraph-wide strong-script context so ambiguous East Asian punctuation in undeclared-`lang`
 * runs and boundary neutral whitespace between East Asian and Latin/digit runs match native DrawingML
 * slot selection across measurement, preview, FontUsage, and font subsetting.
 */
function splitParagraphRunsForEffectiveScripts(
  runs: readonly { readonly text: string; readonly style: RunStyle }[],
): readonly (readonly ScriptSegment[])[] {
  return finishResolveWork(segmentParagraph(runs));
}

function* prepareNamedFace(
  theme: ThemeContext,
  style: RunStyle,
): ResolveWork<void> {
  const prepare = namedFacePreparation(theme, style.fontFamily);
  if (prepare) {
    yield* prepare(
      weightValue(style.fontWeight),
      style.fontStyle ?? "normal",
      inspectFontCandidate,
    );
  }
}

function* segmentParagraph(
  runs: readonly { readonly text: string; readonly style: RunStyle }[],
  theme?: ThemeContext,
): ResolveWork<readonly (readonly ScriptSegment[])[]> {
  const runMeta = runs.map((run) => {
    const eaStyle = effectiveEastAsianRunStyle(run.style);
    const hasDistinctEa = eaStyle !== run.style;
    return {
      run,
      eaStyle,
      hasDistinctEa,
      coverageChecked: false,
      coversEa: undefined as ReturnType<typeof createEastAsianCoverageChecker>,
    };
  });

  type CharEntry = {
    readonly runIndex: number;
    readonly ch: string;
    readonly cp: number;
    readonly isNeutral: boolean;
    readonly definiteScript: "latin" | "ea" | undefined;
    resolvedScript: "latin" | "ea" | undefined;
  };

  const chars: CharEntry[] = [];
  for (let runIndex = 0; runIndex < runMeta.length; runIndex += 1) {
    const { run } = runMeta[runIndex]!;
    for (const ch of run.text) {
      const cp = ch.codePointAt(0);
      if (cp === undefined) continue;
      const isNeutral = isNeutralScriptChar(ch, cp);
      const definiteScript: "latin" | "ea" | undefined = isNeutral
        ? undefined
        : isEastAsianCodePoint(cp)
          ? "ea"
          : isAmbiguousEastAsianCodePoint(cp)
            ? undefined
            : "latin";
      chars.push({
        runIndex,
        ch,
        cp,
        isNeutral,
        definiteScript,
        resolvedScript: definiteScript,
      });
    }
  }

  const n = chars.length;
  const prevStrong: ("latin" | "ea" | undefined)[] = Array.from({
    length: n,
  });
  let lastStrong: "latin" | "ea" | undefined;
  for (let i = 0; i < n; i += 1) {
    prevStrong[i] = lastStrong;
    const def = chars[i]!.definiteScript;
    if (def !== undefined) lastStrong = def;
  }
  const nextStrong: ("latin" | "ea" | undefined)[] = Array.from({
    length: n,
  });
  let upcomingStrong: "latin" | "ea" | undefined;
  for (let i = n - 1; i >= 0; i -= 1) {
    nextStrong[i] = upcomingStrong;
    const def = chars[i]!.definiteScript;
    if (def !== undefined) upcomingStrong = def;
  }

  // Resolve ambiguous characters and respect runs without an independent EA font slot.
  for (let i = 0; i < n; i += 1) {
    const entry = chars[i]!;
    if (entry.isNeutral) continue;
    const meta = runMeta[entry.runIndex]!;
    if (!meta.hasDistinctEa) {
      entry.resolvedScript = "latin";
      continue;
    }
    if (entry.definiteScript !== undefined) {
      entry.resolvedScript = entry.definiteScript;
      continue;
    }
    const lang = meta.run.style.lang;
    let candidate: "latin" | "ea";
    if (lang !== undefined) {
      candidate = eastAsianLangPattern.test(lang) ? "ea" : "latin";
    } else {
      candidate =
        prevStrong[i] === "ea" || nextStrong[i] === "ea" ? "ea" : "latin";
    }
    if (candidate === "ea" && !meta.coverageChecked) {
      if (theme) yield* prepareNamedFace(theme, meta.eaStyle);
      meta.coversEa = createEastAsianCoverageChecker(meta.run.style);
      meta.coverageChecked = true;
    }
    if (candidate === "ea" && meta.coversEa !== undefined) {
      entry.resolvedScript = meta.coversEa(entry.cp) ? "ea" : "latin";
    } else {
      entry.resolvedScript = candidate;
    }
  }

  // Resolve neutral whitespace using nearest resolved non-neutral neighbors in the paragraph.
  const prevResolved: ("latin" | "ea" | undefined)[] = Array.from({
    length: n,
  });
  let lastResolved: "latin" | "ea" | undefined;
  for (let i = 0; i < n; i += 1) {
    prevResolved[i] = lastResolved;
    if (!chars[i]!.isNeutral) {
      lastResolved = chars[i]!.resolvedScript;
    }
  }
  const nextResolved: ("latin" | "ea" | undefined)[] = Array.from({
    length: n,
  });
  let upcomingResolved: "latin" | "ea" | undefined;
  for (let i = n - 1; i >= 0; i -= 1) {
    nextResolved[i] = upcomingResolved;
    if (!chars[i]!.isNeutral) {
      upcomingResolved = chars[i]!.resolvedScript;
    }
  }
  for (let i = 0; i < n; i += 1) {
    const entry = chars[i]!;
    if (!entry.isNeutral) continue;
    const prev = prevResolved[i];
    const next = nextResolved[i];
    if (prev === "latin" || next === "latin") {
      entry.resolvedScript = "latin";
    } else if (prev === "ea" || next === "ea") {
      entry.resolvedScript = "ea";
    } else {
      entry.resolvedScript = "latin";
    }
  }

  const perRun: ScriptSegment[][] = runMeta.map(() => []);
  let charPos = 0;
  for (let runIndex = 0; runIndex < runMeta.length; runIndex += 1) {
    const { run, eaStyle, hasDistinctEa } = runMeta[runIndex]!;
    if (run.text === "" || !hasDistinctEa) {
      perRun[runIndex]!.push({
        script: "latin",
        text: run.text,
        style: run.style,
      });
      while (charPos < n && chars[charPos]!.runIndex === runIndex) {
        charPos += 1;
      }
      continue;
    }
    let activeScript: "latin" | "ea" | undefined;
    let buffer = "";
    while (charPos < n && chars[charPos]!.runIndex === runIndex) {
      const entry = chars[charPos]!;
      const script = entry.resolvedScript ?? "latin";
      if (activeScript === undefined) {
        activeScript = script;
        buffer = entry.ch;
      } else if (script === activeScript) {
        buffer += entry.ch;
      } else {
        perRun[runIndex]!.push({
          script: activeScript,
          text: buffer,
          style: activeScript === "ea" ? eaStyle : run.style,
        });
        activeScript = script;
        buffer = entry.ch;
      }
      charPos += 1;
    }
    if (activeScript !== undefined && buffer !== "") {
      perRun[runIndex]!.push({
        script: activeScript,
        text: buffer,
        style: activeScript === "ea" ? eaStyle : run.style,
      });
    }
  }
  return perRun;
}

function splitRunForEffectiveScripts(
  text: string,
  style: RunStyle,
): readonly ScriptSegment[] {
  return splitParagraphRunsForEffectiveScripts([{ text, style }])[0]!;
}

function resolveRunEastAsianFont(
  theme: ThemeContext,
  mainSlot: ThemeFontSlot | undefined,
  explicit: FontReference | undefined,
) {
  if (explicit !== undefined) return theme.resolveEastAsianFont(explicit);
  const slot = mainSlot ?? "minor";
  const eaKey = slot === "major" ? "majorEastAsian" : "minorEastAsian";
  if (
    themeContextOverride(theme)?.fonts?.[eaKey] !== undefined ||
    theme.theme.fonts[eaKey] !== undefined
  ) {
    return theme.resolveEastAsianFont(slot);
  }
  // With no independent East Asian slot, both scripts inherit the run's main face.
  return undefined;
}

function validateRunStyle(style: RunStyle): RunStyle {
  const {
    themeFont: _themeFont,
    eastAsianThemeFont: _eastAsianThemeFont,
    color,
    baselineShift,
    ...rest
  } = style;
  validateTextStyle({
    ...rest,
    ...(color !== undefined && !isResolvedColor(color) ? { color } : {}),
  });
  if (
    baselineShift !== undefined &&
    parseBaselineShiftThousandths(baselineShift) === undefined
  ) {
    throw new CapabilityError(
      "invalid-baseline-shift",
      "baselineShift must be a non-zero finite percentage string within DrawingML ST_Percentage range",
      undefined,
      { field: "style.baselineShift" },
    );
  }
  return style;
}

function mergeRunStyle(
  parent: RunStyle,
  child: RunStyle,
  theme: ThemeContext,
): RunStyle {
  const declared: Record<string, unknown> = Object.fromEntries(
    Object.entries(child).filter(([, value]) => value !== undefined),
  );
  if (child.fontFamily !== undefined) {
    const font = theme.resolveFont(child.fontFamily);
    declared["fontFamily"] = font.font ?? font.family;
    if (child.themeFont === undefined && font.themeFont === undefined) {
      delete declared["themeFont"];
    } else {
      declared["themeFont"] = child.themeFont ?? font.themeFont;
    }
  }
  if (child.eastAsianFontFamily !== undefined) {
    const eaFont = theme.resolveEastAsianFont(child.eastAsianFontFamily);
    declared["eastAsianFontFamily"] = eaFont.font ?? eaFont.family;
    if (
      child.eastAsianThemeFont === undefined &&
      eaFont.themeFont === undefined
    ) {
      delete declared["eastAsianThemeFont"];
    } else {
      declared["eastAsianThemeFont"] =
        child.eastAsianThemeFont ?? eaFont.themeFont;
    }
  }
  if (child.color !== undefined && !isResolvedColor(child.color)) {
    declared["color"] = resolveRunColor(theme, child.color);
  }
  if (child.lang !== undefined) {
    declared["lang"] = child.lang;
  }
  // Undeclared fields in P and Span are undefined and cannot overwrite inherited parent styles.
  const merged = { ...parent, ...declared } as RunStyle;
  if (child.textShadow === "none")
    delete (merged as { textShadow?: Shadow | "none" }).textShadow;
  if (child.fontFamily !== undefined && declared["themeFont"] === undefined) {
    delete (merged as { themeFont?: "major" | "minor" }).themeFont;
  }
  if (
    child.eastAsianFontFamily !== undefined &&
    declared["eastAsianThemeFont"] === undefined
  ) {
    delete (merged as { eastAsianThemeFont?: "major" | "minor" })
      .eastAsianThemeFont;
  }
  return validateRunStyle(merged);
}

function isResolvedColor(value: unknown): value is ResolvedColor {
  return record(value) && typeof value["hex"] === "string";
}

function runBold(style: RunStyle): boolean {
  const family = fontFamilyValue(style.fontFamily);
  const weight = weightValue(style.fontWeight);
  return family.substitute
    ? weight >= 600
    : declaredFontBold(family.faces ?? [], {
        family: family.family,
        weight,
        style: style.fontStyle ?? "normal",
      });
}

export type ResolvedTextStyle = TextStyle & {
  readonly themeFont?: "major" | "minor";
  readonly eastAsianThemeFont?: "major" | "minor";
};

function mergeLocalRunDeclared(
  parent: RunStyle,
  child: Readonly<Record<string, unknown>>,
  theme: ThemeContext,
): RunStyle {
  const declared: Record<string, unknown> = { ...parent };
  for (const [key, value] of Object.entries(child)) {
    if (!Object.hasOwn(child, key) || value === undefined) continue;
    declared[key] = value;
  }
  if (hasLocalDeclaration(child, "fontFamily")) {
    const resolved = theme.resolveFont(child["fontFamily"] as FontReference);
    declared["fontFamily"] = resolved.font ?? resolved.family;
    if (resolved.themeFont === undefined) delete declared["themeFont"];
    else declared["themeFont"] = resolved.themeFont;
  }
  if (hasLocalDeclaration(child, "eastAsianFontFamily")) {
    const resolvedEa = theme.resolveEastAsianFont(
      child["eastAsianFontFamily"] as FontReference,
    );
    declared["eastAsianFontFamily"] = resolvedEa.font ?? resolvedEa.family;
    if (resolvedEa.themeFont === undefined) {
      delete declared["eastAsianThemeFont"];
    } else {
      declared["eastAsianThemeFont"] = resolvedEa.themeFont;
    }
  }
  if (hasLocalDeclaration(child, "color") && !isResolvedColor(child["color"])) {
    declared["color"] = resolveRunColor(theme, child["color"] as TextFillValue);
  }
  return declared;
}

function resolveRunStyleFromRecord(
  style: Readonly<Record<string, unknown>>,
  theme: ThemeContext,
): RunStyle {
  const font = theme.resolveFont(
    (style["fontFamily"] as FontReference | undefined) ??
      defaultTextStyle.fontFamily!,
  );
  const eaFont = resolveRunEastAsianFont(
    theme,
    font.themeFont,
    style["eastAsianFontFamily"] as FontReference | undefined,
  );
  const rawColor = style["color"] as TextFillValue | ResolvedColor | undefined;
  const color =
    rawColor === undefined
      ? resolveRunColor(theme, defaultTextStyle.color!)
      : isResolvedColor(rawColor)
        ? rawColor
        : resolveRunColor(theme, rawColor);
  const resolved: RunStyle = {
    fontFamily: font.font ?? font.family,
    ...(eaFont !== undefined
      ? {
          eastAsianFontFamily: eaFont.font ?? eaFont.family,
          ...(eaFont.themeFont === undefined
            ? {}
            : { eastAsianThemeFont: eaFont.themeFont }),
        }
      : {}),
    fontSize:
      (style["fontSize"] as FontSize | undefined) ?? defaultTextStyle.fontSize,
    fontWeight:
      (style["fontWeight"] as TextStyle["fontWeight"] | undefined) ??
      defaultTextStyle.fontWeight,
    fontStyle:
      (style["fontStyle"] as FontFaceStyle | undefined) ??
      defaultTextStyle.fontStyle,
    color,
    ...(font.themeFont === undefined ? {} : { themeFont: font.themeFont }),
    ...(style["letterSpacing"] === undefined
      ? {}
      : { letterSpacing: style["letterSpacing"] as number }),
    ...(style["textTransform"] === undefined
      ? {}
      : {
          textTransform: style["textTransform"] as TextStyle["textTransform"],
        }),
    ...(style["textDecoration"] === undefined
      ? {}
      : {
          textDecoration: style[
            "textDecoration"
          ] as TextStyle["textDecoration"],
        }),
    textStroke: style["textStroke"] as TextStyle["textStroke"],
    ...(style["textShadow"] === undefined || style["textShadow"] === "none"
      ? {}
      : { textShadow: style["textShadow"] as Shadow }),
    ...(style["lang"] === undefined ? {} : { lang: style["lang"] as string }),
  };
  return validateRunStyle(resolved);
}

function readPlaceholderTextStyle(
  value: unknown,
  label: string,
  placeholder: PlaceholderResolutionContext,
): {
  readonly style: ResolvedTextStyle;
  readonly localDeclaredStyle: Record<string, unknown>;
} {
  const props = styleRecord(value, label);
  onlyKnownKeys(props, [...textStyleKeys], label);
  const localDeclaredStyle: Record<string, unknown> = {};
  for (const key of textStyleKeys) {
    if (hasLocalDeclaration(props, key)) {
      localDeclaredStyle[key] = props[key];
    }
  }
  const effectiveBase = resolvePlaceholderBaseTextStyle(
    placeholder,
    localDeclaredStyle,
  );
  const masterTheme = placeholder.masterTheme;
  const merged = {
    ...defaultTextStyle,
    ...effectiveBase,
  } as TextStyle;
  const font = masterTheme.resolveFont(
    merged.fontFamily ?? defaultTextStyle.fontFamily!,
  );
  const eaFont = resolveRunEastAsianFont(
    masterTheme,
    font.themeFont,
    effectiveBase["eastAsianFontFamily"] as FontReference | undefined,
  );
  if (merged.color !== undefined && !isResolvedColor(merged.color)) {
    resolveRunColor(masterTheme, merged.color);
  }
  validateTextStyle(
    {
      ...merged,
      fontFamily: font.font ?? font.family,
      ...(eaFont !== undefined
        ? { eastAsianFontFamily: eaFont.font ?? eaFont.family }
        : { eastAsianFontFamily: undefined }),
      ...(isResolvedColor(merged.color) ? { color: undefined } : {}),
    },
    masterTheme,
  );
  const result: ResolvedTextStyle = {
    ...merged,
    fontFamily: font.font ?? font.family,
    ...(eaFont !== undefined
      ? {
          eastAsianFontFamily: eaFont.font ?? eaFont.family,
          ...(eaFont.themeFont === undefined
            ? {}
            : { eastAsianThemeFont: eaFont.themeFont }),
        }
      : { eastAsianFontFamily: undefined }),
    ...(font.themeFont === undefined ? {} : { themeFont: font.themeFont }),
  };
  if (result.textShadow === "none") {
    delete (result as { textShadow?: Shadow | "none" }).textShadow;
  }
  return { style: result, localDeclaredStyle };
}

function readTextStyle(
  value: unknown,
  label: string,
  theme: ThemeContext,
  preserveShadowReset = false,
): ResolvedTextStyle {
  const props = styleRecord(value, label);
  onlyKnownKeys(props, [...textStyleKeys], label);
  const rawCombined: Record<string, unknown> = {
    ...theme.textStyle,
    ...props,
  };
  const style = {
    ...defaultTextStyle,
    ...theme.textStyle,
    ...props,
  } as TextStyle;
  const font = theme.resolveFont(
    style.fontFamily ?? defaultTextStyle.fontFamily!,
  );
  const eaFont = resolveRunEastAsianFont(
    theme,
    font.themeFont,
    rawCombined["eastAsianFontFamily"] as FontReference | undefined,
  );
  if (style.color !== undefined && !isResolvedColor(style.color)) {
    resolveRunColor(theme, style.color);
  }
  validateTextStyle(
    {
      ...style,
      fontFamily: font.font ?? font.family,
      ...(eaFont !== undefined
        ? { eastAsianFontFamily: eaFont.font ?? eaFont.family }
        : { eastAsianFontFamily: undefined }),
      ...(isResolvedColor(style.color) ? { color: undefined } : {}),
    },
    theme,
  );
  const result: ResolvedTextStyle = {
    ...style,
    fontFamily: font.font ?? font.family,
    ...(eaFont !== undefined
      ? {
          eastAsianFontFamily: eaFont.font ?? eaFont.family,
          ...(eaFont.themeFont === undefined
            ? {}
            : { eastAsianThemeFont: eaFont.themeFont }),
        }
      : { eastAsianFontFamily: undefined }),
    ...(font.themeFont === undefined ? {} : { themeFont: font.themeFont }),
  };
  if (!preserveShadowReset && result.textShadow === "none") {
    delete (result as { textShadow?: Shadow | "none" }).textShadow;
  }
  return result;
}

function collectRuns(
  children: readonly unknown[],
  style: RunStyle,
  runs: Run[],
  theme: ThemeContext,
  fields: TextFieldContext,
  parentPath: string,
  localDeclared?: RunStyle,
  firstIndex = 0,
): void {
  for (const [index, child] of children.entries()) {
    if (!hostChild(child)) {
      throw new CapabilityError(
        "invalid-text-child",
        "Text content tree contains invalid nodes",
      );
    }
    if (isHostText(child)) {
      if (child.text !== "") {
        runs.push({
          text: child.text,
          style,
          ...(localDeclared === undefined ? {} : { localDeclared }),
        });
      }
      continue;
    }
    if (!isInlineRichTextNodeType(child.type)) {
      throw new CapabilityError(
        "unsupported-text-child",
        `${child.type} cannot be used as text paragraph or run`,
      );
    }
    const label = componentLabel(child, firstIndex + index);
    const path = parentPath === "" ? label : `${parentPath}/${label}`;
    const allowedInlineKeys =
      child.type === "date-time"
        ? dateTimeAllowedPropKeySet
        : spanAllowedPropKeySet;
    const unknown = Object.keys(child.props).find(
      (key) => !allowedInlineKeys.has(key),
    );
    if (unknown !== undefined) {
      throw new CapabilityError(
        "unknown-parameter",
        `Span contains unimplemented parameter ${unknown}`,
        path,
        { prop: unknown, field: unknown },
      );
    }
    const parsedSpanStyle = parseRunStyle(child.props["style"], path, theme);
    let spanStyle: RunStyle = parsedSpanStyle;
    if (child.type === "sup" || child.type === "sub") {
      const defaultShift: `${number}%` = child.type === "sup" ? "30%" : "-25%";
      const expectedMilli = child.type === "sup" ? 30_000 : -25_000;
      const tagLabel = child.type === "sup" ? "Sup" : "Sub";
      if (parsedSpanStyle.baselineShift !== undefined) {
        const declaredMilli = parseBaselineShiftThousandths(
          parsedSpanStyle.baselineShift,
        );
        if (declaredMilli !== expectedMilli) {
          throw new CapabilityError(
            "conflicting-baseline-shift",
            `${tagLabel} cannot declare conflicting baselineShift ${parsedSpanStyle.baselineShift}`,
            undefined,
            { field: "style.baselineShift" },
          );
        }
      }
      if (style.baselineShift !== undefined) {
        const parentMilli = parseBaselineShiftThousandths(style.baselineShift);
        if (parentMilli !== expectedMilli) {
          throw new CapabilityError(
            "conflicting-baseline-shift",
            `${tagLabel} cannot be nested inside conflicting baselineShift ${style.baselineShift}`,
            undefined,
            { field: "style.baselineShift" },
          );
        }
      }
      spanStyle = { ...parsedSpanStyle, baselineShift: defaultShift };
    } else if (
      parsedSpanStyle.baselineShift !== undefined &&
      style.baselineShift !== undefined
    ) {
      const childMilli = parseBaselineShiftThousandths(
        parsedSpanStyle.baselineShift,
      );
      const parentMilli = parseBaselineShiftThousandths(style.baselineShift);
      if (childMilli !== parentMilli) {
        throw new CapabilityError(
          "conflicting-baseline-shift",
          `Nested baselineShift ${parsedSpanStyle.baselineShift} conflicts with inherited ${style.baselineShift}`,
          undefined,
          { field: "style.baselineShift" },
        );
      }
    }
    const nextStyle = mergeRunStyle(style, spanStyle, theme);
    const nextLocalDeclared =
      localDeclared === undefined
        ? undefined
        : mergeLocalRunDeclared(localDeclared, spanStyle, theme);
    if (isInlineTextFieldNodeType(child.type)) {
      const isDateTime = child.type === "date-time";
      if (child.children.length > 0) {
        throw new CapabilityError(
          isDateTime ? "invalid-date-time" : "invalid-slide-number",
          `${isDateTime ? "DateTime" : "SlideNumber"} cannot contain children`,
          path,
        );
      }
      const format = isDateTime
        ? dateTimeAuthorPropsObjectSchema.shape.format.safeParse(
            child.props["format"],
          )
        : undefined;
      if (format?.success === false) {
        throw new CapabilityError(
          "invalid-date-time",
          "DateTime.format must be a supported date/time format",
          path,
          { field: "format" },
        );
      }
      const resolvedFormat = format?.data ?? "datetimeFigureOut";
      runs.push({
        text:
          format === undefined
            ? String(fields.slideNumber)
            : formatDateTime(
                resolvedFormat,
                referenceDateTimestamp(fields.referenceDate),
                nextStyle.lang,
              ),
        style: nextStyle,
        ...(nextLocalDeclared === undefined
          ? {}
          : { localDeclared: nextLocalDeclared }),
        field: {
          id:
            fields.createId?.() ??
            // Table normalization used only for layout will not emit XML for this field.
            "00000000-0000-4000-8000-000000000001",
          type: format === undefined ? "slidenum" : resolvedFormat,
        },
      });
      continue;
    }
    collectRuns(
      child.children,
      nextStyle,
      runs,
      theme,
      fields,
      path,
      nextLocalDeclared,
    );
  }
}

function resolveDecoration(
  value: TextStyle["textDecoration"] | undefined,
): ResolvedTextDecoration {
  return value ?? "none";
}

function resolveTransform(
  value: TextStyle["textTransform"] | undefined,
): ResolvedTextTransform {
  return value ?? "none";
}

function resolveTextShadowModel(
  theme: ThemeContext,
  value: Shadow | "none" | undefined,
): ResolvedTextShadow {
  if (value === undefined || value === "none") {
    return { kind: "none" };
  }
  return {
    kind: "shadow",
    shadow: resolveShadow(theme, value, "textShadow"),
  };
}

function resolveAlign(
  value: TextAlignment | undefined,
  fallback: ResolvedTextAlign = "left",
): ResolvedTextAlign {
  return value ?? fallback;
}

const verticalAlignOffsets = {
  top: 0,
  middle: 0.5,
  bottom: 1,
} satisfies Readonly<Record<ResolvedVerticalAlign, number>>;

const bodyAnchors = {
  top: "t",
  middle: "ctr",
  bottom: "b",
} satisfies Readonly<Record<ResolvedVerticalAlign, string>>;

function resolveVerticalAlign(
  value: TextStyle["verticalAlign"] | undefined,
): ResolvedVerticalAlign {
  return value ?? "top";
}

function resolveListModel(
  value: TextList | undefined,
): ResolvedTextList | undefined {
  if (value === undefined) return undefined;
  switch (value.type) {
    case "bullet":
      return {
        type: "bullet",
        character: value.character ?? "•",
        level: value.level ?? 0,
      };
    case "number":
      return {
        type: "number",
        style: value.style ?? "arabicPeriod",
        startAt: value.startAt ?? 1,
        level: value.level ?? 0,
      };
  }
  return value satisfies never;
}

function transformAttribute(transform: ResolvedTextTransform): string[] {
  switch (transform) {
    case "none":
      return [];
    case "uppercase":
      return ['cap="all"'];
  }
  return transform satisfies never;
}

function fontClassificationAttrsForRun(
  fontRef: FontReference | undefined,
  themeFont: "major" | "minor" | undefined,
  weight: TextStyle["fontWeight"],
  faceStyle: FontFaceStyle | undefined,
): string {
  if (themeFont !== undefined || !isFont(fontRef)) return "";
  const cls = resolveFontClassification(
    fontRef,
    weightValue(weight),
    faceStyle ?? "normal",
  );
  if (cls === undefined) return "";
  const panoseAttr = cls.panose === undefined ? "" : ` panose="${cls.panose}"`;
  return `${panoseAttr} pitchFamily="${cls.pitchFamily}"`;
}

function runFontSlotsXml(style: RunStyle, differential = false): string {
  const hasLatin =
    style.fontFamily !== undefined || style.themeFont !== undefined;
  const hasEa =
    style.eastAsianFontFamily !== undefined ||
    style.eastAsianThemeFont !== undefined;

  let latinXml = "";
  let csXml = "";
  if (!differential || hasLatin) {
    const latinFont = fontFamilyValue(style.fontFamily);
    const latinClsAttrs = fontClassificationAttrsForRun(
      style.fontFamily,
      style.themeFont,
      style.fontWeight,
      style.fontStyle,
    );
    const latinTypeface =
      style.themeFont === "major"
        ? "+mj-lt"
        : style.themeFont === "minor"
          ? "+mn-lt"
          : latinFont.family;
    const csTypeface =
      style.themeFont === "major"
        ? "+mj-cs"
        : style.themeFont === "minor"
          ? "+mn-cs"
          : latinFont.family;
    latinXml = `<a:latin typeface="${escapedXml(latinTypeface, "style.fontFamily")}"${latinClsAttrs}/>`;
    csXml = `<a:cs typeface="${escapedXml(csTypeface, "style.fontFamily")}"/>`;
  }

  let eaXml = "";
  if (!differential || hasEa) {
    const eaRef = hasEa ? style.eastAsianFontFamily : style.fontFamily;
    const eaTheme = hasEa ? style.eastAsianThemeFont : style.themeFont;
    const eaFont = fontFamilyValue(eaRef);
    const eaClsAttrs = fontClassificationAttrsForRun(
      eaRef,
      eaTheme,
      style.fontWeight,
      style.fontStyle,
    );
    const eaTypeface =
      eaTheme === "major"
        ? "+mj-ea"
        : eaTheme === "minor"
          ? "+mn-ea"
          : eaFont.family;
    eaXml = `<a:ea typeface="${escapedXml(eaTypeface, "style.eastAsianFontFamily")}"${eaClsAttrs}/>`;
  }

  return `${latinXml}${eaXml}${csXml}`;
}

function resolveRunColor(
  theme: ThemeContext,
  fill: TextFillValue,
): TextFillValue | ResolvedColor {
  if (!isTextGradient(fill)) return theme.resolveColor(fill);
  resolveGradientSpec(theme, fill, undefined, "style.color");
  return fill;
}

function runPropertiesXml(
  style: RunStyle,
  tag: "a:rPr" | "a:defRPr" | "a:endParaRPr",
  theme: ThemeContext,
  mode: "resolved" | "differential" | "chart-default" = "resolved",
): string {
  const shadowXml =
    style.textShadow === "none"
      ? "<a:effectLst/>"
      : textShadowXml(theme, style.textShadow);
  const includeKern = tag === "a:rPr" || tag === "a:defRPr";
  if (mode === "differential") {
    const attributes: string[] = [];
    if (style.lang !== undefined) {
      attributes.push(`lang="${escapedXml(style.lang, "style.lang")}"`);
    }
    if (style.fontSize !== undefined) {
      attributes.push(`sz="${centipoints(fontSizePoints(style.fontSize))}"`);
    }
    if (style.fontWeight !== undefined) {
      attributes.push(`b="${runBold(style) ? 1 : 0}"`);
    }
    if (style.fontStyle !== undefined) {
      attributes.push(`i="${style.fontStyle === "italic" ? 1 : 0}"`);
    }
    attributes.push(...textDecorationAttributes(style.textDecoration));
    if (includeKern && style.fontSize !== undefined) {
      attributes.push('kern="100"');
    }
    if (style.textTransform !== undefined) {
      attributes.push(
        ...transformAttribute(resolveTransform(style.textTransform)),
      );
    }
    if (style.letterSpacing !== undefined) {
      attributes.push(`spc="${letterSpacingCentipoints(style.letterSpacing)}"`);
    }
    if (style.baselineShift !== undefined) {
      const baseline = parseBaselineShiftThousandths(style.baselineShift);
      if (baseline !== undefined) {
        attributes.push(`baseline="${baseline}"`);
      }
    }
    const fillXml =
      style.color === undefined ? "" : textFillXml(theme, style.color);
    const strokeXml = textStrokeXml(theme, style.textStroke);
    const hasFontDecl =
      style.fontFamily !== undefined ||
      style.themeFont !== undefined ||
      style.eastAsianFontFamily !== undefined ||
      style.eastAsianThemeFont !== undefined;
    const fontXml = hasFontDecl ? runFontSlotsXml(style, true) : "";
    const attrText = attributes.length === 0 ? "" : ` ${attributes.join(" ")}`;
    const childrenXml = `${strokeXml}${fillXml}${shadowXml}${fontXml}`;
    return childrenXml === ""
      ? `<${tag}${attrText}/>`
      : `<${tag}${attrText}>${childrenXml}</${tag}>`;
  }
  const points = fontSizePoints(style.fontSize);
  const bold = runBold(style);
  const strokeXml = textStrokeXml(theme, style.textStroke);
  const fontSlots = runFontSlotsXml(style);
  const transform = resolveTransform(style.textTransform);
  const baselineAttr =
    style.baselineShift === undefined
      ? []
      : (() => {
          const baseline = parseBaselineShiftThousandths(style.baselineShift);
          return baseline === undefined ? [] : [`baseline="${baseline}"`];
        })();
  // Label defaults inherit from more general chart text runs in OOXML.
  const chartDefault = mode === "chart-default";
  const attributes = [
    ...(style.lang !== undefined
      ? [`lang="${escapedXml(style.lang, "style.lang")}"`]
      : []),
    `sz="${centipoints(points)}"`,
    `b="${bold ? 1 : 0}"`,
    `i="${style.fontStyle === "italic" ? 1 : 0}"`,
    ...textDecorationAttributes(style.textDecoration),
    ...(includeKern ? ['kern="100"'] : []),
    ...transformAttribute(transform),
    ...(chartDefault && style.textTransform === "none" ? ['cap="none"'] : []),
    ...(style.letterSpacing === undefined ||
    (!chartDefault && style.letterSpacing === 0)
      ? []
      : [`spc="${letterSpacingCentipoints(style.letterSpacing)}"`]),
    ...baselineAttr,
  ].join(" ");
  return `<${tag} ${attributes}>${strokeXml}${textFillXml(theme, style.color ?? "dk1")}${shadowXml}${fontSlots}</${tag}>`;
}

function displayedText(run: Run): string {
  return run.style.textTransform === "uppercase"
    ? run.text.toUpperCase()
    : run.text;
}

/** Emits a native text field using a fresh or preallocated field GUID. */
export function emitTextFieldRunXml(
  run: Run,
  theme: ThemeContext,
  createFieldId?: () => string,
  differential = false,
): string {
  const fieldId =
    createFieldId !== undefined
      ? createFieldId()
      : (run.field?.id ?? "00000000-0000-4000-8000-000000000001");
  const fieldType = run.field?.type ?? "slidenum";
  const rPr = differential
    ? runPropertiesXml(run.localDeclared ?? {}, "a:rPr", theme, "differential")
    : runPropertiesXml(run.style, "a:rPr", theme);
  return `<a:fld id="${escapedXml(fieldId)}" type="${fieldType}">${rPr}<a:t>${escapedXml(run.text)}</a:t></a:fld>`;
}

function runXml(run: Run, theme: ThemeContext, differential = false): string {
  if (run.field !== undefined) {
    return emitTextFieldRunXml(run, theme, undefined, differential);
  }
  const text = escapedXml(run.text);
  const rPr = differential
    ? runPropertiesXml(run.localDeclared ?? {}, "a:rPr", theme, "differential")
    : runPropertiesXml(run.style, "a:rPr", theme);
  return `<a:r>${rPr}<a:t xml:space="preserve">${text}</a:t></a:r>`;
}

function textResourceClaims(
  runGroups: readonly (readonly Run[])[],
  declaredFonts: readonly NormalizedFont[] = [],
): {
  readonly resourceClaims: TextResourceClaim[];
  readonly fontUses: FontEmbeddingUse[];
  readonly fontUsages: CapabilityFontUsageClaim[];
  readonly missingGlyphErrors: MissingGlyphIssue[];
  readonly unmeasuredIssues: {
    readonly missingResourceFonts: readonly UnmeasuredFontIssue[];
    readonly missingGlyphFonts: readonly UnmeasuredFontIssue[];
    readonly referencedFonts: readonly UnmeasuredFontIssue[];
  };
} {
  const used = new Map<
    string,
    {
      readonly fonts: NormalizedFont[];
      readonly fontPolicies: Map<string, NormalizedFont>;
      readonly text: string[];
    }
  >();
  const includeFont = (font: NormalizedFont, text?: string): void => {
    const key = `${font.family.toLocaleLowerCase("en-US")}\u0000${font.weight}\u0000${font.style}`;
    const entry = used.get(key) ?? {
      fonts: [],
      fontPolicies: new Map<string, NormalizedFont>(),
      text: [],
    };
    if (!entry.fonts.some(({ identity }) => identity === font.identity)) {
      entry.fonts.push(font);
    }
    // Byte resources can be merged, but each embedding policy must be independently validated.
    const policyKey = `${font.identity}\u0000${font.substitute ? 1 : 0}\u0000${font.embeddable ? 1 : 0}`;
    entry.fontPolicies.set(policyKey, font);
    if (text !== undefined) entry.text.push(text);
    used.set(key, entry);
  };
  for (const font of declaredFonts) includeFont(font);
  for (const runs of runGroups) {
    const segmentedRuns = splitParagraphRunsForEffectiveScripts(
      runs.map((run) => ({
        text:
          displayedText(run) +
          (run.field?.type === "slidenum" ? "0123456789" : ""),
        style: run.style,
      })),
    );
    for (const scriptSegments of segmentedRuns) {
      for (const seg of scriptSegments) {
        for (const font of normalizedFonts(seg.style)) {
          includeFont(font, seg.text);
        }
      }
    }
  }
  const resourceClaims: TextResourceClaim[] = [];
  const fontUses: FontEmbeddingUse[] = [];
  const fontUsages: CapabilityFontUsageClaim[] = [];
  const missingGlyphErrors: MissingGlyphIssue[] = [];
  const missingResourceMap = new Map<string, UnmeasuredFontIssue>();
  const missingGlyphSets = new Map<string, Set<string>>();
  const missingGlyphFonts = new Map<
    string,
    {
      readonly family: string;
      readonly weight: number;
      readonly style: "normal" | "italic";
    }
  >();
  const referencedFontMap = new Map<string, UnmeasuredFontIssue>();
  for (const [key, entry] of used) {
    const policies = [...entry.fontPolicies.values()];
    const substitute = policies.some((font) => font.substitute);
    const permitsEmbedding = policies.every((font) => font.embeddable);
    for (const font of policies) {
      fontUses.push({
        family: font.family,
        weight: font.weight,
        style: font.style,
        claimKey: key,
        identity: font.identity,
        ...(font.data === undefined ? {} : { bytes: font.data }),
        substitute: font.substitute,
        embeddable: font.embeddable,
        bold: font.bold,
        italic: font.style === "italic",
      });
    }
    for (const font of entry.fonts) {
      if (!referencedFontMap.has(key)) {
        referencedFontMap.set(key, {
          family: font.family,
          weight: font.weight,
          style: font.style,
        });
      }
      if (!font.hasResource) {
        fontUsages.push({
          family: font.family,
          weight: font.weight,
          style: font.style,
          hasResource: false,
          ...(substitute ? { substitute: true } : {}),
          ...(substitute || !permitsEmbedding ? { embeddable: false } : {}),
        });
        if (!missingResourceMap.has(key)) {
          missingResourceMap.set(key, {
            family: font.family,
            weight: font.weight,
            style: font.style,
          });
        }
      } else {
        const validatedFace = validateFontFaceResource({
          family: font.family,
          weight: font.weight,
          style: font.style,
          substitute: font.substitute,
          data: font.data!,
          identity: font.identity,
        });
        resourceClaims.push({
          kind: "font-face",
          key,
          identity: font.identity,
          onConflict: {
            code: "font-resource-conflict",
            message: `Multiple files supplied for ${font.family} ${font.weight} ${font.style}`,
            details: fontDetailsFromSource(font),
          },
          characters: entry.text.join(""),
        });
        const missing = findMissingFontGlyphs(
          validatedFace,
          entry.text.join(""),
          requiresVisibleFontGlyph,
        );
        const embeddable = isTrueTypeFontEmbeddable(
          font.data!,
          font.family,
          substitute,
          permitsEmbedding,
          font.identity,
        );
        fontUsages.push({
          family: font.family,
          weight: font.weight,
          style: font.style,
          hasResource: true,
          ...(substitute ? { substitute: true } : {}),
          embeddable,
          ...(missing.length > 0 ? { missingGlyphs: missing } : {}),
        });
        if (missing.length > 0) {
          const set = missingGlyphSets.get(key) ?? new Set<string>();
          for (const ch of missing) set.add(ch);
          missingGlyphSets.set(key, set);
          if (!missingGlyphFonts.has(key)) {
            missingGlyphFonts.set(key, {
              family: font.family,
              weight: font.weight,
              style: font.style,
            });
          }
          const shown = missing.slice(0, 10).join(" ");
          const extra = missing.length - 10;
          const message = `${font.family} is missing glyphs for characters ${shown}${extra > 0 ? `, and ${extra} more characters` : ""}`;
          missingGlyphErrors.push({
            message,
            font: {
              family: font.family,
              weight: font.weight,
              style: font.style,
            },
            characters: missing,
          });
        }
      }
    }
  }
  const unmeasuredIssues = {
    missingResourceFonts: [...missingResourceMap.values()],
    missingGlyphFonts: [...missingGlyphFonts.entries()].map(
      ([key, descriptor]) => ({
        ...descriptor,
        missingGlyphs: [...(missingGlyphSets.get(key) ?? [])],
      }),
    ),
    referencedFonts: [...referencedFontMap.values()],
  };
  return {
    resourceClaims,
    fontUses,
    fontUsages,
    missingGlyphErrors,
    unmeasuredIssues,
  };
}

function alignmentValue(value: TextAlignment | undefined): string | undefined {
  if (value === undefined) return undefined;
  switch (value) {
    case "left":
      return "l";
    case "center":
      return "ctr";
    case "right":
      return "r";
    case "justify":
      return "just";
  }
  return value satisfies never;
}

function paragraphXml(
  paragraph: Paragraph,
  theme: ThemeContext,
  differential = false,
): string {
  const style = differential ? (paragraph.localStyle ?? {}) : paragraph.style;
  const { runs } = paragraph;
  const attributes: string[] = [];
  const align = alignmentValue(style.align);
  if (align !== undefined) attributes.push(`algn="${align}"`);
  const paragraphText = runs.map((run) => displayedText(run)).join("");
  if (paragraphBaseDirection(paragraphText) === "rtl") {
    attributes.push('rtl="1"');
  }
  const resolvedList = resolveListModel(style.list);
  if (resolvedList !== undefined) {
    attributes.push(`lvl="${resolvedList.level}"`);
  }
  if (
    style.marginLeft !== undefined ||
    (!differential && paragraph.resolvedListIndent !== undefined)
  ) {
    const marginLeft =
      style.marginLeft ?? paragraph.resolvedListIndent!.marginLeft;
    attributes.push(`marL="${paragraphIndentToEmu(marginLeft)}"`);
  }
  if (
    style.indent !== undefined ||
    (!differential && paragraph.resolvedListIndent !== undefined)
  ) {
    const indent = style.indent ?? paragraph.resolvedListIndent!.indent;
    attributes.push(`indent="${paragraphIndentToEmu(indent)}"`);
  }
  const lineSpacing = lineSpacingXml(style.lineHeight);
  const spacingAfter =
    style.spacingAfter === undefined || style.spacingAfter === 0
      ? ""
      : `<a:spcAft><a:spcPts val="${spacingCentipoints(style.spacingAfter, "spacingAfter")}"/></a:spcAft>`;
  let list = "";
  if (resolvedList !== undefined) {
    switch (resolvedList.type) {
      case "bullet":
        list = `<a:buChar char="${xmlEscape(resolvedList.character)}"/>`;
        break;
      case "number":
        list = `<a:buAutoNum type="${resolvedList.style}" startAt="${resolvedList.startAt}"/>`;
        break;
    }
  }
  const endStyle = differential
    ? (paragraph.localEndStyle ?? {})
    : paragraph.endStyle;
  let defRPr = "";
  if (runs.length === 0) {
    const candidate = runPropertiesXml(
      endStyle,
      "a:defRPr",
      theme,
      differential ? "differential" : "resolved",
    );
    defRPr = differential && candidate === "<a:defRPr/>" ? "" : candidate;
  }
  const pPrChildren = `${lineSpacing}${spacingAfter}${list}${defRPr}`;
  const pPr =
    attributes.length + pPrChildren.length === 0
      ? ""
      : `<a:pPr${attributes.length === 0 ? "" : ` ${attributes.join(" ")}`}${pPrChildren.length === 0 ? "/>" : `>${pPrChildren}</a:pPr>`}`;
  const endProperties =
    runs.length === 0
      ? runPropertiesXml(
          endStyle,
          "a:endParaRPr",
          theme,
          differential ? "differential" : "resolved",
        )
      : "";
  return `<a:p>${pPr}${runs.map((run) => runXml(run, theme, differential)).join("")}${endProperties}</a:p>`;
}

export type ParsedParagraphMotion = {
  readonly path: string;
  readonly paragraphIndex: number;
  readonly props: Readonly<Record<string, unknown>>;
  readonly step?: StepDeclaration;
};

/** Carries solver-selected faces across the native minor East Asian fallback. */
function withEastAsianFallback(
  resolved: RunStyle,
  local: RunStyle = {},
): RunStyle {
  if (local.eastAsianFontFamily !== undefined) return local;

  const eastAsianThemeFont =
    resolved.eastAsianFontFamily === undefined
      ? resolved.themeFont
      : resolved.eastAsianThemeFont;
  if (eastAsianThemeFont === "minor") return local;
  return {
    ...local,
    eastAsianFontFamily: resolved.eastAsianFontFamily ?? resolved.fontFamily,
    eastAsianThemeFont,
  };
}

function normalizeParagraphs(
  children: readonly unknown[],
  textStyle: ResolvedTextStyle,
  theme: ThemeContext,
  fields: TextFieldContext,
  placeholder?: PlaceholderResolutionContext,
  localSlideDeclaredStyle?: Readonly<Record<string, unknown>>,
  allowParagraphMotion = false,
): {
  readonly paragraphs: Paragraph[];
  readonly paragraphMotions: ParsedParagraphMotion[];
} {
  const baseRunStyle: RunStyle = {
    fontFamily: textStyle.fontFamily,
    ...(textStyle.eastAsianFontFamily === undefined
      ? {}
      : { eastAsianFontFamily: textStyle.eastAsianFontFamily }),
    fontSize: textStyle.fontSize,
    fontWeight: textStyle.fontWeight,
    fontStyle: textStyle.fontStyle,
    color: textStyle.color,
    themeFont: textStyle.themeFont,
    ...(textStyle.eastAsianThemeFont === undefined
      ? {}
      : { eastAsianThemeFont: textStyle.eastAsianThemeFont }),
    letterSpacing: textStyle.letterSpacing,
    textTransform: textStyle.textTransform,
    textDecoration: textStyle.textDecoration,
    textShadow: textStyle.textShadow,
    textStroke: textStyle.textStroke,
    lang: textStyle.lang,
  };
  validateRunStyle(baseRunStyle);

  const localSlideRunDeclared: RunStyle | undefined =
    placeholder === undefined
      ? undefined
      : mergeLocalRunDeclared(
          {},
          localSlideDeclaredStyle ?? {},
          placeholder.masterTheme,
        );
  const localSlidePStyle: ParagraphStyle | undefined =
    placeholder === undefined
      ? undefined
      : {
          ...(hasLocalDeclaration(localSlideDeclaredStyle, "lineHeight")
            ? {
                lineHeight: localSlideDeclaredStyle![
                  "lineHeight"
                ] as ParagraphStyle["lineHeight"],
              }
            : {}),
          ...(hasLocalDeclaration(localSlideDeclaredStyle, "align")
            ? {
                align: localSlideDeclaredStyle![
                  "align"
                ] as ParagraphStyle["align"],
              }
            : {}),
          ...(hasLocalDeclaration(localSlideDeclaredStyle, "spacingAfter")
            ? {
                spacingAfter: localSlideDeclaredStyle![
                  "spacingAfter"
                ] as ParagraphStyle["spacingAfter"],
              }
            : {}),
        };

  const baseHasEastAsianSlot =
    placeholder !== undefined &&
    resolvePlaceholderBaseTextStyle(placeholder, localSlideDeclaredStyle)[
      "eastAsianFontFamily"
    ] !== undefined;
  const paragraphs: Paragraph[] = [];
  const paragraphMotions: ParsedParagraphMotion[] = [];
  let inline: Run[] = [];
  const baseParagraphStyle: ParagraphStyle = {
    ...(textStyle.lineHeight === undefined
      ? {}
      : { lineHeight: textStyle.lineHeight }),
    ...(textStyle.align === undefined ? {} : { align: textStyle.align }),
    ...(textStyle.spacingAfter === undefined
      ? {}
      : { spacingAfter: textStyle.spacingAfter }),
    ...(textStyle.lang === undefined ? {} : { lang: textStyle.lang }),
  };
  const appendParagraph = (
    paragraph: Paragraph,
    hasEastAsianSlot: boolean,
  ): void => {
    // Preserve a native cascade with an explicit East Asian slot. Otherwise carry any
    // non-default fallback from the same resolved runs that paint consumes.
    paragraphs.push(
      placeholder === undefined || hasEastAsianSlot
        ? paragraph
        : {
            ...paragraph,
            runs: paragraph.runs.map((run) => ({
              ...run,
              localDeclared: withEastAsianFallback(
                run.style,
                run.localDeclared,
              ),
            })),
            localEndStyle: withEastAsianFallback(
              paragraph.endStyle,
              paragraph.localEndStyle,
            ),
          },
    );
  };
  const flushInline = (): void => {
    if (inline.length > 0) {
      appendParagraph(
        {
          runs: inline,
          style: baseParagraphStyle,
          ...(localSlidePStyle === undefined
            ? {}
            : { localStyle: localSlidePStyle }),
          endStyle: baseRunStyle,
          ...(localSlideRunDeclared === undefined
            ? {}
            : { localEndStyle: localSlideRunDeclared }),
          wrap: textStyle.textWrap ?? "normal",
        },
        baseHasEastAsianSlot,
      );
      inline = [];
    }
  };

  const appendParagraphNode = (
    node: HostElement,
    path: string,
    currentStep?: StepDeclaration,
  ): void => {
    flushInline();
    const unknown = Object.keys(node.props).find(
      (key) =>
        key !== "style" &&
        !textAuthorMetadataKeys.has(key) &&
        !(allowParagraphMotion && motionPropKeySet.has(key)),
    );
    if (unknown !== undefined) {
      if (motionPropKeySet.has(unknown)) {
        throw new CapabilityError(
          "unsupported-motion-host",
          "Paragraph motion properties are only supported inside page-level Text and Shape",
        );
      }
      throw new CapabilityError(
        "unknown-parameter",
        `P contains unimplemented parameter ${unknown}`,
        path,
        { prop: unknown, field: unknown },
      );
    }
    if (allowParagraphMotion) {
      const motionProps = pickMotionProps(node.props);
      validateMotionFlag(motionProps["motion"], path);
      if (Object.keys(motionProps).length > 0) {
        paragraphMotions.push({
          paragraphIndex: paragraphs.length,
          path,
          props: motionProps,
          ...(currentStep === undefined ? {} : { step: currentStep }),
        });
      }
    }
    const effectiveTheme = placeholder?.masterTheme ?? theme;
    const localPStyle = parseParagraphStyle(
      node.props["style"],
      path,
      effectiveTheme,
    );
    const rawLevel = localPStyle.list?.level ?? 0;
    const levelBase =
      placeholder === undefined
        ? undefined
        : resolvePlaceholderLevelTextStyle(
            placeholder,
            rawLevel,
            localSlideDeclaredStyle,
          );
    const effectiveBaseP: ParagraphStyle =
      levelBase === undefined
        ? baseParagraphStyle
        : {
            ...(levelBase.lineHeight === undefined
              ? {}
              : { lineHeight: levelBase.lineHeight }),
            ...(levelBase.align === undefined
              ? {}
              : { align: levelBase.align }),
            ...(levelBase.spacingAfter === undefined
              ? {}
              : { spacingAfter: levelBase.spacingAfter }),
            ...(levelBase.lang === undefined ? {} : { lang: levelBase.lang }),
            ...(levelBase.list === undefined ? {} : { list: levelBase.list }),
          };
    const levelRunBase: RunStyle =
      levelBase === undefined
        ? baseRunStyle
        : resolveRunStyleFromRecord(levelBase, effectiveTheme);
    const style = {
      ...effectiveBaseP,
      ...localPStyle,
    };
    const paragraphRunStyle = mergeRunStyle(
      levelRunBase,
      {
        fontFamily: style.fontFamily,
        eastAsianFontFamily: style.eastAsianFontFamily,
        fontSize: style.fontSize,
        fontWeight: style.fontWeight,
        fontStyle: style.fontStyle,
        color: style.color,
        letterSpacing: style.letterSpacing,
        textTransform: style.textTransform,
        textDecoration: style.textDecoration,
        textShadow: style.textShadow,
        textStroke: style.textStroke,
        lang: style.lang,
      },
      effectiveTheme,
    );
    const mergedLocalPStyle: ParagraphStyle | undefined =
      placeholder === undefined
        ? undefined
        : { ...localSlidePStyle, ...localPStyle };
    const localPRunDeclared: RunStyle | undefined =
      placeholder === undefined
        ? undefined
        : mergeLocalRunDeclared(
            localSlideRunDeclared ?? {},
            localPStyle,
            effectiveTheme,
          );
    const runs: Run[] = [];
    collectRuns(
      node.children,
      paragraphRunStyle,
      runs,
      effectiveTheme,
      fields,
      path,
      localPRunDeclared,
    );
    appendParagraph(
      {
        runs,
        style,
        ...(mergedLocalPStyle === undefined
          ? {}
          : { localStyle: mergedLocalPStyle }),
        endStyle: paragraphRunStyle,
        ...(localPRunDeclared === undefined
          ? {}
          : { localEndStyle: localPRunDeclared }),
        wrap: textStyle.textWrap ?? "normal",
      },
      levelBase?.eastAsianFontFamily !== undefined ||
        localPStyle.eastAsianFontFamily !== undefined,
    );
  };

  for (const [index, child] of children.entries()) {
    if (!hostChild(child)) {
      throw new CapabilityError(
        "invalid-text-child",
        "Text content tree contains invalid nodes",
      );
    }
    if (isHostText(child) || isInlineRichTextNodeType(child.type)) {
      collectRuns(
        [child],
        baseRunStyle,
        inline,
        theme,
        fields,
        "",
        localSlideRunDeclared,
        index,
      );
      continue;
    }
    if (child.type === "motion-step") {
      if (!allowParagraphMotion) {
        throw new CapabilityError(
          "unsupported-text-child",
          "Step cannot be used directly inside this text container",
        );
      }
      flushInline();
      const stepPath = componentLabel(child, index);
      const step = parseStepDeclarationProps(child.props, stepPath);
      for (const [nestedIndex, nested] of child.children.entries()) {
        if (
          !hostChild(nested) ||
          isHostText(nested) ||
          nested.type !== "paragraph"
        ) {
          throw new CapabilityError(
            "unsupported-text-child",
            "Step inside Text or Shape can only contain P paragraphs",
          );
        }
        appendParagraphNode(
          nested,
          `${stepPath}/${componentLabel(nested, nestedIndex)}`,
          step,
        );
      }
      continue;
    }
    if (child.type !== "paragraph") {
      throw new CapabilityError(
        "unsupported-text-child",
        `${child.type} cannot be used directly in text box`,
      );
    }
    appendParagraphNode(child, componentLabel(child, index));
  }
  flushInline();
  if (paragraphs.length === 0) {
    appendParagraph(
      {
        runs: [],
        style: baseParagraphStyle,
        ...(localSlidePStyle === undefined
          ? {}
          : { localStyle: localSlidePStyle }),
        endStyle: baseRunStyle,
        ...(localSlideRunDeclared === undefined
          ? {}
          : { localEndStyle: localSlideRunDeclared }),
        wrap: textStyle.textWrap ?? "normal",
      },
      baseHasEastAsianSlot,
    );
  }
  return { paragraphs, paragraphMotions };
}

function fontDetailsFromSource(source: {
  readonly family: string;
  readonly weight: number;
  readonly style: FontFaceStyle;
}): Readonly<Record<string, unknown>> {
  return {
    font: {
      family: source.family,
      weight: source.weight,
      style: source.style,
    },
  };
}

function fontDetailsFromRunStyle(style: RunStyle): {
  readonly family: string;
  readonly weight: number;
  readonly style: FontFaceStyle;
} {
  const family = fontFamilyValue(style.fontFamily);
  return {
    family: family.family,
    weight: weightValue(style.fontWeight),
    style: style.fontStyle ?? "normal",
  };
}

function measureFace(source: NormalizedFont): MeasureFace {
  if (!source.hasResource || source.data === undefined) {
    throw new CapabilityError(
      "font-measurement-unavailable",
      `Content-sized text is missing font resource for ${source.family} ${source.weight} ${source.style}; pass fonts or a FontProvider via options.fonts, or use @officedk/pptxdk/node in Node.js`,
      undefined,
      fontDetailsFromSource(source),
    );
  }
  return openMeasureFontFace({
    family: source.family,
    weight: source.weight,
    style: source.style,
    substitute: source.substitute,
    data: source.data,
    identity: source.identity,
  });
}

function measureRunFace(style: RunStyle): MeasureFace {
  const allCandidates = normalizedFonts(style);
  const candidates = allCandidates.filter((candidate) => candidate.hasResource);
  const unique = candidates.filter(
    (candidate, index) =>
      candidates.findIndex((other) => other.identity === candidate.identity) ===
      index,
  );
  if (unique.length !== 1) {
    const descriptor = fontDetailsFromRunStyle(style);
    throw new CapabilityError(
      unique.length === 0
        ? "font-measurement-unavailable"
        : "font-resource-conflict",
      unique.length === 0
        ? `Content-sized text requires a font resource for ${descriptor.family} ${descriptor.weight} ${descriptor.style}; pass fonts or a FontProvider via options.fonts, or use @officedk/pptxdk/node in Node.js`
        : "Multiple metrics files found for the same font weight and style; cannot determine measurement basis",
      undefined,
      { font: descriptor },
    );
  }
  return measureFace(unique[0]!);
}

function missingCharacters(face: MeasureFace, text: string): string[] {
  return findMissingFontGlyphs(face, text, requiresVisibleFontGlyph);
}

function pieceWidthPoints(
  face: MeasureFace,
  advances: readonly number[],
  points: number,
  tenths: number,
  bold: boolean,
): number {
  // Bold runs (b="1") can incur +1 twip (0.05 pt) per glyph of synthetic-bold overhang on WPS's 0.1 pt twip grid.
  const nativeEighthPointGrid = 8;
  const twipsPerPoint = 20;
  let unitsSum = 0;
  let glyphEighth = 0;
  let twips = 0;
  for (const xAdvance of advances) {
    unitsSum += xAdvance;
    const advance = (xAdvance / face.unitsPerEm) * points;
    glyphEighth +=
      Math.round(advance * nativeEighthPointGrid) / nativeEighthPointGrid;
    const tenthAdvance = (xAdvance / face.unitsPerEm) * tenths;
    twips +=
      Math.round(tenthAdvance * twipsPerPoint) / twipsPerPoint +
      (bold ? 1 / twipsPerPoint : 0);
  }
  const natural = (unitsSum / face.unitsPerEm) * points;
  const eighthCeil =
    Math.ceil(natural * nativeEighthPointGrid) / nativeEighthPointGrid;
  return Math.max(natural, eighthCeil, glyphEighth, twips);
}

function rangeWidth(
  pieces: readonly MeasurePiece[],
  text: string,
  start: number,
  end: number,
): number {
  // Native text layout quantizes each script/style sub-run independently across 1/8 pt and 0.1 pt twip grids
  // (plus +1 twip per glyph on bold runs for WPS synthetic-bold overhang), and may fall back to unkerned hmtx
  // advances at kerning boundaries or small sizes. Positive <a:rPr spc> also advances after the trailing
  // visible grapheme, while negative tracking avoids shrinking the box.
  let widthPx = 0;
  let spacing = 0;
  let pendingNegativeTracking = 0;
  for (const piece of pieces) {
    const from = Math.max(start, piece.start);
    const to = Math.min(end, piece.end);
    if (from >= to) continue;
    const source = text.slice(from, to);
    const transformed =
      piece.style.textTransform === "uppercase" ? source.toUpperCase() : source;
    // Drawing and measurement must shape the same visible stream, including control filtering.
    const visible = Array.from(transformed).filter(requiresFontGlyph).join("");
    if (visible === "") continue;
    const face = piece.face;
    const unscaledPoints = fontSizePoints(piece.style.fontSize);
    const points =
      piece.style.baselineShift !== undefined &&
      parseBaselineShiftThousandths(piece.style.baselineShift) !== undefined
        ? unscaledPoints * (2 / 3)
        : unscaledPoints;
    const tenths = Math.ceil(centipoints(points) / 10) / 10;
    const shapedPt = pieceWidthPoints(
      face,
      shapeFontAdvances(face, visible),
      points,
      tenths,
      piece.bold,
    );
    const unkernedPt = pieceWidthPoints(
      face,
      unkernedFontAdvances(face, visible),
      points,
      tenths,
      piece.bold,
    );
    widthPx += Math.max(shapedPt, unkernedPt) * (4 / 3);
    const pieceTracking = piece.style.letterSpacing ?? 0;
    const visibleCount = Array.from(graphemes.segment(visible)).length;
    if (visibleCount > 0) {
      if (pendingNegativeTracking < 0) {
        spacing += pendingNegativeTracking;
        pendingNegativeTracking = 0;
      }
      if (pieceTracking > 0) {
        spacing += pieceTracking * visibleCount;
      } else if (pieceTracking < 0) {
        spacing += pieceTracking * (visibleCount - 1);
        pendingNegativeTracking = pieceTracking;
      }
    }
  }
  return widthPx + spacing;
}

function trimLineEnd(text: string, start: number, end: number): number {
  let trimmed = end;
  while (trimmed > start && /\s/u.test(text[trimmed - 1] ?? "")) {
    trimmed -= 1;
  }
  return trimmed;
}

function graphemeEnds(text: string, start: number, end: number): number[] {
  const result: number[] = [];
  for (const segment of graphemes.segment(text)) {
    const boundary = segment.index + segment.segment.length;
    if (boundary > start && boundary <= end) result.push(boundary);
  }
  return result;
}

function trimMandatoryBreakEnd(
  text: string,
  start: number,
  end: number,
): number {
  let trimmed = end;
  while (
    trimmed > start &&
    /[\n\r\v\f\u0085\u2028\u2029]/u.test(text[trimmed - 1] ?? "")
  ) {
    trimmed -= 1;
  }
  return trimmed;
}

function wrapParagraph(
  text: string,
  pieces: readonly MeasurePiece[],
  width: number,
  firstLineWidth = width,
): { readonly lines: readonly MeasuredLine[]; readonly width: number } {
  if (text === "") {
    return { lines: [{ start: 0, end: 0, width: 0 }], width: 0 };
  }
  const breaks: { readonly position: number; readonly required: boolean }[] =
    [];
  const breaker = new LineBreaker(text);
  let position = 0;
  for (
    let next = breaker.nextBreak();
    next !== null;
    next = breaker.nextBreak()
  ) {
    if (next.position > position) breaks.push(next);
    position = next.position;
  }
  if (position < text.length) {
    breaks.push({ position: text.length, required: false });
  }

  const lines: { readonly start: number; readonly end: number }[] = [];
  const epsilon = 0.01;
  const lineWidth = () => (lines.length === 0 ? firstLineWidth : width);
  let lineStart = 0;
  let lineEnd = 0;
  let unitStart = 0;
  let endedWithRequiredBreak = false;

  for (const lineBreak of breaks) {
    const unitEnd = lineBreak.position;
    const breakContentEnd = trimMandatoryBreakEnd(text, unitStart, unitEnd);
    // linebreak marks mandatory line breaks at the end of text as normal break boundaries; control chars still represent empty lines.
    const required = lineBreak.required || breakContentEnd < unitEnd;
    const candidateWidth = rangeWidth(
      pieces,
      text,
      lineStart,
      trimLineEnd(text, lineStart, unitEnd),
    );
    if (candidateWidth <= lineWidth() + epsilon) {
      lineEnd = unitEnd;
      if (required) {
        lines.push({ start: lineStart, end: lineEnd });
        lineStart = unitEnd;
        lineEnd = unitEnd;
      }
      unitStart = unitEnd;
      endedWithRequiredBreak = required;
      continue;
    }

    if (lineEnd > lineStart) {
      lines.push({ start: lineStart, end: lineEnd });
      lineStart = unitStart;
      lineEnd = unitStart;
    }

    const unitWidth = rangeWidth(
      pieces,
      text,
      unitStart,
      trimLineEnd(text, unitStart, unitEnd),
    );
    if (unitWidth <= lineWidth() + epsilon) {
      lineEnd = unitEnd;
    } else {
      let chunkStart = unitStart;
      let previous = chunkStart;
      const fallbackEnd = required ? breakContentEnd : unitEnd;
      for (const boundary of graphemeEnds(text, unitStart, fallbackEnd)) {
        const chunkWidth = rangeWidth(
          pieces,
          text,
          chunkStart,
          trimLineEnd(text, chunkStart, boundary),
        );
        if (chunkWidth > lineWidth() + epsilon && previous > chunkStart) {
          lines.push({ start: chunkStart, end: previous });
          chunkStart = previous;
        }
        const singleWidth = rangeWidth(
          pieces,
          text,
          chunkStart,
          trimLineEnd(text, chunkStart, boundary),
        );
        if (singleWidth > lineWidth() + epsilon && previous === chunkStart) {
          lines.push({ start: chunkStart, end: boundary });
          chunkStart = boundary;
        }
        previous = boundary;
      }
      lineStart = chunkStart;
      lineEnd = fallbackEnd;
    }

    if (required) {
      if (lineEnd > lineStart) {
        lines.push({ start: lineStart, end: lineEnd });
      }
      lineStart = unitEnd;
      lineEnd = unitEnd;
    }
    unitStart = unitEnd;
    endedWithRequiredBreak = required;
  }

  if (lineStart < text.length || lineEnd > lineStart || lines.length === 0) {
    lines.push({ start: lineStart, end: text.length });
  } else if (endedWithRequiredBreak) {
    lines.push({ start: text.length, end: text.length });
  }
  const lineWidths = lines.map(({ start, end }) =>
    rangeWidth(pieces, text, start, trimLineEnd(text, start, end)),
  );
  return {
    lines: lines.map((line, index) => ({ ...line, width: lineWidths[index]! })),
    width: Math.max(0, ...lineWidths),
  };
}

function paragraphLineHeight(paragraph: Paragraph): number {
  if (
    paragraph.style.lineHeight !== undefined &&
    !isLineHeightPercent(paragraph.style.lineHeight)
  ) {
    const value = positiveLength(paragraph.style.lineHeight, "lineHeight");
    return spacingCentipoints(value, "lineHeight") / 75;
  }
  const styles =
    paragraph.runs.length > 0
      ? splitParagraphRunsForEffectiveScripts(
          paragraph.runs.map((run) => ({
            text: displayedText(run),
            style: run.style,
          })),
        ).flatMap((segments, idx) =>
          paragraph.runs[idx]!.text === ""
            ? [paragraph.runs[idx]!.style]
            : segments.map((seg) => seg.style),
        )
      : [paragraph.endStyle];
  let maximum = 0;
  for (const style of styles) {
    const face = measureRunFace(style);
    // DrawingML line spacing takes font ascent - descent + lineGap, then scales by output font size.
    const units = face.ascent - face.descent + face.lineGap;
    const lineHeight =
      (units / face.unitsPerEm) * fontSizePoints(style.fontSize) * (4 / 3);
    if (!Number.isFinite(lineHeight) || lineHeight <= 0) {
      throw new CapabilityError(
        "font-metrics-invalid",
        "Font line metrics must produce a finite positive value",
        undefined,
        {
          font: fontDetailsFromRunStyle(style),
          reason: "font-metrics-invalid",
        },
      );
    }
    maximum = Math.max(maximum, lineHeight);
  }
  if (maximum === 0) {
    throw new CapabilityError(
      "font-measurement-unavailable",
      "Content-sized text is missing a font resource to determine line spacing; pass fonts or a FontProvider via options.fonts, or use @officedk/pptxdk/node in Node.js",
      undefined,
      { font: fontDetailsFromRunStyle(paragraph.endStyle) },
    );
  }
  if (paragraph.style.lineHeight !== undefined) {
    const factor =
      lineHeightPercentThousandths(paragraph.style.lineHeight) / 100_000;
    const scaled = maximum * factor;
    if (!Number.isFinite(scaled) || scaled <= 0) {
      throw new CapabilityError(
        "font-metrics-invalid",
        "Font line metrics must produce a finite positive value",
      );
    }
    return scaled;
  }
  return spacingCentipoints(maximum, "lineHeight") / 75;
}

function paragraphBaseline(paragraph: Paragraph): number | undefined {
  // First line baseline of mixed runs requires measuring individual text fragments; current results do not include such basis.
  if (paragraph.runs.length !== 1 || paragraph.runs[0]!.text === "") {
    return undefined;
  }
  const run = paragraph.runs[0]!;
  const segments = splitParagraphRunsForEffectiveScripts([
    { text: displayedText(run), style: run.style },
  ])[0]!;
  if (segments.length !== 1) {
    return undefined;
  }
  const style = segments[0]!.style;
  const face = measureRunFace(style);
  const fontSize = fontSizePoints(style.fontSize) * (4 / 3);
  const naturalLineHeight =
    ((face.ascent - face.descent + face.lineGap) / face.unitsPerEm) * fontSize;
  const lineHeight = paragraphLineHeight(paragraph);
  const leading = (lineHeight - naturalLineHeight) / 2;
  return (face.ascent / face.unitsPerEm) * fontSize + leading;
}

function paragraphPieces(paragraph: Paragraph): {
  readonly text: string;
  readonly pieces: readonly MeasurePiece[];
} {
  const sourceRuns =
    paragraph.runs.length > 0
      ? paragraph.runs
      : [{ text: "", style: paragraph.endStyle }];
  const pieces: MeasurePiece[] = [];
  let start = 0;
  const segmentedRuns = splitParagraphRunsForEffectiveScripts(
    sourceRuns.map((run) => ({
      text: displayedText(run),
      style: run.style,
    })),
  );
  for (let runIndex = 0; runIndex < segmentedRuns.length; runIndex += 1) {
    const segments = segmentedRuns[runIndex]!;
    const bold = runBold(sourceRuns[runIndex]!.style);
    for (const seg of segments) {
      const face = measureRunFace(seg.style);
      const letterSpacing =
        seg.style.letterSpacing === undefined
          ? undefined
          : letterSpacingCentipoints(seg.style.letterSpacing) / 75;
      const measureStyle =
        letterSpacing === undefined
          ? seg.style
          : { ...seg.style, letterSpacing };
      pieces.push({
        text: seg.text,
        style: measureStyle,
        start,
        end: start + seg.text.length,
        face,
        bold,
      });
      start += seg.text.length;
    }
  }
  const text = pieces.map((piece) => piece.text).join("");
  return { text, pieces };
}

function computeDefaultListIndentMetrics(paragraph: Paragraph):
  | {
      readonly levelIndent: number;
      readonly hangingIndent: number;
      readonly contentIndent: number;
      readonly baseFontPx: number;
    }
  | undefined {
  const resolvedList = resolveListModel(paragraph.style.list);
  if (resolvedList === undefined) return undefined;
  const firstStyle = paragraph.runs[0]?.style ?? paragraph.endStyle;
  const baseFontPx = (fontSizePoints(firstStyle.fontSize) * 4) / 3;
  const hangingIndent = Math.min(
    maximumParagraphIndentPx,
    Math.max(baseFontPx * 1.25, 20),
  );
  const contentIndent = Math.min(
    maximumParagraphIndentPx,
    resolvedList.level * (baseFontPx * 1.5) + hangingIndent,
  );
  return {
    levelIndent: contentIndent - hangingIndent,
    hangingIndent,
    contentIndent,
    baseFontPx,
  };
}

function listIndentMetrics(paragraph: Paragraph): {
  readonly levelIndent: number;
  readonly hangingIndent: number;
  readonly contentIndent: number;
  readonly baseFontPx: number;
} {
  const defaults = computeDefaultListIndentMetrics(paragraph);
  if (defaults === undefined) {
    return {
      levelIndent: 0,
      hangingIndent: 0,
      contentIndent: paragraph.style.marginLeft ?? 0,
      baseFontPx: 0,
    };
  }
  if (paragraph.resolvedListIndent !== undefined) {
    const hangingIndent = -paragraph.resolvedListIndent.indent;
    const contentIndent = Math.max(0, paragraph.resolvedListIndent.marginLeft);
    return {
      levelIndent: Math.max(0, contentIndent - hangingIndent),
      hangingIndent,
      contentIndent,
      baseFontPx: defaults.baseFontPx,
    };
  }
  return defaults;
}

/** Returns the width of the widest unbreakable span, including list indentation. */
export function measureParagraphMinContentWidth(paragraph: Paragraph): number {
  const { text, pieces } = paragraphPieces(paragraph);
  const { contentIndent } = listIndentMetrics(paragraph);
  if (text === "") return contentIndent;
  if (paragraph.wrap === "nowrap") {
    return wrapParagraph(text, pieces, Number.MAX_VALUE).width + contentIndent;
  }
  const breaker = new LineBreaker(text);
  let start = 0;
  let widest = 0;
  for (
    let next = breaker.nextBreak();
    next !== null;
    next = breaker.nextBreak()
  ) {
    const contentEnd = trimMandatoryBreakEnd(text, start, next.position);
    widest = Math.max(
      widest,
      rangeWidth(pieces, text, start, trimLineEnd(text, start, contentEnd)),
    );
    start = next.position;
  }
  return widest + contentIndent;
}

function paragraphMeasurement(
  paragraph: Paragraph,
  width: number,
): MeasuredParagraph {
  const { text, pieces } = paragraphPieces(paragraph);
  const { contentIndent } = listIndentMetrics(paragraph);
  const wrapWidth =
    paragraph.wrap === "nowrap"
      ? Number.MAX_VALUE
      : Math.max(1, width - contentIndent);
  const firstLineIndent =
    paragraph.style.list === undefined ? (paragraph.style.indent ?? 0) : 0;
  const firstLineWidth =
    paragraph.wrap === "nowrap"
      ? wrapWidth
      : Math.max(1, width - contentIndent - firstLineIndent);
  const wrapped = wrapParagraph(text, pieces, wrapWidth, firstLineWidth);
  const spacingAfter =
    paragraph.style.spacingAfter === undefined
      ? 0
      : spacingCentipoints(paragraph.style.spacingAfter, "spacingAfter") / 75;
  return {
    lineCount: wrapped.lines.length,
    lines: wrapped.lines,
    text,
    pieces,
    width: Math.max(
      ...wrapped.lines.map(
        (line, index) =>
          line.width + contentIndent + (index === 0 ? firstLineIndent : 0),
      ),
    ),
    lineHeight: paragraphLineHeight(paragraph),
    spacingAfter,
  };
}

function assertParagraphsHaveVisibleGlyphs(
  paragraphs: readonly Paragraph[],
): void {
  for (const paragraph of paragraphs) {
    const segmentedRuns = splitParagraphRunsForEffectiveScripts(
      paragraph.runs.map((run) => ({
        text:
          displayedText(run) +
          (run.field?.type === "slidenum" ? "0123456789" : ""),
        style: run.style,
      })),
    );
    for (const segments of segmentedRuns) {
      for (const seg of segments) {
        if (!Array.from(seg.text).some(requiresVisibleFontGlyph)) continue;
        const face = measureRunFace(seg.style);
        const missing = missingCharacters(face, seg.text);
        if (missing.length > 0) {
          const font = fontDetailsFromRunStyle(seg.style);
          const shown = missing.slice(0, 10).join(" ");
          const extra = missing.length - 10;
          throw new CapabilityError(
            "font-measurement-missing-glyph",
            `${font.family} is missing glyphs for characters ${shown}${extra > 0 ? `, and ${extra} more characters` : ""}`,
            undefined,
            {
              font,
              characters: missing,
            },
          );
        }
      }
    }
    const list = paragraph.style.list;
    if (list !== undefined) {
      const markerText =
        list.type === "bullet" ? (list.character ?? "•") : "0123456789.";
      const markerStyle = paragraph.runs[0]?.style ?? paragraph.endStyle;
      for (const seg of splitRunForEffectiveScripts(markerText, markerStyle)) {
        const face = measureRunFace(seg.style);
        const missing = missingCharacters(face, seg.text);
        if (missing.length > 0) {
          const font = fontDetailsFromRunStyle(seg.style);
          const shown = missing.slice(0, 10).join(" ");
          const extra = missing.length - 10;
          throw new CapabilityError(
            "font-measurement-missing-glyph",
            `${font.family} is missing glyphs for characters ${shown}${extra > 0 ? `, and ${extra} more characters` : ""}`,
            undefined,
            {
              font,
              characters: missing,
            },
          );
        }
      }
    }
  }
}

/** Measures shaped line ranges for reuse by static outline drawing. */
export function measureParagraphs(
  paragraphs: readonly Paragraph[],
  width = Number.POSITIVE_INFINITY,
): MeasuredTextLayout {
  assertParagraphsHaveVisibleGlyphs(paragraphs);
  const measured = paragraphs.map((paragraph) =>
    paragraphMeasurement(paragraph, width),
  );
  let height = 0;
  measured.forEach((paragraph, index) => {
    height += paragraph.lineCount * paragraph.lineHeight;
    if (index < measured.length - 1) height += paragraph.spacingAfter;
  });
  return {
    width: Math.max(0, ...measured.map((paragraph) => paragraph.width)),
    height,
    paragraphs: measured,
  };
}

function roundSvgNumber(value: number): string {
  const rounded = Math.round(value * 1_000_000) / 1_000_000;
  return Object.is(rounded, -0) ? "0" : String(rounded);
}

function decorationForSegment(
  decoration: ResolvedTextDecoration,
  face: MeasureFace,
  fontPx: number,
  startX: number,
  endX: number,
  color: RunStyle["color"],
  textShadow: Shadow | "none" | undefined,
  textStroke: TextStyle["textStroke"],
): PreviewDecoration | undefined {
  if (endX <= startX) return undefined;
  const unitsPerEm = face.unitsPerEm;
  switch (decoration) {
    case "none":
      return undefined;
    case "underline": {
      const thickness = Math.max(
        1,
        face.underlineThickness
          ? (face.underlineThickness / unitsPerEm) * fontPx
          : fontPx * 0.07,
      );
      const yCenter = face.underlinePosition
        ? (-face.underlinePosition / unitsPerEm) * fontPx
        : fontPx * 0.12;
      return {
        x: startX,
        y: yCenter - thickness / 2,
        width: endX - startX,
        height: thickness,
        color,
        ...(textShadow === undefined ? {} : { textShadow }),
        textStroke,
      };
    }
    case "line-through": {
      const thickness = Math.max(
        1,
        face.yStrikeoutSize
          ? (face.yStrikeoutSize / unitsPerEm) * fontPx
          : fontPx * 0.07,
      );
      const yCenter = -(face.yStrikeoutPosition
        ? (face.yStrikeoutPosition / unitsPerEm) * fontPx
        : fontPx * 0.3);
      return {
        x: startX,
        y: yCenter - thickness / 2,
        width: endX - startX,
        height: thickness,
        color,
        ...(textShadow === undefined ? {} : { textShadow }),
        textStroke,
      };
    }
  }
  return decoration satisfies never;
}

type BidiType =
  | "L"
  | "R"
  | "AL"
  | "EN"
  | "AN"
  | "NSM"
  | "ES"
  | "CS"
  | "ET"
  | "ON";

function bidiCharType(ch: string): BidiType {
  if (ch === "\u200F") return "R";
  if (ch === "\u200E") return "L";
  if (/^\p{Mark}$/u.test(ch)) return "NSM";
  if (/^[\u0660-\u0669\u06F0-\u06F9]$/u.test(ch)) return "AN";
  if (/^\p{Nd}$/u.test(ch)) return "EN";
  if (
    /^[\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}\uFB50-\uFDFF\uFE70-\uFEFF]$/u.test(
      ch,
    ) &&
    /^\p{Letter}$/u.test(ch)
  ) {
    return "AL";
  }
  if (
    /^[\p{Script=Hebrew}\uFB1D-\uFB4F]$/u.test(ch) &&
    /^\p{Letter}$/u.test(ch)
  ) {
    return "R";
  }
  if (/^\p{Letter}$/u.test(ch)) return "L";
  if (ch === "+" || ch === "-" || ch === "\u2212") return "ES";
  if (ch === "," || ch === "." || ch === ":" || ch === "/") return "CS";
  if (ch === "%" || /^\p{Sc}$/u.test(ch)) return "ET";
  return "ON";
}

function paragraphBaseDirection(text: string): "ltr" | "rtl" {
  for (const ch of text) {
    const type = bidiCharType(ch);
    if (type === "R" || type === "AL") return "rtl";
    if (type === "L") return "ltr";
  }
  return "ltr";
}

type CodePointSpan = {
  readonly start: number;
  readonly end: number;
  readonly level: number;
};

function computeLineBidiLevels(
  lineText: string,
  baseOffset: number,
  baseDir: "ltr" | "rtl",
): CodePointSpan[] {
  const cps: {
    readonly start: number;
    readonly end: number;
    readonly ch: string;
  }[] = [];
  let offset = baseOffset;
  for (const ch of lineText) {
    cps.push({ start: offset, end: offset + ch.length, ch });
    offset += ch.length;
  }
  const n = cps.length;
  if (n === 0) return [];

  const embeddingLevel = baseDir === "rtl" ? 1 : 0;
  const dirStrong: "L" | "R" = embeddingLevel === 0 ? "L" : "R";
  const types: BidiType[] = cps.map((cp) => bidiCharType(cp.ch));

  // W1: NSM takes the type of the preceding character (or sos).
  let prevW1: BidiType = dirStrong;
  for (let i = 0; i < n; i += 1) {
    if (types[i] === "NSM") {
      types[i] = prevW1;
    } else {
      prevW1 = types[i]!;
    }
  }

  // W2: EN -> AN when preceded by AL as the last strong type.
  let lastStrongW2: "L" | "R" | "AL" = dirStrong;
  for (let i = 0; i < n; i += 1) {
    const t = types[i]!;
    if (t === "L" || t === "R" || t === "AL") {
      lastStrongW2 = t;
    } else if (t === "EN" && lastStrongW2 === "AL") {
      types[i] = "AN";
    }
  }

  // W3: AL -> R.
  for (let i = 0; i < n; i += 1) {
    if (types[i] === "AL") types[i] = "R";
  }

  // W4: Single ES between EN/EN, single CS between EN/EN or AN/AN.
  for (let i = 1; i < n - 1; i += 1) {
    const t = types[i]!;
    const prev = types[i - 1]!;
    const next = types[i + 1]!;
    if (t === "ES" && prev === "EN" && next === "EN") {
      types[i] = "EN";
    } else if (
      t === "CS" &&
      ((prev === "EN" && next === "EN") || (prev === "AN" && next === "AN"))
    ) {
      types[i] = prev;
    }
  }

  // W5: ET sequences adjacent to EN become EN.
  for (let i = 0; i < n; i += 1) {
    if (types[i] !== "ET") continue;
    let end = i;
    while (end < n && types[end] === "ET") end += 1;
    const prevEn = i > 0 && types[i - 1] === "EN";
    const nextEn = end < n && types[end] === "EN";
    if (prevEn || nextEn) {
      for (let k = i; k < end; k += 1) types[k] = "EN";
    }
    i = end - 1;
  }

  // W6: Remaining ES, ET, CS -> ON.
  for (let i = 0; i < n; i += 1) {
    const t = types[i]!;
    if (t === "ES" || t === "ET" || t === "CS") {
      types[i] = "ON";
    }
  }

  // W7: EN -> L when last strong type was L.
  let lastStrongW7: "L" | "R" = dirStrong;
  for (let i = 0; i < n; i += 1) {
    const t = types[i]!;
    if (t === "L" || t === "R") {
      lastStrongW7 = t;
    } else if (t === "EN" && lastStrongW7 === "L") {
      types[i] = "L";
    }
  }

  // N1 & N2: Neutral runs.
  const neutralEffective = (t: BidiType): "L" | "R" | undefined => {
    if (t === "L") return "L";
    if (t === "R" || t === "EN" || t === "AN") return "R";
    return undefined;
  };
  for (let i = 0; i < n; i += 1) {
    if (types[i] !== "ON") continue;
    let end = i;
    while (end < n && types[end] === "ON") end += 1;
    const leftSide =
      i === 0 ? dirStrong : (neutralEffective(types[i - 1]!) ?? dirStrong);
    const rightSide =
      end === n ? dirStrong : (neutralEffective(types[end]!) ?? dirStrong);
    const resolved: "L" | "R" = leftSide === rightSide ? leftSide : dirStrong;
    for (let k = i; k < end; k += 1) types[k] = resolved;
    i = end - 1;
  }

  // I1 & I2: Resolve final embedding levels.
  return cps.map((cp, index) => {
    const t = types[index]!;
    let level: number;
    if (embeddingLevel === 0) {
      level = t === "L" ? 0 : t === "R" ? 1 : 2;
    } else {
      level = t === "R" ? 1 : 2;
    }
    return { start: cp.start, end: cp.end, level };
  });
}

type VisualLineSegment = {
  readonly text: string;
  readonly piece: MeasurePiece;
  readonly level: number;
  readonly isRtl: boolean;
};

function buildVisualLineSegments(
  text: string,
  lineStart: number,
  trimmedEnd: number,
  pieces: readonly MeasurePiece[],
  baseDir: "ltr" | "rtl",
): VisualLineSegment[] {
  if (lineStart >= trimmedEnd) return [];
  const spans = computeLineBidiLevels(
    text.slice(lineStart, trimmedEnd),
    lineStart,
    baseDir,
  );
  const segments: VisualLineSegment[] = [];
  let spanIdx = 0;
  for (const piece of pieces) {
    const pStart = Math.max(lineStart, piece.start);
    const pEnd = Math.min(trimmedEnd, piece.end);
    if (pStart >= pEnd) continue;
    while (spanIdx < spans.length && spans[spanIdx]!.end <= pStart) {
      spanIdx += 1;
    }
    let segStart = pStart;
    let currentLevel: number | undefined;
    while (spanIdx < spans.length && spans[spanIdx]!.start < pEnd) {
      const sp = spans[spanIdx]!;
      if (currentLevel === undefined) {
        currentLevel = sp.level;
        segStart = Math.max(pStart, sp.start);
      } else if (sp.level !== currentLevel) {
        const segEnd = Math.min(pEnd, sp.start);
        if (segEnd > segStart) {
          segments.push({
            text: text.slice(segStart, segEnd),
            piece,
            level: currentLevel,
            isRtl: currentLevel % 2 === 1,
          });
        }
        currentLevel = sp.level;
        segStart = segEnd;
      }
      if (sp.end <= pEnd) {
        spanIdx += 1;
      } else {
        break;
      }
    }
    if (currentLevel !== undefined && pEnd > segStart) {
      segments.push({
        text: text.slice(segStart, pEnd),
        piece,
        level: currentLevel,
        isRtl: currentLevel % 2 === 1,
      });
    }
  }

  // L2: Reverse contiguous runs at or above each level from maxLevel down to 1.
  const maxLevel = Math.max(0, ...segments.map((seg) => seg.level));
  for (let lvl = maxLevel; lvl >= 1; lvl -= 1) {
    let i = 0;
    while (i < segments.length) {
      if (segments[i]!.level < lvl) {
        i += 1;
        continue;
      }
      let j = i;
      while (j < segments.length && segments[j]!.level >= lvl) {
        j += 1;
      }
      let left = i;
      let right = j - 1;
      while (left < right) {
        const tmp = segments[left]!;
        segments[left] = segments[right]!;
        segments[right] = tmp;
        left += 1;
        right -= 1;
      }
      i = j;
    }
  }
  return segments;
}

function shapeSegmentOutlines(
  face: MeasureFace,
  text: string,
  isRtl: boolean,
  lang: string | undefined,
): readonly ShapedOutlineGlyph[] {
  const visible = Array.from(text).filter(requiresFontGlyph).join("");
  if (visible === "") return [];
  return shapeFontOutlines(face, visible, isRtl, lang);
}

/**
 * Converts font-measurement/outline unavailability errors encountered during paint()
 * into `preview-missing-font` or `preview-unsupported-font` while preserving `resolve()` error semantics.
 */
export function withPreviewFontBoundary<T>(fn: () => T): T {
  try {
    return fn();
  } catch (error) {
    if (error instanceof CapabilityError) {
      if (
        error.code === "preview-missing-font" ||
        error.code === "preview-unsupported-font" ||
        error.code === "preview-missing-glyph"
      ) {
        throw error;
      }
      if (error.code === "font-measurement-unavailable") {
        throw new CapabilityError(
          "preview-missing-font",
          "Preview requires a monochrome outline font resource for each used font weight and style; pass fonts or a FontProvider via options.fonts, or use @officedk/pptxdk/node in Node.js",
          error.path,
          error.details,
        );
      }
      if (error.code === "font-measurement-missing-glyph") {
        throw new CapabilityError(
          "preview-missing-glyph",
          error.message,
          error.path,
          error.details,
        );
      }
      if (
        error.code === "font-format-unsupported" ||
        error.code === "unsupported-font-format" ||
        error.code === "font-substitution-required" ||
        error.code === "font-face-mismatch" ||
        error.code === "font-weight-mismatch" ||
        error.code === "font-style-mismatch" ||
        error.code === "font-metrics-invalid" ||
        error.code === "font-resource-conflict"
      ) {
        throw new CapabilityError(
          "preview-unsupported-font",
          error.message,
          error.path,
          error.details,
        );
      }
    }
    throw error;
  }
}

/**
 * Extracts vector glyph outlines for one paragraph using its formal measurement / line-break ranges.
 * Coordinates are relative to each line's baseline, in pixels.
 */
export function previewParagraphOutlines(
  paragraph: Paragraph,
  widthOrMeasured: number | MeasuredParagraph,
): PreviewParagraphOutlines {
  const { measured, text, pieces, baseDir } = withPreviewFontBoundary(() => {
    const resolvedMeasured =
      typeof widthOrMeasured === "number"
        ? paragraphMeasurement(paragraph, widthOrMeasured)
        : widthOrMeasured;
    for (const piece of resolvedMeasured.pieces) {
      if (piece.face.hasColorOrBitmapTable) {
        throw new CapabilityError(
          "preview-unsupported-font",
          "Preview requires monochrome outline fonts",
          undefined,
          {
            font: fontDetailsFromRunStyle(piece.style),
            reason: "color-or-bitmap-font",
          },
        );
      }
    }
    return {
      measured: resolvedMeasured,
      text: resolvedMeasured.text,
      pieces: resolvedMeasured.pieces,
      baseDir: paragraphBaseDirection(resolvedMeasured.text),
    };
  });
  const lines = measured.lines.map((line, lineIndex) => {
    let cursor = 0;
    let pendingTracking = 0;
    const glyphs: PreviewGlyph[] = [];
    const decorations: PreviewDecoration[] = [];
    let ascent = 0;
    let descent = 0;
    const trimmedEnd = trimLineEnd(text, line.start, line.end);
    const visualSegments = buildVisualLineSegments(
      text,
      line.start,
      trimmedEnd,
      pieces,
      baseDir,
    );
    visualSegments.forEach((seg, segIndex) => {
      const { piece } = seg;
      const missing = missingCharacters(piece.face, seg.text);
      if (missing.length > 0) {
        throw new CapabilityError(
          "preview-missing-glyph",
          "Preview requires every visible glyph in the supplied font",
          undefined,
          {
            font: fontDetailsFromRunStyle(piece.style),
            characters: missing,
          },
        );
      }
      const shaped = shapeSegmentOutlines(
        piece.face,
        seg.text,
        seg.isRtl,
        piece.style.lang,
      );
      if (shaped.length === 0) return;
      const face = piece.face;
      const unscaledFontPx = (fontSizePoints(piece.style.fontSize) * 4) / 3;
      const baselineMilli =
        piece.style.baselineShift !== undefined
          ? parseBaselineShiftThousandths(piece.style.baselineShift)
          : undefined;
      const fontPx =
        baselineMilli !== undefined ? unscaledFontPx * (2 / 3) : unscaledFontPx;
      const scale = fontPx / face.unitsPerEm;
      const unscaledScale = unscaledFontPx / face.unitsPerEm;
      const baselineShiftPx =
        baselineMilli !== undefined
          ? -(baselineMilli / 100_000) * unscaledFontPx
          : 0;
      const trackingPx = piece.style.letterSpacing ?? 0;
      ascent = Math.max(ascent, face.ascent * unscaledScale);
      descent = Math.max(descent, -face.descent * unscaledScale);
      let segStartX: number | undefined;
      let segEndX = cursor;
      const glyphStart = glyphs.length;
      let lastCluster: number | undefined;
      let clusterHadAdvance = false;
      for (const item of shaped) {
        if (lastCluster !== undefined && item.cluster !== lastCluster) {
          if (clusterHadAdvance && pendingTracking !== 0) {
            cursor += pendingTracking;
            pendingTracking = 0;
          }
          clusterHadAdvance = false;
        } else if (lastCluster === undefined && pendingTracking !== 0) {
          cursor += pendingTracking;
          pendingTracking = 0;
        }
        lastCluster = item.cluster;
        if (segStartX === undefined) {
          segStartX = cursor;
        }
        glyphs.push({
          path: item.path,
          x: cursor + item.xOffset * scale,
          y: baselineShiftPx - item.yOffset * scale,
          scale,
          color: piece.style.color,
          textStroke: piece.style.textStroke,
          advance: item.xAdvance * scale,
          ascent: face.ascent * scale,
          descent: Math.abs(face.descent * scale),
          ...(piece.style.textShadow === undefined
            ? {}
            : { textShadow: piece.style.textShadow }),
          isSpace: item.isSpace && item.xAdvance > 0,
          clusterKey: `${segIndex}:${item.cluster}`,
        });
        cursor += item.xAdvance * scale;
        segEndX = cursor;
        if (item.xAdvance > 0) {
          clusterHadAdvance = true;
          pendingTracking = trackingPx;
        }
      }
      const glyphEnd = glyphs.length;
      if (segStartX !== undefined && glyphEnd > glyphStart) {
        const decoration = decorationForSegment(
          resolveDecoration(piece.style.textDecoration),
          face,
          fontPx,
          segStartX,
          segEndX,
          piece.style.color,
          piece.style.textShadow,
          piece.style.textStroke,
        );
        if (decoration !== undefined) {
          decorations.push({
            ...decoration,
            y: decoration.y + baselineShiftPx,
            glyphStart,
            glyphEnd,
          });
        }
      }
    });
    if (glyphs.length === 0 && pieces.length > 0) {
      const fallbackPiece = pieces[0]!;
      const fallbackFace = fallbackPiece.face;
      const fallbackScale =
        (fontSizePoints(fallbackPiece.style.fontSize) * 4) /
        (3 * fallbackFace.unitsPerEm);
      ascent = fallbackFace.ascent * fallbackScale;
      descent = -fallbackFace.descent * fallbackScale;
    }
    const endsWithMandatoryBreak =
      trimMandatoryBreakEnd(text, line.start, line.end) < line.end ||
      (line.end < text.length &&
        /[\n\r\v\f\u0085\u2028\u2029]/u.test(text[line.end] ?? ""));
    const canJustify =
      lineIndex < measured.lines.length - 1 && !endsWithMandatoryBreak;
    return {
      ...line,
      glyphs,
      ...(decorations.length === 0 ? {} : { decorations }),
      ascent,
      descent,
      advance: cursor,
      canJustify,
    };
  });
  return {
    lines,
    lineHeight: measured.lineHeight,
    spacingAfter: measured.spacingAfter,
    baseDir,
  };
}

function applyJustifyLine(
  line: PreviewLineOutlines,
  availableWidth: number,
): {
  readonly glyphs: readonly PreviewGlyph[];
  readonly decorations: readonly PreviewDecoration[] | undefined;
  readonly advance: number;
} {
  const slack = availableWidth - line.advance;
  if (!line.canJustify || slack <= 0.01 || line.glyphs.length <= 1) {
    return {
      glyphs: line.glyphs,
      decorations: line.decorations,
      advance: line.advance,
    };
  }
  const count = line.glyphs.length;
  const deltaBefore = Array.from<number>({ length: count }).fill(0);
  const spaceCount = line.glyphs.filter((g) => g.isSpace === true).length;
  if (spaceCount > 0) {
    const extraPerSpace = slack / spaceCount;
    let cumulative = 0;
    for (let i = 0; i < count; i += 1) {
      deltaBefore[i] = cumulative;
      if (line.glyphs[i]!.isSpace === true) {
        cumulative += extraPerSpace;
      }
    }
  } else {
    let clusterTransitions = 0;
    for (let i = 1; i < count; i += 1) {
      if (line.glyphs[i]!.clusterKey !== line.glyphs[i - 1]!.clusterKey) {
        clusterTransitions += 1;
      }
    }
    if (clusterTransitions <= 0) {
      return {
        glyphs: line.glyphs,
        decorations: line.decorations,
        advance: line.advance,
      };
    }
    const extraPerCluster = slack / clusterTransitions;
    let cumulative = 0;
    for (let i = 1; i < count; i += 1) {
      if (line.glyphs[i]!.clusterKey !== line.glyphs[i - 1]!.clusterKey) {
        cumulative += extraPerCluster;
      }
      deltaBefore[i] = cumulative;
    }
  }
  const glyphs = line.glyphs.map((glyph, index) => ({
    ...glyph,
    x: glyph.x + deltaBefore[index]!,
  }));
  const decorations = line.decorations?.map((deco) => {
    const gStart = deco.glyphStart ?? 0;
    const gEnd = deco.glyphEnd ?? count;
    const startDelta = deltaBefore[gStart] ?? 0;
    const endDelta =
      gEnd < count
        ? (deltaBefore[gEnd] ?? 0)
        : (deltaBefore[Math.max(gStart, gEnd - 1)] ?? 0);
    return {
      ...deco,
      x: deco.x + startDelta,
      width: deco.width + (endDelta - startDelta),
    };
  });
  return {
    glyphs,
    decorations,
    advance: availableWidth,
  };
}

function shapeListPrefix(
  paragraph: Paragraph,
  prefixText: string,
): { readonly glyphs: readonly PreviewGlyph[]; readonly advance: number } {
  const prefixStyle = paragraph.runs[0]?.style ?? paragraph.endStyle;
  const segments = splitRunForEffectiveScripts(prefixText, prefixStyle);
  let cursor = 0;
  const glyphs: PreviewGlyph[] = [];
  for (const seg of segments) {
    const prefixFace = withPreviewFontBoundary(() => {
      const face = measureRunFace(seg.style);
      if (face.hasColorOrBitmapTable) {
        throw new CapabilityError(
          "preview-unsupported-font",
          "Preview requires monochrome outline fonts",
          undefined,
          {
            font: fontDetailsFromRunStyle(seg.style),
            reason: "color-or-bitmap-font",
          },
        );
      }
      return face;
    });
    const missingPrefix = missingCharacters(prefixFace, seg.text);
    if (missingPrefix.length > 0) {
      throw new CapabilityError(
        "preview-missing-glyph",
        "Preview requires every visible glyph in the supplied font",
        undefined,
        {
          font: fontDetailsFromRunStyle(seg.style),
          characters: missingPrefix,
        },
      );
    }
    const shaped = shapeSegmentOutlines(
      prefixFace,
      seg.text,
      false,
      seg.style.lang,
    );
    const scale =
      (fontSizePoints(seg.style.fontSize) * 4) / (3 * prefixFace.unitsPerEm);
    for (const item of shaped) {
      glyphs.push({
        path: item.path,
        x: cursor + item.xOffset * scale,
        y: -item.yOffset * scale,
        scale,
        color: seg.style.color,
        textStroke: seg.style.textStroke,
        advance: item.xAdvance * scale,
        ascent: prefixFace.ascent * scale,
        descent: Math.abs(prefixFace.descent * scale),
        ...(seg.style.textShadow === undefined
          ? {}
          : { textShadow: seg.style.textShadow }),
      });
      cursor += item.xAdvance * scale;
    }
  }
  return { glyphs, advance: cursor };
}

/**
 * Positions paragraph glyph outlines inside a compiled box with insets, horizontal alignment,
 * and vertical alignment. Reuses pre-computed formal build line measurements when provided.
 */
export function previewTextBoxOutlines(options: {
  readonly paragraphs: readonly Paragraph[];
  readonly box: Rect;
  readonly insets?: {
    readonly top: number;
    readonly right: number;
    readonly bottom: number;
    readonly left: number;
  };
  readonly verticalAlign?: TextStyle["verticalAlign"];
  readonly measuredLayout?: MeasuredTextLayout | undefined;
}): readonly PreviewTextOutlinesLine[] {
  const {
    paragraphs,
    box,
    insets = { top: 0, right: 0, bottom: 0, left: 0 },
    verticalAlign: rawVerticalAlign,
    measuredLayout,
  } = options;
  const verticalAlign = resolveVerticalAlign(rawVerticalAlign);
  const innerWidth = Math.max(0, box.width - insets.left - insets.right);
  const useBoundMeasurement =
    measuredLayout !== undefined &&
    measuredLayout.paragraphs.length === paragraphs.length;
  const outlinedParagraphs = paragraphs.map((paragraph, index) => ({
    paragraph,
    layout: previewParagraphOutlines(
      paragraph,
      useBoundMeasurement ? measuredLayout.paragraphs[index]! : innerWidth,
    ),
  }));
  const totalHeight = outlinedParagraphs.reduce(
    (total, { layout }, index) =>
      total +
      layout.lines.length * layout.lineHeight +
      (index < outlinedParagraphs.length - 1 ? layout.spacingAfter : 0),
    0,
  );
  const freeHeight = box.height - insets.top - insets.bottom - totalHeight;
  const verticalOffset = verticalAlignOffsets[verticalAlign];
  let top =
    box.y +
    insets.top +
    (verticalOffset === 0 ? 0 : freeHeight * verticalOffset);
  const activeNumberSeq = new Map<
    number,
    { readonly startAt: number; current: number }
  >();
  return outlinedParagraphs.flatMap(({ paragraph, layout }) => {
    const resolvedList = resolveListModel(paragraph.style.list);
    let prefixText: string | undefined;
    if (resolvedList === undefined) {
      activeNumberSeq.clear();
    } else {
      switch (resolvedList.type) {
        case "bullet": {
          for (const key of activeNumberSeq.keys()) {
            if (key >= resolvedList.level) activeNumberSeq.delete(key);
          }
          prefixText = resolvedList.character;
          break;
        }
        case "number": {
          for (const key of activeNumberSeq.keys()) {
            if (key > resolvedList.level) activeNumberSeq.delete(key);
          }
          const existing = activeNumberSeq.get(resolvedList.level);
          if (
            existing !== undefined &&
            existing.startAt === resolvedList.startAt
          ) {
            existing.current += 1;
          } else {
            activeNumberSeq.set(resolvedList.level, {
              startAt: resolvedList.startAt,
              current: resolvedList.startAt,
            });
          }
          prefixText = `${activeNumberSeq.get(resolvedList.level)!.current}.`;
          break;
        }
      }
    }
    const listPrefix =
      prefixText === undefined
        ? undefined
        : shapeListPrefix(paragraph, prefixText);
    const listIndent = listIndentMetrics(paragraph);

    const align = resolveAlign(
      paragraph.style.align,
      layout.baseDir === "rtl" ? "right" : "left",
    );
    const lines = layout.lines.map((line, lineIndex) => {
      const firstLineIndent =
        lineIndex === 0 && resolvedList === undefined
          ? (paragraph.style.indent ?? 0)
          : 0;
      const contentIndent = listIndent.contentIndent + firstLineIndent;
      const availableLineWidth = Math.max(1, innerWidth - contentIndent);
      const justified =
        align === "justify"
          ? applyJustifyLine(line, availableLineWidth)
          : {
              glyphs: line.glyphs,
              decorations: line.decorations,
              advance: line.advance,
            };
      let horizontalOffset: number;
      let prefixOffset = 0;
      if (layout.baseDir === "rtl" && resolvedList !== undefined) {
        switch (align) {
          case "center":
            horizontalOffset = (availableLineWidth - justified.advance) / 2;
            prefixOffset =
              horizontalOffset +
              justified.advance +
              0.4 * listIndent.baseFontPx;
            break;
          case "left":
          case "justify":
            horizontalOffset = 0;
            prefixOffset =
              innerWidth - listIndent.levelIndent - (listPrefix?.advance ?? 0);
            break;
          case "right":
            horizontalOffset = availableLineWidth - justified.advance;
            prefixOffset =
              innerWidth - listIndent.levelIndent - (listPrefix?.advance ?? 0);
            break;
        }
      } else {
        switch (align) {
          case "center":
            horizontalOffset =
              contentIndent + (availableLineWidth - justified.advance) / 2;
            prefixOffset =
              horizontalOffset -
              (listPrefix?.advance ?? 0) -
              0.4 * listIndent.baseFontPx;
            break;
          case "right":
            horizontalOffset =
              contentIndent + (availableLineWidth - justified.advance);
            prefixOffset =
              horizontalOffset -
              (listPrefix?.advance ?? 0) -
              0.4 * listIndent.baseFontPx;
            break;
          case "left":
          case "justify":
            horizontalOffset = contentIndent;
            prefixOffset = listIndent.levelIndent;
            break;
        }
      }
      const left = box.x + insets.left + horizontalOffset;
      const baseline =
        top +
        line.ascent +
        (layout.lineHeight - line.ascent - line.descent) / 2;
      top += layout.lineHeight;
      const prefixGlyphs =
        lineIndex === 0 && listPrefix !== undefined
          ? listPrefix.glyphs.map((glyph) => ({
              ...glyph,
              x: box.x + insets.left + prefixOffset + glyph.x,
              y: baseline + glyph.y,
            }))
          : [];
      return {
        start: line.start,
        end: line.end,
        baseline,
        glyphs: [
          ...prefixGlyphs,
          ...justified.glyphs.map((glyph) => ({
            ...glyph,
            x: left + glyph.x,
            y: baseline + glyph.y,
          })),
        ],
        ...(justified.decorations === undefined
          ? {}
          : {
              decorations: justified.decorations.map((deco) => ({
                ...deco,
                x: left + deco.x,
                y: baseline + deco.y,
              })),
            }),
      };
    });
    top += layout.spacingAfter;
    return lines;
  });
}

type TextGradient = LinearGradient | RadialGradient;
type GradientPaint = (gradient: TextGradient) => string;

function textFillAttributes(
  fill: RunStyle["color"],
  theme: ThemeContext,
  gradientPaint: GradientPaint,
): string {
  if (isTextGradient(fill)) return `fill="url(#${gradientPaint(fill)})"`;
  const color = isResolvedColor(fill)
    ? fill
    : theme.resolveColor(fill ?? "tx1");
  return `fill="#${color.hex}" fill-opacity="${color.alpha ?? 1}"`;
}

function textStrokeAttributes(
  value: TextStyle["textStroke"],
  theme: ThemeContext,
): string {
  const outline = resolveTextStroke(theme, value);
  return outline === undefined ? "" : ` ${borderAttributes(outline)}`;
}

/** Font outlines use absolute M/L/Q/C/Z commands in an upward-positive coordinate system. */
function screenGlyphPath(glyph: PreviewGlyph): string {
  let position = 0;
  return glyph.path.replace(
    /([MLQCZ])|(-?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)/giu,
    (_, command: string | undefined, coordinate: string | undefined) => {
      if (command !== undefined) {
        position = 0;
        return command;
      }
      const value = Number(coordinate) * glyph.scale;
      return ` ${roundSvgNumber(position++ % 2 === 0 ? glyph.x + value : glyph.y - value)}`;
    },
  );
}

function renderGlyphPathSvg(
  glyph: PreviewGlyph,
  theme: ThemeContext,
  gradientPaint: GradientPaint,
): string {
  if (glyph.path === "") return "";
  const fill = textFillAttributes(glyph.color, theme, gradientPaint);
  const stroke = textStrokeAttributes(glyph.textStroke, theme);
  if (isTextGradient(glyph.color) || stroke !== "") {
    return `<path d="${screenGlyphPath(glyph)}" ${fill}${stroke}/>`;
  }
  return `<path d="${xmlEscape(glyph.path)}" ${fill} transform="translate(${glyph.x} ${glyph.y}) scale(${glyph.scale} ${-glyph.scale})"/>`;
}

function renderDecorationRectSvg(
  deco: PreviewDecoration,
  theme: ThemeContext,
  gradientPaint: GradientPaint,
): string {
  const fill = textFillAttributes(deco.color, theme, gradientPaint);
  const stroke = textStrokeAttributes(deco.textStroke, theme);
  return `<rect x="${roundSvgNumber(deco.x)}" y="${roundSvgNumber(deco.y)}" width="${roundSvgNumber(deco.width)}" height="${roundSvgNumber(deco.height)}" ${fill}${stroke}/>`;
}

/** Renders box-level positioned glyph outlines into SVG path fragments without importing textCapability. */
export function renderTextOutlinesSvg(options: {
  readonly paragraphs: readonly Paragraph[];
  readonly box: Rect;
  readonly theme: ThemeContext;
  readonly insets?: {
    readonly top: number;
    readonly right: number;
    readonly bottom: number;
    readonly left: number;
  };
  readonly verticalAlign?: TextStyle["verticalAlign"];
  readonly measuredLayout?: MeasuredTextLayout | undefined;
  readonly idPrefix?: string;
  readonly rotate?: number;
}): string {
  const { theme, idPrefix = "txt", rotate = 0, ...layoutOptions } = options;
  const lines = previewTextBoxOutlines(layoutOptions);
  const defs: string[] = [];
  // A gradient spans the laid-out text that shares the fill, including its decorations.
  const gradientBounds = new Map<
    string,
    { gradient: TextGradient; x1: number; y1: number; x2: number; y2: number }
  >();
  const includeGradientBounds = (
    color: RunStyle["color"],
    x1: number,
    y1: number,
    x2: number,
    y2: number,
  ): void => {
    if (!isTextGradient(color)) return;
    const key = JSON.stringify(color);
    const bounds = gradientBounds.get(key);
    if (bounds === undefined) {
      gradientBounds.set(key, { gradient: color, x1, y1, x2, y2 });
    } else {
      bounds.x1 = Math.min(bounds.x1, x1);
      bounds.y1 = Math.min(bounds.y1, y1);
      bounds.x2 = Math.max(bounds.x2, x2);
      bounds.y2 = Math.max(bounds.y2, y2);
    }
  };
  for (const line of lines) {
    for (const glyph of line.glyphs) {
      includeGradientBounds(
        glyph.color,
        glyph.x,
        glyph.y - glyph.ascent,
        glyph.x + glyph.advance,
        glyph.y + glyph.descent,
      );
    }
    for (const deco of line.decorations ?? []) {
      includeGradientBounds(
        deco.color,
        deco.x,
        deco.y,
        deco.x + deco.width,
        deco.y + deco.height,
      );
    }
  }
  const gradientIds = new Map<string, string>();
  for (const [key, { gradient, x1, y1, x2, y2 }] of gradientBounds) {
    const id = `${idPrefix}-text-fill-${gradientIds.size}`;
    gradientIds.set(key, id);
    defs.push(
      gradientDefSvg(
        id,
        resolveGradientSpec(theme, gradient, undefined, "style.color"),
        {
          x: x1,
          y: y1,
          width: Math.max(1, x2 - x1),
          height: Math.max(1, y2 - y1),
        },
      ),
    );
  }
  const gradientPaint: GradientPaint = (gradient) =>
    gradientIds.get(JSON.stringify(gradient))!;
  const shadowFilterIds = new Map<string, string>();
  let shadowIndex = 0;

  const filterIdForShadow = (
    rawShadow: Shadow | "none" | undefined,
  ): string | undefined => {
    const resolved = resolveTextShadowModel(theme, rawShadow);
    switch (resolved.kind) {
      case "none":
        return undefined;
      case "shadow": {
        const { shadow } = resolved;
        const rad = (shadow.angle * Math.PI) / 180;
        const worldDx = shadow.distance * Math.cos(rad);
        const worldDy = shadow.distance * Math.sin(rad);
        const rotRad = (-rotate * Math.PI) / 180;
        const localDx = worldDx * Math.cos(rotRad) - worldDy * Math.sin(rotRad);
        const localDy = worldDx * Math.sin(rotRad) + worldDy * Math.cos(rotRad);
        const sigma = shadow.blur / 2;
        const alpha = shadow.color.alpha ?? 1;
        const key = `${shadow.color.hex}:${roundSvgNumber(alpha)}:${roundSvgNumber(sigma)}:${roundSvgNumber(localDx)}:${roundSvgNumber(localDy)}`;
        const existing = shadowFilterIds.get(key);
        if (existing !== undefined) return existing;
        const id = `${idPrefix}-tshdw-${shadowIndex++}`;
        shadowFilterIds.set(key, id);
        const pad =
          shadow.blur * 3 + Math.abs(localDx) + Math.abs(localDy) + 64;
        const fx = roundSvgNumber(options.box.x - pad);
        const fy = roundSvgNumber(options.box.y - pad);
        const fw = roundSvgNumber(options.box.width + pad * 2);
        const fh = roundSvgNumber(options.box.height + pad * 2);
        defs.push(
          `<filter id="${id}" filterUnits="userSpaceOnUse" x="${fx}" y="${fy}" width="${fw}" height="${fh}"><feDropShadow dx="${roundSvgNumber(localDx)}" dy="${roundSvgNumber(localDy)}" stdDeviation="${roundSvgNumber(sigma)}" flood-color="#${shadow.color.hex}" flood-opacity="${roundSvgNumber(alpha)}"/></filter>`,
        );
        return id;
      }
    }
    return resolved satisfies never;
  };

  const parts: string[] = [];
  let activeFilter: string | undefined;
  let activeGroup: string[] = [];
  const flushGroup = (): void => {
    if (activeGroup.length === 0) return;
    const joined = activeGroup.join("");
    parts.push(
      activeFilter === undefined
        ? joined
        : `<g filter="url(#${activeFilter})">${joined}</g>`,
    );
    activeGroup = [];
  };
  const pushElement = (
    elementSvg: string,
    rawShadow: Shadow | "none" | undefined,
  ): void => {
    if (elementSvg === "") return;
    const filterId = filterIdForShadow(rawShadow);
    if (filterId !== activeFilter) {
      flushGroup();
      activeFilter = filterId;
    }
    activeGroup.push(elementSvg);
  };

  for (const line of lines) {
    for (const glyph of line.glyphs) {
      pushElement(
        renderGlyphPathSvg(glyph, theme, gradientPaint),
        glyph.textShadow,
      );
    }
    for (const deco of line.decorations ?? []) {
      pushElement(
        renderDecorationRectSvg(deco, theme, gradientPaint),
        deco.textShadow,
      );
    }
  }
  flushGroup();

  const defsXml = defs.length > 0 ? `<defs>${defs.join("")}</defs>` : "";
  return `${defsXml}${parts.join("")}`;
}

const alignF32Buf = new Float32Array(1);
const alignU32Buf = new Uint32Array(alignF32Buf.buffer);

function ceilFloat32ForOuterEmu(value: number): number {
  if (!(value > 0) || !Number.isFinite(value)) return value;
  alignF32Buf[0] = value;
  if (alignF32Buf[0] < value) {
    alignU32Buf[0] = alignU32Buf[0]! + 1;
  }
  return alignF32Buf[0];
}

/**
 * Aligns a measured inner text width upward to the smallest pixel value whose
 * outer `Math.round(outerPx * 9525)` minus emitted `lIns`/`rIns` EMU insets is
 * at least `Math.ceil(rawInnerWidthPx * 9525 - 1e-9)`, accounting for Yoga's
 * float32 rounding of both the inner width and horizontal padding insets.
 */
export function alignMeasuredTextWidthForOuterEmu(
  rawInnerWidthPx: number,
  leftInsetPx: number,
  rightInsetPx: number,
): number {
  const requiredInnerEmu = Math.max(
    0,
    Math.ceil(rawInnerWidthPx * 9525 - 1e-9),
  );
  const emittedInsetsEmu =
    Math.round(leftInsetPx * 9525) + Math.round(rightInsetPx * 9525);
  const requiredOuterEmu = requiredInnerEmu + emittedInsetsEmu;
  let candidate = Math.max(
    0,
    requiredOuterEmu / 9525 - leftInsetPx - rightInsetPx,
  );
  const leftF32 = Math.fround(leftInsetPx);
  const rightF32 = Math.fround(rightInsetPx);
  for (let step = 0; step < 8; step += 1) {
    const innerF32 = ceilFloat32ForOuterEmu(candidate);
    const okLeftFirst =
      Math.round(
        Math.fround(Math.fround(innerF32 + leftF32) + rightF32) * 9525,
      ) >= requiredOuterEmu;
    const okInsetsFirst =
      Math.round(
        Math.fround(Math.fround(leftF32 + rightF32) + innerF32) * 9525,
      ) >= requiredOuterEmu;
    const okF64 =
      Math.round((innerF32 + leftInsetPx + rightInsetPx) * 9525) >=
      requiredOuterEmu;
    if (okLeftFirst && okInsetsFirst && okF64) {
      return candidate;
    }
    alignF32Buf[0] = innerF32 === 0 ? 0 : innerF32;
    alignU32Buf[0] = alignU32Buf[0]! + 1;
    candidate = alignF32Buf[0]!;
  }
  return candidate;
}

/**
 * Applies outer-EMU width alignment to both `width` and `minContentWidth` of a
 * text layout measurement unless the solver requested an exact width.
 */
export function alignMeasuredTextWidthsForOuterEmu(
  measured: { readonly width: number; readonly minContentWidth: number },
  insets: { readonly left: number; readonly right: number },
  request: {
    readonly widthMode?: "at-most" | "exactly";
    readonly availableWidth?: number;
  },
): { readonly width: number; readonly minContentWidth: number } {
  if (request.widthMode === "exactly") {
    return { width: measured.width, minContentWidth: measured.minContentWidth };
  }
  const alignedWidth = alignMeasuredTextWidthForOuterEmu(
    measured.width,
    insets.left,
    insets.right,
  );
  const width =
    request.availableWidth !== undefined &&
    measured.width <= request.availableWidth &&
    alignedWidth > request.availableWidth
      ? request.availableWidth
      : alignedWidth;
  const minContentWidth = alignMeasuredTextWidthForOuterEmu(
    measured.minContentWidth,
    insets.left,
    insets.right,
  );
  return { width, minContentWidth };
}

/** Returns layout dimensions based on actual fonts and line breaking rules from normalized paragraphs. */
export function measureTextLayoutFromParagraphs(
  paragraphs: readonly Paragraph[],
  style: ResolvedTextStyle | TextStyle,
  availableWidth?: number,
): TextLayoutMeasurement {
  const measured = measureParagraphs(
    paragraphs,
    availableWidth ?? Number.POSITIVE_INFINITY,
  );
  const minContentWidth = Math.max(
    0,
    ...paragraphs.map(measureParagraphMinContentWidth),
  );
  let baseline: number | "unavailable" | undefined;
  if (style.verticalAlign === undefined || style.verticalAlign === "top") {
    if (paragraphs[0] === undefined) {
      baseline = undefined;
    } else {
      try {
        const val = paragraphBaseline(paragraphs[0]);
        baseline = val ?? "unavailable";
      } catch {
        baseline = "unavailable";
      }
    }
  }
  return {
    width: measured.width,
    height: measured.height,
    minContentWidth,
    minContentHeight: measured.height,
    ...(baseline === undefined ? {} : { baseline }),
  };
}

function bodyAnchor(verticalAlign: TextStyle["verticalAlign"]): string {
  return bodyAnchors[resolveVerticalAlign(verticalAlign)];
}

export function textInsets(
  value: unknown,
  placeholder?: PlaceholderResolutionContext,
): {
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly left: number;
} {
  if (placeholder === undefined) return parseTextInsets(value);
  const effective: Record<string, unknown> = {};
  const layers = [
    placeholder.masterPlaceholder?.style,
    placeholder.layoutPlaceholder?.style,
    record(value) ? value : undefined,
  ];
  for (const layer of layers) {
    if (layer === undefined) continue;
    for (const key of paddingStyleKeys) {
      if (hasLocalDeclaration(layer, key)) {
        if (key === "padding") {
          delete effective["paddingTop"];
          delete effective["paddingRight"];
          delete effective["paddingBottom"];
          delete effective["paddingLeft"];
        }
        effective[key] = layer[key];
      }
    }
  }
  return parseTextInsets(effective);
}

/** Parses text children, validates element structure, and resolves paragraphs and text styles once. */
export function parseTextContent(
  children: readonly unknown[],
  styleValue: unknown,
  theme: ThemeContext,
  fields: TextFieldContext = { slideNumber: 1 },
  label = "Text.style",
  placeholder?: PlaceholderResolutionContext,
  fullSlideStyle?: unknown,
  options?: { readonly allowParagraphMotion?: boolean },
): {
  readonly paragraphs: readonly Paragraph[];
  readonly paragraphMotions: readonly ParsedParagraphMotion[];
  readonly style: ResolvedTextStyle;
  readonly localBodyDeclared?: ReadonlySet<string>;
} {
  const allowParagraphMotion = options?.allowParagraphMotion === true;
  if (placeholder === undefined) {
    const style = readTextStyle(styleValue, label, theme);
    const { paragraphs, paragraphMotions } = normalizeParagraphs(
      children,
      style,
      theme,
      fields,
      undefined,
      undefined,
      allowParagraphMotion,
    );
    return { paragraphs, paragraphMotions, style };
  }
  const { style, localDeclaredStyle } = readPlaceholderTextStyle(
    styleValue,
    label,
    placeholder,
  );
  const fullRecord = record(fullSlideStyle) ? fullSlideStyle : undefined;
  const localBodyDeclared = localDeclaredKeySet(fullRecord, [
    "textWrap",
    "verticalAlign",
    ...paddingStyleKeys,
  ]);
  const { paragraphs, paragraphMotions } = normalizeParagraphs(
    children,
    style,
    placeholder.masterTheme,
    fields,
    placeholder,
    localDeclaredStyle,
    allowParagraphMotion,
  );
  return { paragraphs, paragraphMotions, style, localBodyDeclared };
}

export const parseTextParagraphs = parseTextContent;

function validateEmittableParagraphs(
  paragraphs: readonly Paragraph[],
  theme: ThemeContext,
): void {
  for (const paragraph of paragraphs) {
    if (paragraph.style.list?.type === "bullet") {
      escapedXml(paragraph.style.list.character ?? "•", "style.list.character");
    }
    if (paragraph.runs.length === 0) {
      escapedXml(
        fontFamilyValue(paragraph.endStyle.fontFamily).family,
        "style.fontFamily",
      );
      if (paragraph.endStyle.eastAsianFontFamily !== undefined) {
        escapedXml(
          fontFamilyValue(paragraph.endStyle.eastAsianFontFamily).family,
          "style.eastAsianFontFamily",
        );
      }
      if (paragraph.endStyle.lang !== undefined) {
        escapedXml(paragraph.endStyle.lang, "style.lang");
      }
      if (
        paragraph.endStyle.textShadow !== undefined &&
        paragraph.endStyle.textShadow !== "none"
      ) {
        textShadowXml(theme, paragraph.endStyle.textShadow);
      }
      centipoints(fontSizePoints(paragraph.endStyle.fontSize));
      continue;
    }
    for (const run of paragraph.runs) {
      escapedXml(run.text);
      escapedXml(
        fontFamilyValue(run.style.fontFamily).family,
        "style.fontFamily",
      );
      if (run.style.eastAsianFontFamily !== undefined) {
        escapedXml(
          fontFamilyValue(run.style.eastAsianFontFamily).family,
          "style.eastAsianFontFamily",
        );
      }
      if (run.style.lang !== undefined) {
        escapedXml(run.style.lang, "style.lang");
      }
      if (
        run.style.textShadow !== undefined &&
        run.style.textShadow !== "none"
      ) {
        textShadowXml(theme, run.style.textShadow);
      }
    }
  }
}

const TEXT_FIT_EPSILON = 0.01;

/** Computes tri-state TextMetrics from a resolved text body and its finalized available content dimensions. */
export function computeTextMetrics(
  resolved: Pick<ResolvedTextBody, "measuredLayout" | "unmeasuredIssues">,
  availableWidth: number,
  availableHeight: number,
): TextMetrics {
  const { missingResourceFonts, missingGlyphFonts, referencedFonts } =
    resolved.unmeasuredIssues;
  if (missingResourceFonts.length > 0) {
    return {
      status: "unmeasured",
      reason: "missing-font-resource",
      fonts: missingResourceFonts,
    };
  }
  if (missingGlyphFonts.length > 0) {
    return {
      status: "unmeasured",
      reason: "missing-glyphs",
      fonts: missingGlyphFonts,
    };
  }
  if (resolved.measuredLayout === undefined) {
    return {
      status: "unmeasured",
      reason: "missing-font-resource",
      fonts: referencedFonts,
    };
  }
  const available = {
    width: Math.max(0, availableWidth),
    height: Math.max(0, availableHeight),
  };
  const content = {
    width: resolved.measuredLayout.width,
    height: resolved.measuredLayout.height,
    lineCount: resolved.measuredLayout.paragraphs.reduce(
      (sum, paragraph) => sum + paragraph.lineCount,
      0,
    ),
  };
  const fits =
    content.width <= available.width + TEXT_FIT_EPSILON &&
    content.height <= available.height + TEXT_FIT_EPSILON;
  return {
    status: "measured",
    available,
    content,
    fits,
  };
}

function paragraphRunGroups(
  paragraphs: readonly Paragraph[],
): readonly (readonly Run[])[] {
  const runGroups = paragraphs.map((paragraph) =>
    paragraph.runs.length > 0
      ? paragraph.runs
      : [{ text: "", style: paragraph.endStyle }],
  );
  const listRunGroups = paragraphs.flatMap((paragraph) => {
    const list = paragraph.style.list;
    if (list === undefined) return [];
    const characters =
      list.type === "bullet" ? (list.character ?? "•") : "0123456789.";
    return [
      [
        {
          text: characters,
          style: paragraph.runs[0]?.style ?? paragraph.endStyle,
        },
      ],
    ];
  });
  return [...runGroups, ...listRunGroups];
}

function* prepareRunFonts(
  theme: ThemeContext,
  groups: readonly (readonly Run[])[],
): ResolveWork<void> {
  let needsVariablePrewarm = false;
  for (const runs of groups) {
    if (
      runs.some(
        ({ style }) =>
          namedFacePreparation(theme, style.fontFamily) ||
          namedFacePreparation(theme, style.eastAsianFontFamily),
      )
    ) {
      const segments = yield* segmentParagraph(
        runs.map((run) => ({
          text:
            displayedText(run) +
            (run.field?.type === "slidenum" ? "0123456789" : ""),
          style: run.style,
        })),
        theme,
      );
      for (const group of segments) {
        for (const { style } of group) yield* prepareNamedFace(theme, style);
      }
    }
    if (
      !needsVariablePrewarm &&
      !isHarfBuzzSubsetLoaded() &&
      runs.some(
        ({ style }) =>
          hasVariableFontFace(style.fontFamily) ||
          hasVariableFontFace(style.eastAsianFontFamily),
      )
    ) {
      needsVariablePrewarm = true;
    }
  }
  if (needsVariablePrewarm && !isHarfBuzzSubsetLoaded()) {
    yield (signal) => prewarmHarfBuzzSubset(signal);
  }
}

/** Prepare only named faces used by the normalized paragraphs, including generated list and field characters. */
export function* prepareParagraphFonts(
  theme: ThemeContext,
  paragraphs: readonly Paragraph[],
): ResolveWork<void> {
  yield* prepareRunFonts(theme, paragraphRunGroups(paragraphs));
}

/**
 * Resolves text layout, wrapping metrics, overset diagnostics, plain-text observations,
 * and font resource claims from pre-parsed paragraphs without assigning emit-only field IDs.
 */
export function resolveTextBody(
  rawParagraphs: readonly Paragraph[],
  style: ResolvedTextStyle | TextStyle,
  theme: ThemeContext,
  verticalAlign: TextStyle["verticalAlign"] = "top",
  layout?: TextLayoutRequest,
  destination: TextBodyDestination = "text-box",
  placeholderOptions?: {
    readonly isPlaceholder?: boolean;
    readonly localBodyDeclared?: ReadonlySet<string>;
    /**
     * Writes the body properties the way a bound placeholder inherits them, without
     * switching the paragraph emission to differential mode.
     */
    readonly inheritBodyProperties?: boolean;
  },
): ResolvedTextBody {
  // Materialize hanging-indent defaults on non-placeholder lists so emit and paint consume identical geometry,
  // while bound placeholders keep omitting marL/indent to preserve master/layout lstStyle inheritance.
  const paragraphs =
    placeholderOptions?.isPlaceholder === true
      ? rawParagraphs
      : rawParagraphs.map((paragraph) => {
          const metrics = computeDefaultListIndentMetrics(paragraph);
          return metrics === undefined
            ? paragraph
            : {
                ...paragraph,
                resolvedListIndent: {
                  marginLeft:
                    paragraph.style.marginLeft ?? metrics.contentIndent,
                  indent: paragraph.style.indent ?? -metrics.hangingIndent,
                },
              };
        });
  const {
    resourceClaims,
    fontUses,
    fontUsages,
    missingGlyphErrors,
    unmeasuredIssues,
  } = textResourceClaims(paragraphRunGroups(paragraphs));
  let measured: ReturnType<typeof measureParagraphs> | undefined;
  let measurementError: CapabilityError | undefined;
  if (layout !== undefined) {
    try {
      measured = measureParagraphs(
        paragraphs,
        layout.width === "max-content" ? Number.MAX_VALUE : layout.width,
      );
    } catch (error) {
      if (layout.contentSized === true) throw error;
      if (error instanceof CapabilityError) {
        measurementError = error;
      }
    }
  }
  if (layout?.contentSized === true && measured === undefined) {
    const missingFont =
      unmeasuredIssues.missingResourceFonts[0] ??
      unmeasuredIssues.referencedFonts[0];
    throw new CapabilityError(
      "font-measurement-unavailable",
      "Content-sized text is missing font metrics; pass fonts or a FontProvider via options.fonts, or use @officedk/pptxdk/node in Node.js",
      undefined,
      missingFont === undefined
        ? undefined
        : {
            font: missingFont,
            reason: "missing-resource",
          },
    );
  }
  const outputParagraphs =
    layout?.contentSized === true && measured !== undefined
      ? paragraphs.map((paragraph, index) =>
          paragraph.style.lineHeight !== undefined
            ? paragraph
            : {
                ...paragraph,
                style: {
                  ...paragraph.style,
                  lineHeight: measured.paragraphs[index]!.lineHeight,
                },
              },
        )
      : paragraphs;
  validateEmittableParagraphs(outputParagraphs, theme);
  const text = outputParagraphs
    .map(({ runs: paragraphRuns }) =>
      paragraphRuns.map(({ text: part }) => part).join(""),
    )
    .join("\n");
  const textMetrics =
    layout === undefined
      ? undefined
      : computeTextMetrics(
          {
            ...(measured === undefined ? {} : { measuredLayout: measured }),
            unmeasuredIssues,
          },
          layout.width === "max-content"
            ? (measured?.width ?? 0)
            : layout.width,
          layout.height ?? measured?.height ?? 0,
        );
  return {
    paragraphs: outputParagraphs,
    style,
    verticalAlign,
    ...(layout === undefined ? {} : { layout }),
    destination,
    ...(placeholderOptions?.isPlaceholder === true
      ? { isPlaceholder: true }
      : {}),
    ...(placeholderOptions?.inheritBodyProperties === true
      ? { inheritBodyProperties: true }
      : {}),
    ...(placeholderOptions?.localBodyDeclared === undefined
      ? {}
      : { localBodyDeclared: placeholderOptions.localBodyDeclared }),
    text,
    paragraphCount: outputParagraphs.length,
    resourceClaims,
    fontUses,
    fontUsages,
    ...(measured === undefined
      ? {}
      : {
          measurement: { width: measured.width, height: measured.height },
          measuredLayout: measured,
        }),
    ...(measurementError === undefined ? {} : { measurementError }),
    missingGlyphErrors,
    unmeasuredIssues,
    ...(textMetrics === undefined ? {} : { textMetrics }),
  };
}

/**
 * Emits PresentationML txBody XML and font embedding contributions from resolved text facts.
 * Preserves native paragraph/run structure without converting soft wraps into hard line breaks.
 */
export function emitTextBody(
  resolved: ResolvedTextBody,
  theme: ThemeContext,
  options: {
    readonly createFieldId?: () => string;
    readonly embedFonts?: FontEmbeddingMode;
  } = {},
): EmittedTextBody {
  const { createFieldId, embedFonts } = options;
  if (
    (embedFonts === "full" || embedFonts === "subset") &&
    resolved.missingGlyphErrors.length > 0
  ) {
    const issue = resolved.missingGlyphErrors[0]!;
    throw new CapabilityError("font-missing-glyph", issue.message, undefined, {
      font: issue.font,
      characters: issue.characters,
    });
  }
  const emittedParagraphs =
    createFieldId !== undefined
      ? resolved.paragraphs.map((paragraph) => ({
          ...paragraph,
          runs: paragraph.runs.map((run) =>
            run.field !== undefined
              ? {
                  ...run,
                  field: {
                    ...run.field,
                    id: createFieldId(),
                  },
                }
              : run,
          ),
        }))
      : resolved.paragraphs;
  const {
    style,
    verticalAlign,
    layout,
    destination,
    isPlaceholder,
    localBodyDeclared,
    inheritBodyProperties,
  } = resolved;
  const insetAttrs: string[] = [];
  for (const [side, key, attribute] of [
    ["left", "paddingLeft", "lIns"],
    ["top", "paddingTop", "tIns"],
    ["right", "paddingRight", "rIns"],
    ["bottom", "paddingBottom", "bIns"],
  ] as const) {
    if (
      localBodyDeclared === undefined ||
      localBodyDeclared.has("padding") ||
      localBodyDeclared.has(key)
    ) {
      insetAttrs.push(`${attribute}="${pxToEmu(layout?.insets?.[side] ?? 0)}"`);
    }
  }
  let xml: string;
  if (destination === "table-cell") {
    xml = `<a:txBody><a:bodyPr/><a:lstStyle/>${emittedParagraphs.map((paragraph) => paragraphXml(paragraph, theme)).join("")}</a:txBody>`;
  } else if (isPlaceholder || inheritBodyProperties === true) {
    const localBody = localBodyDeclared ?? new Set<string>();
    const bodyAttrs: string[] = [];
    if (localBody.has("textWrap")) {
      bodyAttrs.push(
        `wrap="${style.textWrap === "nowrap" ? "none" : "square"}"`,
      );
    }
    bodyAttrs.push(...insetAttrs);
    if (localBody.has("verticalAlign")) {
      bodyAttrs.push(
        `anchor="${bodyAnchor(style.verticalAlign ?? verticalAlign)}"`,
      );
    }
    const bodyPr =
      bodyAttrs.length === 0
        ? "<a:bodyPr/>"
        : `<a:bodyPr ${bodyAttrs.join(" ")}/>`;
    // A bound placeholder keeps the master list defaults; an inheriting body keeps its own
    // resolved run styles because its text body owns them.
    const differential = isPlaceholder === true;
    xml = `<p:txBody>${bodyPr}<a:lstStyle/>${emittedParagraphs.map((paragraph) => paragraphXml(paragraph, theme, differential)).join("")}</p:txBody>`;
  } else {
    const insetXml = insetAttrs.map((attr) => ` ${attr}`).join("");
    xml = `<p:txBody><a:bodyPr wrap="${style.textWrap === "nowrap" ? "none" : "square"}"${insetXml} anchor="${bodyAnchor(style.verticalAlign ?? verticalAlign)}"><a:noAutofit/></a:bodyPr><a:lstStyle/>${emittedParagraphs.map((paragraph) => paragraphXml(paragraph, theme)).join("")}</p:txBody>`;
  }
  return {
    xml,
    presentationContributions: fontPresentationContributions(
      resolved.fontUses,
      embedFonts,
    ),
  };
}

type ChartTextResult = {
  readonly xml: string;
  readonly customTextXml?: string;
  readonly text: string;
  readonly resourceClaims: readonly TextResourceClaim[];
  readonly fontUses: readonly FontEmbeddingUse[];
  readonly fontUsages: readonly CapabilityFontUsageClaim[];
  readonly missingGlyphErrors: readonly MissingGlyphIssue[];
};

/** Chart body rotation lives on DrawingML bodyPr; paragraph and run styles are handled by the shared text engine. */
export function chartTextBody(style: unknown): {
  textStyle: unknown;
  rotation?: number;
} {
  if (
    typeof style === "object" &&
    style !== null &&
    "rotation" in style &&
    typeof style.rotation === "number"
  ) {
    const { rotation, ...textStyle } = style;
    return { textStyle, rotation };
  }
  return { textStyle: style };
}

/** Generates shared font styles for native chart text and registers font claims based on actual categories, series, and label text. */
export function* writeChartTextProperties(
  styleValue: unknown,
  texts: readonly string[],
  label: string,
  theme: ThemeContext,
  customText?: string,
): ResolveWork<ChartTextResult> {
  const style = readTextStyle(
    chartTextBody(styleValue).textStyle,
    label,
    theme,
    true,
  );
  const runStyle: RunStyle = {
    fontFamily: style.fontFamily,
    ...(style.eastAsianFontFamily === undefined
      ? {}
      : { eastAsianFontFamily: style.eastAsianFontFamily }),
    fontSize: style.fontSize,
    fontWeight: style.fontWeight,
    fontStyle: style.fontStyle,
    color: style.color,
    themeFont: style.themeFont,
    ...(style.eastAsianThemeFont === undefined
      ? {}
      : { eastAsianThemeFont: style.eastAsianThemeFont }),
    letterSpacing: style.letterSpacing,
    textTransform: style.textTransform,
    textDecoration: style.textDecoration,
    textShadow: style.textShadow,
    textStroke: style.textStroke,
    lang: style.lang,
  };
  validateRunStyle(runStyle);
  const runGroups = texts.map((text) => [{ text, style: runStyle }]);
  if (runGroups.length > 0) {
    yield* prepareRunFonts(theme, runGroups);
  } else if (
    !isHarfBuzzSubsetLoaded() &&
    (hasVariableFontFace(runStyle.fontFamily) ||
      hasVariableFontFace(runStyle.eastAsianFontFamily))
  ) {
    yield (signal) => prewarmHarfBuzzSubset(signal);
  }
  for (const text of texts) escapedXml(text);
  const { resourceClaims, fontUses, fontUsages, missingGlyphErrors } =
    textResourceClaims(runGroups);
  const defaultProperties = runPropertiesXml(
    runStyle,
    "a:defRPr",
    theme,
    "chart-default",
  );
  const outputText = texts.join("\n");
  const lineSpacing = lineSpacingXml(style.lineHeight);
  const alignment = alignmentValue(style.align);
  const paragraphAlignment =
    alignment === undefined ? "" : ` algn="${alignment}"`;
  const spacingAfter =
    style.spacingAfter === undefined
      ? ""
      : `<a:spcAft><a:spcPts val="${spacingCentipoints(style.spacingAfter, "spacingAfter")}"/></a:spcAft>`;
  const endParaLang =
    runStyle.lang !== undefined
      ? ` lang="${escapedXml(runStyle.lang, "style.lang")}"`
      : "";
  const rotation = chartTextBody(styleValue).rotation;
  const body = `<a:bodyPr${rotation === undefined ? "" : ` rot="${Math.round(rotation * 60000)}"`} anchor="${bodyAnchor(style.verticalAlign)}"/><a:lstStyle/>`;
  const paragraphProperties = `<a:pPr${paragraphAlignment}>${lineSpacing}${spacingAfter}${defaultProperties}</a:pPr>`;
  const endParagraph = `<a:endParaRPr${endParaLang}/>`;
  let customTextXml: string | undefined;
  if (customText !== undefined) {
    const runProperties = runPropertiesXml(
      runStyle,
      "a:rPr",
      theme,
      "chart-default",
    );
    const paragraphs = customText
      .split("\n")
      .map(
        (line) =>
          `<a:p>${paragraphProperties}<a:r>${runProperties}<a:t>${escapedXml(line)}</a:t></a:r>${endParagraph}</a:p>`,
      )
      .join("");
    customTextXml = `<c:tx><c:rich>${body}${paragraphs}</c:rich></c:tx>`;
  }
  return {
    xml: `<c:txPr>${body}<a:p>${paragraphProperties}${endParagraph}</a:p></c:txPr>`,
    ...(customTextXml === undefined ? {} : { customTextXml }),
    text: outputText,
    resourceClaims,
    fontUses,
    fontUsages,
    missingGlyphErrors,
  };
}

/** Emits a native chart or axis title with actual run properties, not canvas text. */
export function* writeChartTitle(
  text: string,
  styleValue: unknown,
  label: string,
  theme: ThemeContext,
  rotationDegrees?: number,
): ResolveWork<ChartTextResult & { readonly titleTextXml: string }> {
  const style = readTextStyle(
    chartTextBody(styleValue).textStyle,
    label,
    theme,
  );
  const runStyle: RunStyle = {
    fontFamily: style.fontFamily,
    ...(style.eastAsianFontFamily === undefined
      ? {}
      : { eastAsianFontFamily: style.eastAsianFontFamily }),
    fontSize: style.fontSize,
    fontWeight: style.fontWeight,
    fontStyle: style.fontStyle,
    color: style.color,
    themeFont: style.themeFont,
    ...(style.eastAsianThemeFont === undefined
      ? {}
      : { eastAsianThemeFont: style.eastAsianThemeFont }),
    letterSpacing: style.letterSpacing,
    textTransform: style.textTransform,
    textDecoration: style.textDecoration,
    textShadow: style.textShadow,
    textStroke: style.textStroke,
    lang: style.lang,
  };
  validateRunStyle(runStyle);
  const escapedText = escapedXml(text);
  yield* prepareRunFonts(theme, [[{ text, style: runStyle }]]);
  const { resourceClaims, fontUses, fontUsages, missingGlyphErrors } =
    textResourceClaims([[{ text, style: runStyle }]]);
  const runProperties = runPropertiesXml(runStyle, "a:rPr", theme);
  const defaultProperties = runPropertiesXml(runStyle, "a:defRPr", theme);
  const lineSpacing = lineSpacingXml(style.lineHeight);
  const alignment = alignmentValue(style.align);
  const paragraphAlignment =
    alignment === undefined ? "" : ` algn="${alignment}"`;
  const spacingAfter =
    style.spacingAfter === undefined || style.spacingAfter === 0
      ? ""
      : `<a:spcAft><a:spcPts val="${spacingCentipoints(style.spacingAfter, "spacingAfter")}"/></a:spcAft>`;
  const endParaLang =
    runStyle.lang !== undefined
      ? ` lang="${escapedXml(runStyle.lang, "style.lang")}"`
      : "";
  rotationDegrees = chartTextBody(styleValue).rotation ?? rotationDegrees;
  const rotationAttr =
    rotationDegrees !== undefined && rotationDegrees !== 0
      ? ` rot="${Math.round(rotationDegrees * 60000)}"`
      : "";
  const bodyProperties = `<a:bodyPr${rotationAttr} anchor="${bodyAnchor(style.verticalAlign)}"/>`;
  return {
    titleTextXml: `<c:tx><c:rich>${bodyProperties}<a:lstStyle/><a:p><a:pPr${paragraphAlignment}>${lineSpacing}${spacingAfter}${defaultProperties}</a:pPr><a:r>${runProperties}<a:t>${escapedText}</a:t></a:r><a:endParaRPr${endParaLang}/></a:p></c:rich></c:tx>`,
    xml: `<c:txPr>${bodyProperties}<a:lstStyle/><a:p><a:pPr${paragraphAlignment}>${lineSpacing}${spacingAfter}${defaultProperties}</a:pPr><a:endParaRPr${endParaLang}/></a:p></c:txPr>`,
    text,
    resourceClaims,
    fontUses,
    fontUsages,
    missingGlyphErrors,
  };
}

/** Converts fixed pixel length into DrawingML EMU. */
export function textExtent(value: number, label: string): number {
  return pxToEmu(parseTextExtent(value, label));
}
