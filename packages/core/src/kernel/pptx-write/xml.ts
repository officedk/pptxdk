import {
  bytesSha256,
  resolveFontClassification,
  resolvePlaceholderBoxFromLayers,
  type NativePlaceholderRef,
} from "#/kernel/capability.ts";
import { paragraphIndentToEmu, pxToEmu } from "#/kernel/drawing-units.ts";
import type {
  ContentPlaceholderRole,
  HeaderFooter,
  LayoutPlaceholderSpec,
  MasterTextStyles,
  PlaceholderLevelStyle,
  PlaceholderListStyles,
} from "#/kernel/index.ts";
import { expandedSpacing } from "#/kernel/layout-protocol.ts";
import { shapeTreeXml } from "#/kernel/pptx-write/shape-tree.ts";
import {
  defaultColorMap,
  isFont,
  isTextGradient,
  type BorderValue,
  type TextFillValue,
  nativeColorSlots,
  schemeColorSlots,
  type ColorMap,
  type ColorMapOverride,
  type Font,
  type FontFaceStyle,
  type FontSize,
  type LineHeight,
  type FormatColorTransform,
  type FormatEffectStyle,
  type FormatFillStyle,
  type FormatLineStyle,
  type FormatScheme,
  type NativeColorSlot,
  type ResolvedColor,
  type ResolvedThemeFont,
  type TextAlignment,
  type TextStyle,
  type Theme,
  type ThemeContext,
  type ThemeOverride,
  themeContextOverride,
} from "#/kernel/theme.ts";
import type {
  EmittedSlideLayoutSpec,
  EmittedSlideMasterSpec,
} from "#/kernel/types.ts";

export { paragraphIndentToEmu, pxToEmu };

export function assertXml10Characters(value: string): void {
  for (const character of value) {
    const codePoint = character.codePointAt(0);
    if (
      codePoint !== undefined &&
      codePoint !== 0x9 &&
      codePoint !== 0xa &&
      codePoint !== 0xd &&
      (codePoint < 0x20 ||
        (codePoint >= 0xd800 && codePoint <= 0xdfff) ||
        codePoint === 0xfffe ||
        codePoint === 0xffff)
    ) {
      throw new Error("String contains characters not allowed in XML 1.0");
    }
  }
}

export function xmlEscape(value: string): string {
  assertXml10Characters(value);
  // XML normalizes raw whitespace in attributes; character references preserve identity values.
  return value
    .replace(/&/gu, "&amp;")
    .replace(/</gu, "&lt;")
    .replace(/>/gu, "&gt;")
    .replace(/"/gu, "&quot;")
    .replace(/'/gu, "&apos;")
    .replace(/\r/gu, "&#xD;")
    .replace(/\n/gu, "&#xA;")
    .replace(/\t/gu, "&#x9;");
}

export function xmlDocument(body: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${body}`;
}

const nativeSchemeReference: Record<NativeColorSlot, string> = {
  dk1: "tx1",
  lt1: "bg1",
  dk2: "tx2",
  lt2: "bg2",
  accent1: "accent1",
  accent2: "accent2",
  accent3: "accent3",
  accent4: "accent4",
  accent5: "accent5",
  accent6: "accent6",
  hlink: "hlink",
  folHlink: "folHlink",
};

/** Write native theme colors as schemeClr and literal colors as srgbClr. */
export function resolvedColorXml(value: ResolvedColor): string {
  const children = [
    value.lumMod === undefined
      ? ""
      : `<a:lumMod val="${Math.round(value.lumMod * 100000)}"/>`,
    value.lumOff === undefined
      ? ""
      : `<a:lumOff val="${Math.round(value.lumOff * 100000)}"/>`,
    value.alpha === undefined
      ? ""
      : `<a:alpha val="${Math.round(value.alpha * 100000)}"/>`,
  ].join("");
  const schemeVal =
    value.scheme ??
    (value.slot === undefined ? undefined : nativeSchemeReference[value.slot]);
  const element = schemeVal === undefined ? "srgbClr" : "schemeClr";
  const color = schemeVal ?? value.hex;
  return children === ""
    ? `<a:${element} val="${color}"/>`
    : `<a:${element} val="${color}">${children}</a:${element}>`;
}

export const namespaces = {
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  p: "http://schemas.openxmlformats.org/presentationml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  relationships: "http://schemas.openxmlformats.org/package/2006/relationships",
  contentTypes: "http://schemas.openxmlformats.org/package/2006/content-types",
} as const;

function normalizedHex6(color: string, label: string): string {
  const trimmed = color.trim();
  const six = /^#[0-9a-f]{3}$/iu.test(trimmed)
    ? trimmed
        .slice(1)
        .split("")
        .map((c) => c + c)
        .join("")
    : /^#[0-9a-f]{6}$/iu.test(trimmed)
      ? trimmed.slice(1)
      : undefined;
  if (six === undefined) {
    throw new Error(`${label} must be a #RRGGBB color`);
  }
  return six.toUpperCase();
}

function colorSchemeXml(
  name: string,
  colors: Readonly<Record<NativeColorSlot, string>>,
): string {
  return `<a:clrScheme name="${xmlEscape(name)}">${nativeColorSlots
    .map((slot) => {
      const hex = normalizedHex6(colors[slot], `Theme.colors.${slot}`);
      return `<a:${slot}><a:srgbClr val="${hex}"/></a:${slot}>`;
    })
    .join("")}</a:clrScheme>`;
}

function fontClassificationAttrs(
  fontValue: Font | undefined,
  weight?: number,
  faceStyle?: FontFaceStyle,
): string {
  if (fontValue === undefined) return "";
  const cls = resolveFontClassification(fontValue, weight, faceStyle);
  if (cls === undefined) return "";
  const panoseAttr = cls.panose === undefined ? "" : ` panose="${cls.panose}"`;
  return `${panoseAttr} pitchFamily="${cls.pitchFamily}"`;
}

function fontSchemeXml(
  name: string,
  majorValue: Theme["fonts"]["major"],
  minorValue: Theme["fonts"]["minor"],
  majorEastAsianValue?: Theme["fonts"]["majorEastAsian"],
  minorEastAsianValue?: Theme["fonts"]["minorEastAsian"],
): string {
  const effectiveMajorEa = majorEastAsianValue ?? majorValue;
  const effectiveMinorEa = minorEastAsianValue ?? minorValue;
  const major = isFont(majorValue) ? majorValue.family : majorValue;
  const minor = isFont(minorValue) ? minorValue.family : minorValue;
  const majorEa = isFont(effectiveMajorEa)
    ? effectiveMajorEa.family
    : effectiveMajorEa;
  const minorEa = isFont(effectiveMinorEa)
    ? effectiveMinorEa.family
    : effectiveMinorEa;
  const majorEscaped = xmlEscape(major);
  const minorEscaped = xmlEscape(minor);
  const majorEaEscaped = xmlEscape(majorEa);
  const minorEaEscaped = xmlEscape(minorEa);
  const majorAttrs = fontClassificationAttrs(
    isFont(majorValue) ? majorValue : undefined,
  );
  const minorAttrs = fontClassificationAttrs(
    isFont(minorValue) ? minorValue : undefined,
  );
  const majorEaAttrs = fontClassificationAttrs(
    isFont(effectiveMajorEa) ? effectiveMajorEa : undefined,
  );
  const minorEaAttrs = fontClassificationAttrs(
    isFont(effectiveMinorEa) ? effectiveMinorEa : undefined,
  );
  return `<a:fontScheme name="${xmlEscape(name)}"><a:majorFont><a:latin typeface="${majorEscaped}"${majorAttrs}/><a:ea typeface="${majorEaEscaped}"${majorEaAttrs}/><a:cs typeface="${majorEscaped}"/></a:majorFont><a:minorFont><a:latin typeface="${minorEscaped}"${minorAttrs}/><a:ea typeface="${minorEaEscaped}"${minorEaAttrs}/><a:cs typeface="${minorEscaped}"/></a:minorFont></a:fontScheme>`;
}

function formatColorTransformXml(transform: FormatColorTransform): string {
  const mods = [
    transform.tint === undefined
      ? ""
      : `<a:tint val="${Math.round(transform.tint * 100_000)}"/>`,
    transform.shade === undefined
      ? ""
      : `<a:shade val="${Math.round(transform.shade * 100_000)}"/>`,
    transform.satMod === undefined
      ? ""
      : `<a:satMod val="${Math.round(transform.satMod * 100_000)}"/>`,
    transform.lumMod === undefined
      ? ""
      : `<a:lumMod val="${Math.round(transform.lumMod * 100_000)}"/>`,
    transform.lumOff === undefined
      ? ""
      : `<a:lumOff val="${Math.round(transform.lumOff * 100_000)}"/>`,
    transform.alpha === undefined
      ? ""
      : `<a:alpha val="${Math.round(transform.alpha * 100_000)}"/>`,
  ].join("");
  if (transform.color.startsWith("#")) {
    const hex = normalizedHex6(transform.color, "FormatScheme color");
    return mods === ""
      ? `<a:srgbClr val="${hex}"/>`
      : `<a:srgbClr val="${hex}">${mods}</a:srgbClr>`;
  }
  return mods === ""
    ? `<a:schemeClr val="${xmlEscape(transform.color)}"/>`
    : `<a:schemeClr val="${xmlEscape(transform.color)}">${mods}</a:schemeClr>`;
}

function formatFillStyleXml(fill: FormatFillStyle): string {
  if (fill.kind === "none") return "<a:noFill/>";
  if (fill.kind === "solid") {
    return `<a:solidFill>${formatColorTransformXml(fill.color)}</a:solidFill>`;
  }
  const rotAttr =
    fill.rotWithShape === undefined
      ? ""
      : ` rotWithShape="${fill.rotWithShape ? "1" : "0"}"`;
  const stops = fill.stops
    .map(
      (stop) =>
        `<a:gs pos="${Math.round(stop.position * 100_000)}">${formatColorTransformXml(stop.color)}</a:gs>`,
    )
    .join("");
  const linXml =
    fill.linear === undefined
      ? ""
      : `<a:lin ang="${Math.round(fill.linear.angle * 60_000)}"${
          fill.linear.scaled === undefined
            ? ""
            : ` scaled="${fill.linear.scaled ? "1" : "0"}"`
        }/>`;
  const pathXml =
    fill.path === undefined
      ? ""
      : `<a:path path="${fill.path.shape}">${
          fill.path.fillToRect === undefined
            ? ""
            : `<a:fillToRect l="${Math.round(fill.path.fillToRect.l * 100_000)}" t="${Math.round(fill.path.fillToRect.t * 100_000)}" r="${Math.round(fill.path.fillToRect.r * 100_000)}" b="${Math.round(fill.path.fillToRect.b * 100_000)}"/>`
        }</a:path>`;
  // EG_ShadeProperties is an xsd:choice, so a gradient may persist at most one shade form.
  // Schema validation rejects mixed declarations; this guard also keeps recovered import data valid.
  const shadeXml = linXml !== "" ? linXml : pathXml;
  return `<a:gradFill${rotAttr}><a:gsLst>${stops}</a:gsLst>${shadeXml}</a:gradFill>`;
}

function formatLineStyleXml(line: FormatLineStyle): string {
  const attrs = [
    line.widthEmu === undefined ? ' w="6350"' : ` w="${line.widthEmu}"`,
    line.cap === undefined ? "" : ` cap="${line.cap}"`,
    line.compound === undefined ? "" : ` cmpd="${line.compound}"`,
    line.align === undefined ? "" : ` algn="${line.align}"`,
  ].join("");
  const fill =
    line.fill === undefined
      ? `<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>`
      : formatFillStyleXml(line.fill);
  const dash =
    line.dash === undefined
      ? ""
      : `<a:prstDash val="${xmlEscape(line.dash)}"/>`;
  return `<a:ln${attrs}>${fill}${dash}</a:ln>`;
}

function positiveFixedAngleUnits(angleDegrees: number): number {
  return Math.round((((angleDegrees % 360) + 360) % 360) * 60_000) % 21_600_000;
}

function formatEffectStyleXml(effect: FormatEffectStyle): string {
  if (effect.shadow === undefined) {
    return "<a:effectStyle><a:effectLst/></a:effectStyle>";
  }
  const blur = Math.round((effect.shadow.blur ?? 0) * 12_700);
  const dist = Math.round((effect.shadow.distance ?? 0) * 12_700);
  const dir = positiveFixedAngleUnits(effect.shadow.angle ?? 0);
  const color =
    typeof effect.shadow.color === "string" &&
    effect.shadow.color.startsWith("#")
      ? `<a:srgbClr val="${normalizedHex6(effect.shadow.color, "shadow.color")}"/>`
      : '<a:srgbClr val="000000"><a:alpha val="38000"/></a:srgbClr>';
  return `<a:effectStyle><a:effectLst><a:outerShdw blurRad="${blur}" dist="${dist}" dir="${dir}" rotWithShape="0">${color}</a:outerShdw></a:effectLst></a:effectStyle>`;
}

function padFormatStyleXmlList(
  entries: readonly string[],
  fallbackXml: string,
): string {
  const padded = [...entries];
  while (padded.length < 3) {
    padded.push(fallbackXml);
  }
  return padded.join("");
}

function formatSchemeXml(scheme?: FormatScheme): string {
  const fill = `<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>`;
  const line = `<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>`;
  const effect = `<a:effectStyle><a:effectLst/></a:effectStyle>`;
  if (scheme === undefined) {
    return `<a:fmtScheme name="Office"><a:fillStyleLst>${fill}${fill}${fill}</a:fillStyleLst><a:lnStyleLst>${line}${line}${line}</a:lnStyleLst><a:effectStyleLst>${effect}${effect}${effect}</a:effectStyleLst><a:bgFillStyleLst>${fill}${fill}${fill}</a:bgFillStyleLst></a:fmtScheme>`;
  }
  const fillList = padFormatStyleXmlList(
    (scheme.fillStyles ?? []).map(formatFillStyleXml),
    fill,
  );
  const lnList = padFormatStyleXmlList(
    (scheme.lineStyles ?? []).map(formatLineStyleXml),
    line,
  );
  const effList = padFormatStyleXmlList(
    (scheme.effectStyles ?? []).map(formatEffectStyleXml),
    effect,
  );
  const bgList = padFormatStyleXmlList(
    (scheme.bgFillStyles ?? []).map(formatFillStyleXml),
    fill,
  );
  return `<a:fmtScheme name="${xmlEscape(scheme.name ?? "Office")}"><a:fillStyleLst>${fillList}</a:fillStyleLst><a:lnStyleLst>${lnList}</a:lnStyleLst><a:effectStyleLst>${effList}</a:effectStyleLst><a:bgFillStyleLst>${bgList}</a:bgFillStyleLst></a:fmtScheme>`;
}

/**
 * Serializes a resolved deck or master theme as a native theme part.
 */
export function themeXml(value: Theme): string {
  const name = xmlEscape(value.name);
  const colors = colorSchemeXml(value.name, value.colors);
  const fonts = fontSchemeXml(
    value.name,
    value.fonts.major,
    value.fonts.minor,
    value.fonts.majorEastAsian,
    value.fonts.minorEastAsian,
  );
  const format = formatSchemeXml(value.formatScheme);
  return xmlDocument(
    `<a:theme xmlns:a="${namespaces.a}" name="${name}"><a:themeElements>${colors}${fonts}${format}</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`,
  );
}

function fontSizeCentipoints(value: FontSize): number {
  if (typeof value === "string" && value.endsWith("pt")) {
    return Math.round(Number(value.slice(0, -2)) * 100);
  }
  if (typeof value === "string" && value.endsWith("px")) {
    return Math.round(Number(value.slice(0, -2)) * 75);
  }
  return Math.round(Number(value) * 75);
}

function lengthCentipoints(value: FontSize): number {
  if (typeof value === "string" && value.endsWith("pt")) {
    return Math.round(Number(value.slice(0, -2)) * 100);
  }
  if (typeof value === "string" && value.endsWith("px")) {
    return Math.round(Number(value.slice(0, -2)) * 75);
  }
  return Math.round(Number(value) * 75);
}

const ooxmlTextAlignments = {
  left: "l",
  center: "ctr",
  right: "r",
  justify: "just",
} as const satisfies Readonly<Record<TextAlignment, string>>;

function ooxmlAlign(value: TextAlignment): string {
  return ooxmlTextAlignments[value];
}

const ooxmlTextAnchors = {
  top: "t",
  middle: "ctr",
  bottom: "b",
} as const satisfies Readonly<
  Record<NonNullable<TextStyle["verticalAlign"]>, string>
>;

function ooxmlAnchor(value: NonNullable<TextStyle["verticalAlign"]>): string {
  return ooxmlTextAnchors[value];
}

export function placeholderRefXml(ref: NativePlaceholderRef): string {
  const attrs: string[] = [];
  if (ref.type !== "content") {
    attrs.push(`type="${xmlEscape(ref.type)}"`);
  }
  const size = ref.size;
  if (size !== undefined) attrs.push(`sz="${xmlEscape(size)}"`);
  if (ref.orient !== undefined) attrs.push(`orient="${xmlEscape(ref.orient)}"`);
  if (ref.idx !== undefined) attrs.push(`idx="${ref.idx}"`);
  if (ref.hasCustomPrompt === true) attrs.push('hasCustomPrompt="1"');
  return `<p:ph${attrs.length === 0 ? "" : ` ${attrs.join(" ")}`}/>`;
}

/** Writes the text fill choice for DrawingML character properties. */
export function textFillXml(
  theme: ThemeContext,
  value: TextFillValue | ResolvedColor,
): string {
  if (!isTextGradient(value)) {
    const color =
      typeof value === "object" && "hex" in value
        ? value
        : theme.resolveColor(value);
    return `<a:solidFill>${resolvedColorXml(color)}</a:solidFill>`;
  }
  const stops = value.stops
    .map(
      (stop) =>
        `<a:gs pos="${Math.round(stop.position * 100000)}">${resolvedColorXml(theme.resolveColor(stop.color))}</a:gs>`,
    )
    .join("");
  const geometry =
    value.type === "linear-gradient"
      ? `<a:lin ang="${positiveFixedAngleUnits(value.angle - 90)}" scaled="0"/>`
      : '<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>';
  return `<a:gradFill rotWithShape="1"><a:gsLst>${stops}</a:gsLst>${geometry}</a:gradFill>`;
}

/** Explicit no-fill lines clear an inherited glyph outline. */
export function textStrokeXml(
  theme: ThemeContext,
  value: BorderValue | undefined,
): string {
  if (value === undefined) return "";
  if (value === "none" || value.width === 0) return "<a:ln><a:noFill/></a:ln>";
  const dash =
    value.style === "dashed"
      ? "dash"
      : value.style === "dotted"
        ? "sysDot"
        : undefined;
  return `<a:ln w="${pxToEmu(value.width ?? 1)}"><a:solidFill>${resolvedColorXml(theme.resolveColor(value.color))}</a:solidFill>${dash === undefined ? "" : `<a:prstDash val="${dash}"/>`}</a:ln>`;
}

/** A declared single-slot decoration replaces both inherited DrawingML axes. */
export function textDecorationAttributes(
  value: PlaceholderLevelStyle["textDecoration"],
): string[] {
  switch (value) {
    case undefined:
      return [];
    case "underline":
      return ['u="sng"', 'strike="noStrike"'];
    case "line-through":
      return ['u="none"', 'strike="sngStrike"'];
    case "none":
      return ['u="none"', 'strike="noStrike"'];
  }
  throw new Error(
    `Unsupported text decoration: ${String(value satisfies never)}`,
  );
}

/**
 * Resolves the East Asian typeface a master text-style level persists for its Latin face.
 *
 * An effective theme slot keeps its `+mj-ea`/`+mn-ea` reference so it follows the theme part,
 * which mirrors the Latin face when no distinct East Asian face is declared. A literal Latin
 * face follows the declared East Asian slot when the theme names one and otherwise mirrors the
 * literal Latin face, matching the ordinary text run writer.
 */
function levelEastAsianTypeface(
  themeContext: ThemeContext,
  resolvedLatin: ResolvedThemeFont,
): string {
  const slot = resolvedLatin.themeFont ?? "minor";
  const themeReference = slot === "major" ? "+mj-ea" : "+mn-ea";
  if (resolvedLatin.themeFont !== undefined) return themeReference;
  const eastAsianKey = slot === "major" ? "majorEastAsian" : "minorEastAsian";
  const override = themeContextOverride(themeContext);
  if (
    override?.fonts?.[eastAsianKey] !== undefined ||
    themeContext.theme.fonts[eastAsianKey] !== undefined
  ) {
    return themeReference;
  }
  return resolvedLatin.family;
}

function levelDefRPrXml(
  style: PlaceholderLevelStyle,
  themeContext: ThemeContext,
  materializeEastAsian: boolean,
): string {
  const attrs: string[] = [];
  if (style.lang !== undefined) attrs.push(`lang="${xmlEscape(style.lang)}"`);
  if (style.fontSize !== undefined) {
    attrs.push(`sz="${fontSizeCentipoints(style.fontSize)}"`);
  }
  if (style.fontWeight !== undefined) {
    const bold =
      style.fontWeight === "bold" ||
      (typeof style.fontWeight === "number" && style.fontWeight >= 600);
    attrs.push(`b="${bold ? 1 : 0}"`);
  }
  if (style.fontStyle !== undefined) {
    attrs.push(`i="${style.fontStyle === "italic" ? 1 : 0}"`);
  }
  attrs.push(...textDecorationAttributes(style.textDecoration));
  if (style.textTransform === "uppercase") attrs.push('cap="all"');
  if (style.letterSpacing !== undefined) {
    attrs.push(`spc="${Math.round(style.letterSpacing * 75)}"`);
  }

  const fillXml =
    style.color === undefined ? "" : textFillXml(themeContext, style.color);
  const strokeXml = textStrokeXml(themeContext, style.textStroke);
  let effectXml = "";
  if (style.textShadow === "none") {
    effectXml = "<a:effectLst/>";
  } else if (style.textShadow !== undefined) {
    const blur = pxToEmu(style.textShadow.blur ?? 4);
    const dist = pxToEmu(style.textShadow.distance ?? 0);
    const dir = positiveFixedAngleUnits(style.textShadow.angle ?? 90);
    const shadowColor = themeContext.resolveColor(
      style.textShadow.color ?? { color: "#000000", alpha: 0.35 },
    );
    effectXml = `<a:effectLst><a:outerShdw blurRad="${blur}" dist="${dist}" dir="${dir}" algn="ctr" rotWithShape="0">${resolvedColorXml(shadowColor)}</a:outerShdw></a:effectLst>`;
  }
  let fontXml = "";
  if (
    style.fontFamily !== undefined ||
    style.eastAsianFontFamily !== undefined
  ) {
    const weight =
      style.fontWeight === "bold"
        ? 700
        : style.fontWeight === "normal"
          ? 400
          : typeof style.fontWeight === "number"
            ? style.fontWeight
            : 400;
    const latinPart = (() => {
      if (style.fontFamily === undefined) return "";
      const resolved = themeContext.resolveFont(style.fontFamily);
      const clsAttrs =
        resolved.themeFont === undefined
          ? fontClassificationAttrs(resolved.font, weight, style.fontStyle)
          : "";
      const latin =
        resolved.themeFont === "major"
          ? "+mj-lt"
          : resolved.themeFont === "minor"
            ? "+mn-lt"
            : resolved.family;
      return `<a:latin typeface="${xmlEscape(latin)}"${clsAttrs}/>`;
    })();
    const eaPart = (() => {
      if (style.eastAsianFontFamily !== undefined) {
        const resolvedEa = themeContext.resolveEastAsianFont(
          style.eastAsianFontFamily,
        );
        const clsAttrs =
          resolvedEa.themeFont === undefined
            ? fontClassificationAttrs(resolvedEa.font, weight, style.fontStyle)
            : "";
        const ea =
          resolvedEa.themeFont === "major"
            ? "+mj-ea"
            : resolvedEa.themeFont === "minor"
              ? "+mn-ea"
              : resolvedEa.family;
        return `<a:ea typeface="${xmlEscape(ea)}"${clsAttrs}/>`;
      }
      // A root level that declares only the Latin face still materializes the East Asian slot
      // the same way ordinary text runs do, so external engines never fall back to their own
      // default. Lower levels keep inheriting the face declared above them.
      if (!materializeEastAsian || style.fontFamily === undefined) return "";
      const resolved = themeContext.resolveFont(style.fontFamily);
      const ea = levelEastAsianTypeface(themeContext, resolved);
      return `<a:ea typeface="${xmlEscape(ea)}"/>`;
    })();
    const csPart = (() => {
      if (style.fontFamily === undefined) return "";
      const resolved = themeContext.resolveFont(style.fontFamily);
      const cs =
        resolved.themeFont === "major"
          ? "+mj-cs"
          : resolved.themeFont === "minor"
            ? "+mn-cs"
            : resolved.family;
      return `<a:cs typeface="${xmlEscape(cs)}"/>`;
    })();
    fontXml = `${latinPart}${eaPart}${csPart}`;
  }
  if (
    attrs.length === 0 &&
    fillXml === "" &&
    strokeXml === "" &&
    effectXml === "" &&
    fontXml === ""
  )
    return "";
  const attrText = attrs.length === 0 ? "" : ` ${attrs.join(" ")}`;
  const inner = `${strokeXml}${fillXml}${effectXml}${fontXml}`;
  return inner === ""
    ? `<a:defRPr${attrText}/>`
    : `<a:defRPr${attrText}>${inner}</a:defRPr>`;
}

function levelLineSpacingXml(value: LineHeight | undefined): string {
  if (value === undefined) return "";
  if (typeof value === "string" && value.endsWith("%")) {
    const val = Math.round(Number(value.slice(0, -1)) * 1000);
    return `<a:lnSpc><a:spcPct val="${val}"/></a:lnSpc>`;
  }
  return `<a:lnSpc><a:spcPts val="${lengthCentipoints(value as FontSize)}"/></a:lnSpc>`;
}

function levelParagraphPropertiesXml(
  tagName: string,
  level: PlaceholderLevelStyle,
  themeContext: ThemeContext,
  materializeEastAsian: boolean,
): string {
  const attrs: string[] = [];
  if (level.marginLeft !== undefined) {
    attrs.push(`marL="${paragraphIndentToEmu(level.marginLeft)}"`);
  }
  if (level.indent !== undefined) {
    attrs.push(`indent="${paragraphIndentToEmu(level.indent)}"`);
  }
  if (level.align !== undefined) {
    attrs.push(`algn="${ooxmlAlign(level.align)}"`);
  }
  const spcBef =
    level.spacingBefore === undefined
      ? ""
      : `<a:spcBef><a:spcPts val="${Math.round(level.spacingBefore * 75)}"/></a:spcBef>`;
  const lnSpc = levelLineSpacingXml(level.lineHeight);
  const spcAft =
    level.spacingAfter === undefined
      ? ""
      : `<a:spcAft><a:spcPts val="${Math.round(level.spacingAfter * 75)}"/></a:spcAft>`;
  let listXml = "";
  if (level.list !== undefined) {
    if (level.list.type === "bullet") {
      listXml = `<a:buChar char="${xmlEscape(level.list.character ?? "•")}"/>`;
    } else {
      listXml = `<a:buAutoNum type="${level.list.style ?? "arabicPeriod"}"${level.list.startAt === undefined ? "" : ` startAt="${level.list.startAt}"`}/>`;
    }
  }
  const defRPr = levelDefRPrXml(level, themeContext, materializeEastAsian);
  const children = `${lnSpc}${spcBef}${spcAft}${listXml}${defRPr}`;
  if (attrs.length === 0 && children === "") return "";
  const attrText = attrs.length === 0 ? "" : ` ${attrs.join(" ")}`;
  return children === ""
    ? `<${tagName}${attrText}/>`
    : `<${tagName}${attrText}>${children}</${tagName}>`;
}

function listStylesInnerXml(
  styles: PlaceholderListStyles | undefined,
  themeContext: ThemeContext,
  materializeEastAsian: boolean,
): string {
  if (styles === undefined) return "";
  const parts: string[] = [];
  for (const levelNumber of [1, 2, 3, 4, 5, 6, 7, 8, 9] as const) {
    const entry = styles[levelNumber];
    if (entry === undefined) continue;
    const xml = levelParagraphPropertiesXml(
      `a:lvl${levelNumber}pPr`,
      entry,
      themeContext,
      materializeEastAsian,
    );
    if (xml !== "") parts.push(xml);
  }
  return parts.join("");
}

function styleAsLevel1(
  style: LayoutPlaceholderSpec["style"],
): PlaceholderLevelStyle | undefined {
  if (style === undefined) return undefined;
  const lvl: Record<string, unknown> = {};
  for (const key of [
    "fontFamily",
    "eastAsianFontFamily",
    "fontSize",
    "fontWeight",
    "fontStyle",
    "color",
    "letterSpacing",
    "textTransform",
    "textDecoration",
    "textShadow",
    "textStroke",
    "lang",
    "lineHeight",
    "align",
    "spacingAfter",
  ] as const) {
    if (style[key] !== undefined) lvl[key] = style[key];
  }
  return Object.keys(lvl).length === 0 ? undefined : lvl;
}

function placeholderBodyPrXml(
  style: LayoutPlaceholderSpec["style"],
  isMaster: boolean,
): string {
  const attrs: string[] = [];
  if (style?.textWrap !== undefined) {
    attrs.push(`wrap="${style.textWrap === "nowrap" ? "none" : "square"}"`);
  } else if (isMaster) {
    // A master root placeholder fixes the wrap mode so external engines never apply their own default.
    attrs.push('wrap="square"');
  }
  const padding = expandedSpacing(style ?? {}, "padding");
  // A master defines the initial insets. Layout overrides leave inherited sides absent.
  const writeAllInsets = isMaster || style?.padding !== undefined;
  if (writeAllInsets || style?.paddingLeft !== undefined)
    attrs.push(`lIns="${pxToEmu(padding.left)}"`);
  if (writeAllInsets || style?.paddingTop !== undefined)
    attrs.push(`tIns="${pxToEmu(padding.top)}"`);
  if (writeAllInsets || style?.paddingRight !== undefined)
    attrs.push(`rIns="${pxToEmu(padding.right)}"`);
  if (writeAllInsets || style?.paddingBottom !== undefined)
    attrs.push(`bIns="${pxToEmu(padding.bottom)}"`);
  if (style?.verticalAlign !== undefined) {
    attrs.push(`anchor="${ooxmlAnchor(style.verticalAlign)}"`);
  } else if (isMaster) {
    // A master root placeholder fixes the vertical anchor for the same reason.
    attrs.push('anchor="t"');
  }
  return attrs.length === 0 ? "<a:bodyPr/>" : `<a:bodyPr ${attrs.join(" ")}/>`;
}

function placeholderShapesXml(
  placeholders:
    | Readonly<Record<string, LayoutPlaceholderSpec<ContentPlaceholderRole>>>
    | undefined,
  themeContext: ThemeContext,
  isMaster: boolean,
  placeholderSpPrByKey?: Readonly<Record<string, string>>,
): string {
  if (placeholders === undefined) return "";
  return Object.entries(placeholders)
    .map(([key, spec], index) => {
      const id = 2 + index;
      const name = xmlEscape(spec.name ?? key);
      const phXml = placeholderRefXml(spec);
      const resolvedBox = resolvePlaceholderBoxFromLayers([spec]);
      const hasBox =
        typeof resolvedBox.x === "number" &&
        typeof resolvedBox.y === "number" &&
        typeof resolvedBox.width === "number" &&
        typeof resolvedBox.height === "number";
      const spPr =
        placeholderSpPrByKey?.[key] ??
        (hasBox
          ? `<p:spPr><a:xfrm><a:off x="${pxToEmu(resolvedBox.x)}" y="${pxToEmu(resolvedBox.y)}"/><a:ext cx="${pxToEmu(resolvedBox.width)}" cy="${pxToEmu(resolvedBox.height)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>`
          : "<p:spPr/>");
      const mergedLvl1 =
        styleAsLevel1(spec.style) === undefined &&
        spec.listStyles?.[1] === undefined
          ? undefined
          : { ...styleAsLevel1(spec.style), ...spec.listStyles?.[1] };
      const effectiveListStyles: PlaceholderListStyles | undefined =
        mergedLvl1 === undefined && spec.listStyles === undefined
          ? undefined
          : {
              ...spec.listStyles,
              ...(mergedLvl1 === undefined ? {} : { 1: mergedLvl1 }),
            };
      const lstStyleInner = listStylesInnerXml(
        effectiveListStyles,
        themeContext,
        false,
      );
      const lstStyle =
        lstStyleInner === ""
          ? "<a:lstStyle/>"
          : `<a:lstStyle>${lstStyleInner}</a:lstStyle>`;
      const bodyPr = placeholderBodyPrXml(spec.style, isMaster);
      const p =
        spec.promptText === undefined
          ? "<a:p><a:endParaRPr/></a:p>"
          : `<a:p><a:r><a:t xml:space="preserve">${xmlEscape(spec.promptText)}</a:t></a:r></a:p>`;
      return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${phXml}</p:nvPr></p:nvSpPr>${spPr}<p:txBody>${bodyPr}${lstStyle}${p}</p:txBody></p:sp>`;
    })
    .join("");
}

function masterTextStylesXml(
  textStyles: MasterTextStyles | undefined,
  themeContext: ThemeContext,
): string {
  if (textStyles === undefined) {
    return "<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>";
  }
  const titleInner = listStylesInnerXml(
    textStyles.titleStyle,
    themeContext,
    true,
  );
  const bodyInner = listStylesInnerXml(
    textStyles.bodyStyle,
    themeContext,
    true,
  );
  const otherInner = listStylesInnerXml(
    textStyles.otherStyle,
    themeContext,
    true,
  );
  const titleTag =
    titleInner === ""
      ? "<p:titleStyle/>"
      : `<p:titleStyle>${titleInner}</p:titleStyle>`;
  const bodyTag =
    bodyInner === ""
      ? "<p:bodyStyle/>"
      : `<p:bodyStyle>${bodyInner}</p:bodyStyle>`;
  const otherTag =
    otherInner === ""
      ? "<p:otherStyle/>"
      : `<p:otherStyle>${otherInner}</p:otherStyle>`;
  return `<p:txStyles>${titleTag}${bodyTag}${otherTag}</p:txStyles>`;
}

export function effectiveThemeWithOverride(
  baseTheme: Theme,
  override: ThemeOverride | undefined,
): Theme {
  if (override === undefined) return baseTheme;
  const mergedColors = { ...baseTheme.colors };
  if (override.colors !== undefined) {
    for (const slot of nativeColorSlots) {
      const value = override.colors[slot];
      if (value !== undefined) mergedColors[slot] = value;
    }
  }
  const mergedFonts = {
    ...baseTheme.fonts,
    ...(override.fonts?.major === undefined
      ? {}
      : { major: override.fonts.major }),
    ...(override.fonts?.minor === undefined
      ? {}
      : { minor: override.fonts.minor }),
    ...(override.fonts?.majorEastAsian === undefined
      ? {}
      : { majorEastAsian: override.fonts.majorEastAsian }),
    ...(override.fonts?.minorEastAsian === undefined
      ? {}
      : { minorEastAsian: override.fonts.minorEastAsian }),
  };
  return {
    ...baseTheme,
    colors: mergedColors,
    fonts: mergedFonts,
    ...(override.formatScheme === undefined
      ? baseTheme.formatScheme === undefined
        ? {}
        : { formatScheme: baseTheme.formatScheme }
      : { formatScheme: override.formatScheme }),
  };
}

export const themeOverridePartTemplate = "ppt/theme/themeOverride{n}.xml";
export const themeOverrideContentType =
  "application/vnd.openxmlformats-officedocument.themeOverride+xml";

function hasDeclaredThemeSlots(slots: object | undefined): boolean {
  return (
    slots !== undefined &&
    Object.values(slots).some((value) => value !== undefined)
  );
}

export function hasThemeOverrideContent(
  override: ThemeOverride | undefined,
): boolean {
  return (
    hasDeclaredThemeSlots(override?.colors) ||
    hasDeclaredThemeSlots(override?.fonts) ||
    override?.formatScheme !== undefined
  );
}

export function themeOverrideXml(
  override: ThemeOverride,
  baseTheme: Theme,
): string {
  let colorsXml = "";
  const colors = override.colors;
  if (colors !== undefined && hasDeclaredThemeSlots(colors)) {
    const merged = {} as Record<NativeColorSlot, string>;
    for (const slot of nativeColorSlots) {
      merged[slot] = colors[slot] ?? baseTheme.colors[slot];
    }
    colorsXml = colorSchemeXml(baseTheme.name, merged);
  }
  const fonts = override.fonts;
  const fontsXml =
    fonts !== undefined && hasDeclaredThemeSlots(fonts)
      ? fontSchemeXml(
          baseTheme.name,
          fonts.major ?? baseTheme.fonts.major,
          fonts.minor ?? baseTheme.fonts.minor,
          fonts.majorEastAsian ?? baseTheme.fonts.majorEastAsian,
          fonts.minorEastAsian ?? baseTheme.fonts.minorEastAsian,
        )
      : "";
  const formatXml =
    override.formatScheme === undefined
      ? ""
      : formatSchemeXml(override.formatScheme);
  return xmlDocument(
    `<a:themeOverride xmlns:a="${namespaces.a}">${colorsXml}${fontsXml}${formatXml}</a:themeOverride>`,
  );
}

export function colorMapAttributesXml(map: ColorMap): string {
  return schemeColorSlots.map((slot) => `${slot}="${map[slot]}"`).join(" ");
}

export function colorMapOverrideXml(override?: ColorMapOverride): string {
  if (override === undefined || override === "master") {
    return "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>";
  }
  return `<p:clrMapOvr><a:overrideClrMapping ${colorMapAttributesXml(override)}/></p:clrMapOvr>`;
}

function headerFooterXml(hf?: HeaderFooter): string {
  if (hf === undefined) return "";
  const attrs = [
    hf.slideNumber === undefined
      ? ""
      : ` sldNum="${hf.slideNumber ? "1" : "0"}"`,
    hf.header === undefined ? "" : ` hdr="${hf.header ? "1" : "0"}"`,
    hf.footer === undefined ? "" : ` ftr="${hf.footer ? "1" : "0"}"`,
    hf.dateTime === undefined ? "" : ` dt="${hf.dateTime ? "1" : "0"}"`,
  ].join("");
  return `<p:hf${attrs}/>`;
}

export function masterXml(
  spec: EmittedSlideMasterSpec,
  layoutIds: readonly { readonly id: number; readonly rId: string }[],
  themeContext: ThemeContext,
  colorMapXml: string = `<p:clrMap ${colorMapAttributesXml(spec.colorMap ?? defaultColorMap)}/>`,
): string {
  const preserveAttr =
    spec.preserve === undefined
      ? ""
      : ` preserve="${spec.preserve ? "1" : "0"}"`;
  const nameAttr =
    spec.name === undefined ? "" : ` name="${xmlEscape(spec.name)}"`;
  const layoutIdList = layoutIds
    .map(
      ({ id, rId }) => `<p:sldLayoutId id="${id}" r:id="${xmlEscape(rId)}"/>`,
    )
    .join("");
  const shapes = `${placeholderShapesXml(spec.placeholders, themeContext, true, spec.placeholderSpPrByKey)}${spec.shapeXml ?? ""}`;
  const txStyles = masterTextStylesXml(spec.textStyles, themeContext);
  return xmlDocument(
    `<p:sldMaster xmlns:a="${namespaces.a}" xmlns:r="${namespaces.r}" xmlns:p="${namespaces.p}"${preserveAttr}><p:cSld${nameAttr}>${spec.backgroundXml ?? ""}${shapeTreeXml(shapes)}</p:cSld>${colorMapXml}<p:sldLayoutIdLst>${layoutIdList}</p:sldLayoutIdLst>${spec.transitionXml ?? ""}${spec.timingXml ?? ""}${headerFooterXml(spec.headerFooter)}${txStyles}</p:sldMaster>`,
  );
}

export function layoutXml(
  spec: EmittedSlideLayoutSpec,
  themeContext: ThemeContext,
  colorMapOvrXml: string = colorMapOverrideXml(spec.colorMapOverride),
): string {
  const typeAttr =
    spec.type === undefined ? "" : ` type="${xmlEscape(spec.type)}"`;
  const preserveAttr =
    spec.preserve === undefined
      ? ""
      : ` preserve="${spec.preserve ? "1" : "0"}"`;
  const matchingNameAttr =
    spec.matchingName === undefined
      ? ""
      : ` matchingName="${xmlEscape(spec.matchingName)}"`;
  const userDrawnAttr =
    spec.userDrawn === undefined
      ? ""
      : ` userDrawn="${spec.userDrawn ? "1" : "0"}"`;
  const showMasterSpAttr =
    spec.showMasterShapes === false ? ' showMasterSp="0"' : "";
  const showMasterPhAnimAttr =
    spec.showMasterPlaceholderAnimations === undefined
      ? ""
      : ` showMasterPhAnim="${spec.showMasterPlaceholderAnimations ? "1" : "0"}"`;
  const nameAttr =
    spec.name === undefined ? "" : ` name="${xmlEscape(spec.name)}"`;
  const shapes = `${placeholderShapesXml(spec.placeholders, themeContext, false, spec.placeholderSpPrByKey)}${spec.shapeXml ?? ""}`;
  return xmlDocument(
    `<p:sldLayout xmlns:a="${namespaces.a}" xmlns:r="${namespaces.r}" xmlns:p="${namespaces.p}"${typeAttr}${preserveAttr}${matchingNameAttr}${userDrawnAttr}${showMasterSpAttr}${showMasterPhAnimAttr}><p:cSld${nameAttr}>${spec.backgroundXml ?? ""}${shapeTreeXml(shapes)}</p:cSld>${colorMapOvrXml}${spec.transitionXml ?? ""}${spec.timingXml ?? ""}${headerFooterXml(spec.headerFooter)}</p:sldLayout>`,
  );
}

const utf8Encoder = new TextEncoder();

function sectionId(index: number, name: string): string {
  const hex = bytesSha256(utf8Encoder.encode(`section:${index}:${name}`))
    .slice(0, 32)
    .toUpperCase();
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20, 32)}}`;
}

export function sectionListXml(
  sections: readonly {
    readonly name: string;
    readonly slideIndexes: readonly number[];
  }[],
): string {
  if (sections.length === 0) return "";
  const entries = sections
    .map(
      ({ name, slideIndexes }, index) =>
        `<p14:section name="${xmlEscape(name)}" id="${sectionId(index, name)}"><p14:sldIdLst>${slideIndexes
          .map((slideIndex) => `<p14:sldId id="${255 + slideIndex}"/>`)
          .join("")}</p14:sldIdLst></p14:section>`,
    )
    .join("");
  return `<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">${entries}</p14:sectionLst></p:ext></p:extLst>`;
}

export type {
  EmittedSlideLayoutSpec,
  EmittedSlideMasterSpec,
  MastersEmitDriver,
} from "#/kernel/types.ts";
