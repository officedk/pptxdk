import { backgroundSlots } from "#/capabilities/shared/container-slots.ts";
import { readImage } from "#/capabilities/shared/image-decode.ts";
import {
  gradientDefSvg,
  paintImageFillSvg,
  resolveGradientSpec,
  resolveImageBackgroundSpec,
  type ResolvedGradientStop,
  type ResolvedImageFill,
} from "#/capabilities/shared/visual.ts";
import {
  zodIssueField,
  CapabilityError,
  applyFormatColorTransforms,
  slideBackgroundSchema,
  type BoundSlideCapability,
  type CapabilityInput,
  type ColorValue,
  type FormatColorTransform,
  type ResolvedColor,
  type SealedCanvasMechanism,
  type SlideResolution,
  type SlideBackground,
  type SlideCapabilityModule,
  type SlideEmitContext,
  type SlideEmitOutput,
  type SlidePaintContext,
  type SlidePaintOutput,
  type SlideResolveContext,
  type ThemeContext,
} from "#/kernel/capability.ts";
import { defineCanvasMechanism } from "#/kernel/pptx-read/index.ts";
import { finishResolveWork, type ResolveWork } from "#/kernel/resolve-work.ts";

import { slideBackgroundCodegen } from "./slide-background-codegen.ts";
import { readSlideBackgroundSlot } from "./slide-background-import.ts";
import {
  slideBackgroundGradientXml,
  slideBackgroundImageXml,
  slideBackgroundNoneXml,
  slideBackgroundRefXml,
  slideBackgroundSolidXml,
} from "./slide-background-xml.ts";

type ResolvedBgRefFill =
  | { readonly kind: "none" }
  | { readonly kind: "solid"; readonly color: ResolvedColor }
  | {
      readonly kind: "linear-gradient";
      readonly angle: number;
      readonly stops: readonly ResolvedGradientStop[];
    }
  | {
      readonly kind: "radial-gradient";
      readonly stops: readonly ResolvedGradientStop[];
    };

/** Closed resolved representation of Slide.background consumed exhaustively by emit and paint. */
export type ResolvedSlideBackground =
  | { readonly kind: "default" }
  | { readonly kind: "none" }
  | { readonly kind: "solid"; readonly color: ResolvedColor }
  | {
      readonly kind: "linear-gradient";
      readonly angle: number;
      readonly stops: readonly ResolvedGradientStop[];
    }
  | {
      readonly kind: "radial-gradient";
      readonly stops: readonly ResolvedGradientStop[];
    }
  | ResolvedImageFill
  | {
      readonly kind: "ref";
      readonly idx: 1001 | 1002 | 1003;
      readonly refColor: ResolvedColor;
      readonly fill: ResolvedBgRefFill;
    };

function resolveFormatColor(
  theme: ThemeContext,
  refColor: ResolvedColor,
  transform: FormatColorTransform,
): ResolvedColor {
  const base =
    transform.color === "phClr"
      ? refColor
      : theme.resolveColor(transform.color as ColorValue);
  return applyFormatColorTransforms(base, transform);
}

function resolveBgRefFill(
  theme: ThemeContext,
  idx: 1001 | 1002 | 1003,
  refColor: ResolvedColor,
): ResolvedBgRefFill {
  const bgStyle = theme.formatScheme?.bgFillStyles?.[idx - 1001];
  if (bgStyle === undefined) {
    return { kind: "solid", color: refColor };
  }
  if (bgStyle.kind === "none") {
    return { kind: "none" };
  }
  if (bgStyle.kind === "solid") {
    return {
      kind: "solid",
      color: resolveFormatColor(theme, refColor, bgStyle.color),
    };
  }
  const stops: ResolvedGradientStop[] = bgStyle.stops.map((stop) => ({
    position: stop.position,
    color: resolveFormatColor(theme, refColor, stop.color),
  }));
  if (bgStyle.linear !== undefined) {
    const authorAngle = (((bgStyle.linear.angle + 90) % 360) + 360) % 360;
    return { kind: "linear-gradient", angle: authorAngle, stops };
  }
  return { kind: "radial-gradient", stops };
}

function* resolveSlideBackground(
  theme: ThemeContext,
  background: unknown,
  field: string,
): ResolveWork<ResolvedSlideBackground> {
  if (background === undefined) {
    return { kind: "default" };
  }
  if (background === "none") {
    return { kind: "none" };
  }

  const parsed = slideBackgroundSchema.safeParse(background);
  if (!parsed.success) {
    if (typeof background === "string") {
      return {
        kind: "solid",
        color: theme.resolveColor(background as ColorValue),
      };
    }
    // Preserve clear diagnostic codes for gradient/image subfields when author passed a malformed variant.
    if (
      typeof background === "object" &&
      background !== null &&
      !Array.isArray(background)
    ) {
      const candidate = background as Readonly<Record<string, unknown>>;
      if (
        candidate["type"] === "linear-gradient" ||
        candidate["type"] === "radial-gradient"
      ) {
        return resolveGradientSpec(theme, background, undefined, field);
      }
      if (
        Object.keys(candidate).length === 1 &&
        Object.hasOwn(candidate, "image")
      ) {
        yield* readImage(candidate["image"]);
      }
      if ("color" in candidate && !("ref" in candidate)) {
        return {
          kind: "solid",
          color: theme.resolveColor(background as ColorValue),
        };
      }
    }
    throw new CapabilityError(
      "invalid-slide-background",
      parsed.error.issues[0]?.message ??
        "Slide.background declaration is invalid",
      undefined,
      { field: zodIssueField(parsed.error.issues[0], field) },
    );
  }

  const value: SlideBackground = parsed.data;
  if (value === "none") {
    return { kind: "none" };
  }
  if (typeof value === "object" && value !== null) {
    if ("image" in value) {
      return yield* resolveImageBackgroundSpec(value, undefined);
    }
    if ("ref" in value) {
      const refColor = theme.resolveColor(value.color ?? "bg1");
      return {
        kind: "ref",
        idx: value.ref,
        refColor,
        fill: resolveBgRefFill(theme, value.ref, refColor),
      };
    }
    if ("type" in value) {
      return resolveGradientSpec(theme, value, undefined, field);
    }
  }

  return {
    kind: "solid",
    color: theme.resolveColor(value),
  };
}

function emitSlideBackground(
  resolved: ResolvedSlideBackground,
  emitContext: SlideEmitContext,
): SlideEmitOutput {
  switch (resolved.kind) {
    case "default":
      return { xml: "" };
    case "none":
      return { xml: slideBackgroundNoneXml() };
    case "solid":
      return { xml: slideBackgroundSolidXml(resolved.color) };
    case "linear-gradient":
    case "radial-gradient":
      return { xml: slideBackgroundGradientXml(resolved) };
    case "image":
      return {
        xml: slideBackgroundImageXml(
          resolved,
          (resource) => emitContext.registerResource(resource),
          {
            x: 0,
            y: 0,
            width: emitContext.dimensions.width,
            height: emitContext.dimensions.height,
          },
        ),
      };
    case "ref":
      return { xml: slideBackgroundRefXml(resolved.idx, resolved.refColor) };
    default: {
      const exhaustive: never = resolved;
      return exhaustive;
    }
  }
}

function paintSlideBackground(
  resolved: ResolvedSlideBackground,
  paintContext: SlidePaintContext,
  field = "style.background",
): SlidePaintOutput {
  const { width, height } = paintContext.dimensions;
  switch (resolved.kind) {
    case "default":
    case "none":
      return { svg: "" };
    case "solid":
      return {
        svg: `<rect width="100%" height="100%" fill="#${resolved.color.hex}" fill-opacity="${resolved.color.alpha ?? 1}"/>`,
      };
    case "linear-gradient":
    case "radial-gradient": {
      const gradId = `bg-s${paintContext.slideNumber}-grad`;
      const def = gradientDefSvg(gradId, resolved);
      return {
        svg: `<defs>${def}</defs><rect x="0" y="0" width="${width}" height="${height}" fill="url(#${gradId})"/>`,
      };
    }
    case "image": {
      const patId = `bg-s${paintContext.slideNumber}-img`;
      const def = paintImageFillSvg(
        resolved,
        patId,
        { x: 0, y: 0, width, height },
        paintContext.registerRasterResource,
        { path: `${paintContext.path}/background`, field },
      );
      return {
        svg: `<defs>${def}</defs><rect x="0" y="0" width="${width}" height="${height}" fill="url(#${patId})"/>`,
        ...(resolved.source.kind === "external"
          ? {
              placeholders: [
                {
                  path: `${paintContext.path}/background`,
                  url: resolved.source.externalUrl,
                },
              ],
            }
          : {}),
      };
    }
    case "ref": {
      switch (resolved.fill.kind) {
        case "none":
          return { svg: '<rect width="100%" height="100%" fill="white"/>' };
        case "solid":
          return {
            svg: `<rect width="100%" height="100%" fill="#${resolved.fill.color.hex}" fill-opacity="${resolved.fill.color.alpha ?? 1}"/>`,
          };
        case "linear-gradient":
        case "radial-gradient": {
          const gradId = `bg-s${paintContext.slideNumber}-grad`;
          const def = gradientDefSvg(gradId, resolved.fill);
          return {
            svg: `<defs>${def}</defs><rect x="0" y="0" width="${width}" height="${height}" fill="url(#${gradId})"/>`,
          };
        }
        default: {
          const exhaustiveFill: never = resolved.fill;
          return exhaustiveFill;
        }
      }
    }
    default: {
      const exhaustive: never = resolved;
      return exhaustive;
    }
  }
}

type SolidBackgroundModel = Extract<
  ResolvedSlideBackground,
  { readonly kind: "solid" }
>;
type GradientBackgroundModel = Extract<
  ResolvedSlideBackground,
  { readonly kind: "linear-gradient" | "radial-gradient" }
>;
type ImageBackgroundModel = Extract<
  ResolvedSlideBackground,
  { readonly kind: "image" }
>;
type RefBackgroundModel = Extract<
  ResolvedSlideBackground,
  { readonly kind: "ref" }
>;

/** Native canvas mechanism for `<p:bg><p:bgPr><a:solidFill>`. */
export const slideBackgroundSolidMechanism = defineCanvasMechanism({
  key: "slide-background-solid",
  role: "canvas",
  emit: (model: SolidBackgroundModel, context: SlideEmitContext) =>
    emitSlideBackground(model, context),
  paint: (model: SolidBackgroundModel, context: SlidePaintContext) =>
    paintSlideBackground(model, context),
  import: {
    target: "slide",
    slot: "background",
    read: readSlideBackgroundSlot,
  },
});

/** Native canvas mechanism for `<p:bg><p:bgPr><a:gradFill>`. */
export const slideBackgroundGradientMechanism = defineCanvasMechanism({
  key: "slide-background-gradient",
  role: "canvas",
  emit: (model: GradientBackgroundModel, context: SlideEmitContext) =>
    emitSlideBackground(model, context),
  paint: (model: GradientBackgroundModel, context: SlidePaintContext) =>
    paintSlideBackground(model, context),
  import: {
    target: "slide",
    slot: "background",
    read: readSlideBackgroundSlot,
  },
});

/** Native canvas mechanism for `<p:bg><p:bgPr><a:blipFill>`. */
export const slideBackgroundImageMechanism = defineCanvasMechanism({
  key: "slide-background-image",
  role: "canvas",
  emit: (model: ImageBackgroundModel, context: SlideEmitContext) =>
    emitSlideBackground(model, context),
  paint: (model: ImageBackgroundModel, context: SlidePaintContext) =>
    paintSlideBackground(model, context),
  import: {
    target: "slide",
    slot: "background",
    read: readSlideBackgroundSlot,
  },
});

/** Native canvas mechanism for `<p:bg><p:bgRef idx="1001..1003">`. */
export const slideBackgroundRefMechanism = defineCanvasMechanism({
  key: "slide-background-ref",
  role: "canvas",
  emit: (model: RefBackgroundModel, context: SlideEmitContext) =>
    emitSlideBackground(model, context),
  paint: (model: RefBackgroundModel, context: SlidePaintContext) =>
    paintSlideBackground(model, context),
  import: {
    target: "slide",
    slot: "background",
    read: readSlideBackgroundSlot,
  },
});

/**
 * Bound slide-background module: validates and resolves background declarations once per build
 * and owns both PresentationML `<p:bg>` emission and static preview canvas painting.
 */
export const slideBackgroundCapability: SlideCapabilityModule<
  BoundSlideCapability,
  readonly [
    SealedCanvasMechanism<"slide-background-solid">,
    SealedCanvasMechanism<"slide-background-gradient">,
    SealedCanvasMechanism<"slide-background-image">,
    SealedCanvasMechanism<"slide-background-ref">,
  ]
> = {
  ...backgroundSlots,
  slot: "background",
  always: true,
  codegen: slideBackgroundCodegen,
  mechanisms: [
    slideBackgroundSolidMechanism,
    slideBackgroundGradientMechanism,
    slideBackgroundImageMechanism,
    slideBackgroundRefMechanism,
  ] as const,
  *bindSlide(input: CapabilityInput, context) {
    const rawStyle = input.props["style"];
    const styleBackground =
      typeof rawStyle === "object" &&
      rawStyle !== null &&
      !Array.isArray(rawStyle)
        ? (rawStyle as Readonly<Record<string, unknown>>)["background"]
        : undefined;
    const backgroundField =
      styleBackground !== undefined ? "style.background" : "background";
    const background = styleBackground ?? input.props["background"];
    let initial: ResolvedSlideBackground;
    try {
      // Validate background declaration eagerly at bind time so invalid tokens/resources surface early.
      initial = yield* resolveSlideBackground(
        context.theme,
        background,
        backgroundField,
      );
    } catch (error) {
      if (error instanceof CapabilityError) {
        throw new CapabilityError(
          error.code,
          error.message,
          error.code === "invalid-slide-background" ||
            error.code === "invalid-gradient"
            ? context.path
            : `${context.path}/background`,
          error.details,
        );
      }
      throw error;
    }

    return {
      resolveSlide(resolveContext: SlideResolveContext): SlideResolution {
        const resolved =
          initial.kind === "image"
            ? initial
            : finishResolveWork(
                resolveSlideBackground(
                  resolveContext.theme,
                  background,
                  backgroundField,
                ),
              );
        return {
          extensions: [],
          emit(emitContext: SlideEmitContext): SlideEmitOutput {
            return emitSlideBackground(resolved, emitContext);
          },
          paint(paintContext: SlidePaintContext): SlidePaintOutput {
            return paintSlideBackground(
              resolved,
              paintContext,
              backgroundField,
            );
          },
        };
      },
    };
  },
} satisfies SlideCapabilityModule;
