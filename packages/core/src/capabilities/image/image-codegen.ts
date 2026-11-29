import { serializeGeometryProp } from "#/capabilities/shared/geometry-codegen.ts";
import {
  assertNoLeafDeclarationChildren,
  serializeImageDescriptorValue,
  serializeImageSrcProp,
  serializeImageStyleProp,
} from "#/capabilities/shared/image-codegen.ts";
import { imageAllowedParameters } from "#/capabilities/shared/image-schemas.ts";
import { motionPropKeySet } from "#/capabilities/shared/motion-schemas.ts";
import { readInternalDeclarationProps } from "#/kernel/capability.ts";
import {
  defineObjectCodegen,
  type CodegenContext,
  type CodegenExpr,
} from "#/kernel/codegen.ts";
import type { CommonNode } from "#/kernel/document.ts";

const objectMotionPropKeys = motionPropKeySet;

const imageAllowedPropKeys = new Set(imageAllowedParameters);

function collectImageProps(
  node: CommonNode,
  ctx: CodegenContext,
): readonly (readonly [string, unknown])[] {
  assertNoLeafDeclarationChildren("Image", node, ctx);
  const props = readInternalDeclarationProps(node);
  const extra: Readonly<Record<string, CodegenExpr>> =
    ctx.emitObjectExtraProps(props);
  const entries: [string, unknown][] = [];
  let sawSrc = false;

  for (const [key, value] of Object.entries(props)) {
    if (value === undefined) continue;
    if (!imageAllowedPropKeys.has(key)) {
      ctx.fail(
        "invalid-document",
        `image declaration does not support property ${JSON.stringify(key)}`,
        `@${key}`,
      );
    }
    if (key === "src") {
      sawSrc = true;
      entries.push(["src", serializeImageSrcProp(value, ctx)]);
      continue;
    }
    if (key === "geometry") {
      entries.push([key, serializeGeometryProp(value, ctx)]);
      continue;
    }
    if (key === "style") {
      entries.push([key, serializeImageStyleProp(value, ctx)]);
      continue;
    }
    if (objectMotionPropKeys.has(key)) {
      if (Object.hasOwn(extra, key)) {
        entries.push([key, extra[key]]);
      } else {
        ctx.fail(
          "unexpressible-value",
          `Object property ${JSON.stringify(key)} requires motion codegen support`,
          `@${key}`,
        );
      }
      continue;
    }
    entries.push([key, value]);
  }

  if (!sawSrc) {
    ctx.fail("unexpressible-value", "Image declaration is missing src", "@src");
  }
  return entries;
}

/** Source codegen contribution for `image` declarations and `{ image, fit?, position?, opacity? }` descriptors. */
export const imageCodegen = defineObjectCodegen({
  declarations: {
    image: {
      emitVanilla: (node, ctx) => {
        const callee = ctx.useImport("image");
        const props = collectImageProps(node, ctx);
        return ctx.formatVanillaCall(callee, [ctx.formatProps(props)]);
      },
      emitReact: (node, ctx) => {
        const tag = ctx.useImport("Image");
        const props = collectImageProps(node, ctx);
        return ctx.formatJsxElement(tag, props);
      },
    },
  },
  valueSerializers: [serializeImageDescriptorValue],
});
