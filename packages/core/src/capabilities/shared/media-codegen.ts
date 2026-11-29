import { readFileSync } from "node:fs";

import { serializeGeometryProp } from "#/capabilities/shared/geometry-codegen.ts";
import { readInternalDeclarationProps } from "#/kernel/capability.ts";
import {
  defineObjectCodegen,
  expr,
  type CodegenContext,
} from "#/kernel/codegen.ts";
import type { CommonNode } from "#/kernel/document.ts";
import { markImmutableBytes } from "#/kernel/font-seal.ts";
import type { MediaKind } from "#/kernel/pptx-read/media.ts";
import { finishResolveWork } from "#/kernel/resolve-work.ts";

import {
  serializeImageSrcProp,
  serializeImageStyleProp,
} from "./image-codegen.ts";
import { readMediaSource, type DetectMedia } from "./media-source.ts";

export function defineMediaCodegen(kind: MediaKind, detectMedia: DetectMedia) {
  function collectProps(
    node: CommonNode,
    ctx: CodegenContext,
  ): [string, unknown][] {
    return Object.entries(readInternalDeclarationProps(node))
      .filter(([, value]) => value !== undefined)
      .map(([key, value]) => {
        if (key === "poster") return [key, serializeImageSrcProp(value, ctx)];
        if (key === "style") return [key, serializeImageStyleProp(value, ctx)];
        if (key === "geometry") return [key, serializeGeometryProp(value, ctx)];
        if (key !== "src") return [key, value];
        try {
          const loaded = finishResolveWork(
            readMediaSource(value, detectMedia),
            (file) => markImmutableBytes(readFileSync(file)),
          );
          return [
            key,
            loaded.kind === "external"
              ? { externalUrl: loaded.externalUrl }
              : expr(
                  ctx.registerMediaAsset(loaded.bytes, loaded.format.extension),
                ),
          ];
        } catch (error) {
          return ctx.fail(
            "unexpressible-value",
            error instanceof Error
              ? error.message
              : "Media.src could not be read",
            "@src",
          );
        }
      });
  }
  return defineObjectCodegen({
    declarations: {
      [kind]: {
        emitVanilla(node, ctx) {
          return ctx.formatVanillaCall(ctx.useImport(kind), [
            ctx.formatProps(collectProps(node, ctx)),
          ]);
        },
        emitReact(node, ctx) {
          return ctx.formatJsxElement(
            ctx.useImport(kind === "video" ? "Video" : "Audio"),
            collectProps(node, ctx),
          );
        },
      },
    },
  });
}
