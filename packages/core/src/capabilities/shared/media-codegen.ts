import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import { serializeGeometryProp } from "#/capabilities/shared/geometry-codegen.ts";
import {
  layoutStyleSchema,
  readInternalDeclarationProps,
} from "#/kernel/capability.ts";
import {
  defineObjectCodegen,
  expr,
  type CodegenContext,
  type CodegenExpr,
} from "#/kernel/codegen.ts";
import type { CommonNode } from "#/kernel/document.ts";
import { markImmutableBytes } from "#/kernel/font-seal.ts";
import type { MediaKind } from "#/kernel/pptx-read/media.ts";
import { finishResolveWork } from "#/kernel/resolve-work.ts";

import {
  assertNoLeafDeclarationChildren,
  isPlainObject,
  serializeImageSrcProp,
  serializeImageStyleProp,
} from "./image-codegen.ts";
import {
  audioDeclarationPropsSchema,
  supportsMediaProperty,
  videoDeclarationPropsSchema,
} from "./media-schemas.ts";
import { readMediaSource, type DetectMedia } from "./media-source.ts";
import { validateMediaTrimBounds } from "./media-trim.ts";

const dummySourceBytes = new Uint8Array([0]);

function serializeAudioStyleProp(
  style: unknown,
  ctx: CodegenContext,
): CodegenExpr {
  if (!isPlainObject(style)) {
    ctx.fail(
      "unexpressible-value",
      "Audio.style must be a plain object",
      "@style",
    );
  }
  const parsed = layoutStyleSchema.safeParse(style);
  if (!parsed.success) {
    const issue = parsed.error.issues[0];
    const issuePath =
      issue !== undefined && issue.path.length > 0
        ? `@style.${issue.path.join(".")}`
        : "@style";
    ctx.fail(
      "unexpressible-value",
      issue?.message ?? "Audio.style cannot be expressed",
      issuePath,
    );
  }
  const styleEntries: [string, unknown][] = Object.entries(style).filter(
    ([, entryValue]) => entryValue !== undefined,
  );
  return expr(ctx.formatProps(styleEntries));
}

export function defineMediaCodegen(kind: MediaKind, detectMedia: DetectMedia) {
  const label = kind === "video" ? "Video" : "Audio";
  const schema =
    kind === "video"
      ? videoDeclarationPropsSchema
      : audioDeclarationPropsSchema;

  function collectProps(
    node: CommonNode,
    ctx: CodegenContext,
  ): [string, unknown][] {
    assertNoLeafDeclarationChildren(label, node, ctx);
    const props = readInternalDeclarationProps(node);
    const entries: [string, unknown][] = [];
    const schemaCandidate: Record<string, unknown> = { src: dummySourceBytes };
    let sawSrc = false;
    let loadedDuration: number | undefined;

    for (const [key, value] of Object.entries(props)) {
      if (value === undefined) continue;
      if (!supportsMediaProperty(kind, key)) {
        ctx.fail(
          "invalid-document",
          `${kind} declaration does not support property ${JSON.stringify(key)}`,
          `@${key}`,
        );
      }
      if (key === "src") {
        sawSrc = true;
        try {
          const loaded = finishResolveWork(
            readMediaSource(value, detectMedia),
            (file) =>
              markImmutableBytes(
                readFileSync(file instanceof URL ? fileURLToPath(file) : file),
              ),
          );
          loadedDuration =
            loaded.kind === "embedded" ? loaded.format.duration : undefined;
          entries.push([
            key,
            loaded.kind === "external"
              ? { externalUrl: loaded.externalUrl }
              : expr(
                  ctx.registerMediaAsset(loaded.bytes, loaded.format.extension),
                ),
          ]);
        } catch (error) {
          ctx.fail(
            "unexpressible-value",
            error instanceof Error
              ? error.message
              : `${label}.src could not be read`,
            "@src",
          );
        }
        continue;
      }
      if (key === "poster") {
        entries.push([
          key,
          serializeImageSrcProp(value, ctx, "@poster", `${label}.poster`),
        ]);
        continue;
      }
      if (key === "style") {
        entries.push([
          key,
          kind === "video"
            ? serializeImageStyleProp(value, ctx)
            : serializeAudioStyleProp(value, ctx),
        ]);
        continue;
      }
      if (key === "geometry") {
        entries.push([key, serializeGeometryProp(value, ctx)]);
        continue;
      }
      schemaCandidate[key] = value;
      entries.push([key, value]);
    }

    if (!sawSrc) {
      ctx.fail(
        "unexpressible-value",
        `${label} declaration is missing src`,
        "@src",
      );
    }

    const parsed = schema.safeParse(schemaCandidate);
    if (!parsed.success) {
      const issue = parsed.error.issues[0];
      const issuePath =
        issue !== undefined && issue.path.length > 0
          ? `@${issue.path.join(".")}`
          : undefined;
      ctx.fail(
        "unexpressible-value",
        issue?.message ?? `${label} declaration cannot be expressed`,
        issuePath,
      );
    }
    const trimIssue = validateMediaTrimBounds(
      parsed.data.trim,
      loadedDuration,
      parsed.data.loop ?? false,
    );
    if (trimIssue !== undefined) {
      ctx.fail(
        "unexpressible-value",
        trimIssue.message,
        loadedDuration === undefined ? `@${trimIssue.field}` : "@trim",
      );
    }

    return entries;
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
            ctx.useImport(label),
            collectProps(node, ctx),
          );
        },
      },
    },
  });
}
