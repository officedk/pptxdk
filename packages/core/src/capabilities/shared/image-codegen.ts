import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import type { DeclarationText } from "#/kernel/build.ts";
import { markImmutableBytes } from "#/kernel/capability.ts";
import {
  externalResourceSourceSchema,
  imageBackgroundObjectSchema,
} from "#/kernel/capability.ts";
import {
  expr,
  type CodegenContext,
  type CodegenExpr,
} from "#/kernel/codegen.ts";
import { CommonNode } from "#/kernel/document.ts";
import { finishResolveWork } from "#/kernel/resolve-work.ts";

import { readImage } from "./image-decode.ts";
import { imageStyleSchema } from "./image-schemas.ts";

// Direct source generation relocates local assets into the generated project.
function readCodegenImage(source: unknown) {
  return finishResolveWork(readImage(source), (path) =>
    markImmutableBytes(
      readFileSync(path instanceof URL ? fileURLToPath(path) : path),
    ),
  );
}

const dummyImageBytes = new Uint8Array([0]);

export function isPlainObject(
  value: unknown,
): value is Record<string, unknown> {
  if (typeof value !== "object" || value === null || Array.isArray(value)) {
    return false;
  }
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}

export function assertNoLeafDeclarationChildren(
  label: string,
  node: CommonNode,
  ctx: CodegenContext,
): void {
  for (const child of node.children) {
    if (child instanceof CommonNode) {
      ctx.fail(
        "invalid-document",
        `${label} does not accept child declarations`,
      );
    }
    const leaf = child as DeclarationText;
    if (leaf.type === "#text" && leaf.text.trim() !== "") {
      ctx.fail("invalid-document", `${label} does not accept text children`);
    }
  }
}

export function serializeImageSrcProp(
  value: unknown,
  ctx: CodegenContext,
  field = "@src",
  label = "Image.src",
): CodegenExpr {
  if (isPlainObject(value) && Object.hasOwn(value, "externalUrl")) {
    const parsedExternal = externalResourceSourceSchema.safeParse(value);
    if (!parsedExternal.success) {
      ctx.fail(
        "unexpressible-value",
        `${label} externalUrl must be a non-empty string`,
        field,
      );
    }
    return expr(
      ctx.emitValueExpr(
        { externalUrl: parsedExternal.data.externalUrl },
        field,
      ),
    );
  }
  try {
    const loaded = readCodegenImage(value);
    const assetVar = ctx.registerImageAsset(loaded.bytes, loaded.extension);
    return expr(assetVar);
  } catch (error) {
    return ctx.fail(
      "unexpressible-value",
      error instanceof Error
        ? error.message
        : `${label} could not be read or decoded`,
      field,
    );
  }
}

export function serializeImageStyleProp(
  style: unknown,
  ctx: CodegenContext,
): CodegenExpr {
  if (!isPlainObject(style)) {
    ctx.fail(
      "unexpressible-value",
      "Image.style must be a plain object",
      "@style",
    );
  }
  const parsed = imageStyleSchema.safeParse(style);
  if (!parsed.success) {
    const issue = parsed.error.issues[0];
    const issuePath =
      issue !== undefined && issue.path.length > 0
        ? `@style.${issue.path.join(".")}`
        : "@style";
    ctx.fail(
      "unexpressible-value",
      issue?.message ?? "Image.style cannot be expressed",
      issuePath,
    );
  }
  const styleEntries: [string, unknown][] = [];
  for (const [key, entryValue] of Object.entries(style)) {
    if (entryValue === undefined) continue;
    if (key === "background") {
      const serializedBg = serializeImageDescriptorValue(entryValue, ctx);
      styleEntries.push([key, serializedBg ?? entryValue]);
      continue;
    }
    styleEntries.push([key, entryValue]);
  }
  return expr(ctx.formatProps(styleEntries));
}

/**
 * Serializes an `{ image, fit?, position?, opacity? }` descriptor (used in `style.background`
 * and `Slide.background`) by reading/validating embedded image bytes or `{ externalUrl }`
 * and emitting a formatted descriptor expression.
 */
export function serializeImageDescriptorValue(
  value: unknown,
  ctx: CodegenContext,
): CodegenExpr | undefined {
  if (!isPlainObject(value) || value["image"] === undefined) {
    return undefined;
  }
  if (
    Object.keys(value).some(
      (key) =>
        value[key] !== undefined &&
        !Object.hasOwn(imageBackgroundObjectSchema.shape, key),
    )
  ) {
    return undefined;
  }

  const subPath = ctx.path.includes("@") ? undefined : "@style.background";
  const rawSource = value["image"];
  let imageExpr: CodegenExpr;

  if (isPlainObject(rawSource) && Object.hasOwn(rawSource, "externalUrl")) {
    const parsedExternal = externalResourceSourceSchema.safeParse(rawSource);
    if (!parsedExternal.success) {
      ctx.fail(
        "unexpressible-value",
        "Background image externalUrl must be a non-empty string",
        subPath,
      );
    }
    imageExpr = expr(
      ctx.emitValueExpr(
        { externalUrl: parsedExternal.data.externalUrl },
        subPath,
      ),
    );
  } else {
    try {
      const loaded = readCodegenImage(rawSource);
      const assetVar = ctx.registerImageAsset(loaded.bytes, loaded.extension);
      imageExpr = expr(assetVar);
    } catch (error) {
      ctx.fail(
        "unexpressible-value",
        error instanceof Error
          ? error.message
          : "Background image source could not be read or decoded",
        subPath,
      );
    }
  }

  const parsedOptions = imageBackgroundObjectSchema.safeParse({
    ...value,
    image: dummyImageBytes,
  });
  if (!parsedOptions.success) {
    ctx.fail(
      "unexpressible-value",
      parsedOptions.error.issues[0]?.message ??
        "Background image descriptor options are invalid",
      subPath,
    );
  }

  const descriptorEntries: [string, unknown][] = [["image", imageExpr]];
  for (const [optionKey, optionValue] of Object.entries(parsedOptions.data)) {
    if (optionKey !== "image" && optionValue !== undefined) {
      descriptorEntries.push([
        optionKey,
        expr(ctx.emitValueExpr(optionValue, subPath)),
      ]);
    }
  }
  return expr(ctx.formatProps(descriptorEntries));
}
