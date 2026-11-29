import { serializeGeometryProp } from "#/capabilities/shared/geometry-codegen.ts";
import { serializeImageDescriptorValue } from "#/capabilities/shared/image-codegen.ts";
import { motionPropKeySet } from "#/capabilities/shared/motion-schemas.ts";
import {
  shapeAllowedPropKeyList,
  shapeStyleSchema,
} from "#/capabilities/shared/shape-declaration.ts";
import type { DeclarationText } from "#/kernel/build.ts";
import { readInternalDeclarationProps } from "#/kernel/capability.ts";
import {
  defineObjectCodegen,
  expr,
  type CodegenContext,
  type CodegenExpr,
} from "#/kernel/codegen.ts";
import { CommonNode } from "#/kernel/document.ts";

const objectMotionPropKeys = motionPropKeySet;

const shapeAllowedPropKeys = new Set(shapeAllowedPropKeyList);

const shapeAllowedChildKinds = new Set([
  "paragraph",
  "span",
  "sup",
  "sub",
  "slide-number",
  "date-time",
  "br",
  "motion-step",
]);

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function isPlainRecord(value: unknown): value is Record<string, unknown> {
  if (!isRecord(value)) return false;
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}

function singleTextLeaf(node: CommonNode): string | undefined {
  if (node.children.length !== 1) return undefined;
  const only = node.children[0];
  if (only === undefined || only instanceof CommonNode) return undefined;
  const leaf = only as DeclarationText;
  return leaf.type === "#text" ? leaf.text : undefined;
}

function assertAllowedShapeChildren(
  node: CommonNode,
  ctx: CodegenContext,
): void {
  let childIndex = 0;
  for (const child of node.children) {
    if (!(child instanceof CommonNode)) continue;
    const label =
      child.id === undefined
        ? `${child.type}[${childIndex + 1}]`
        : `${child.type}[${child.id}]`;
    if (!shapeAllowedChildKinds.has(child.type)) {
      ctx.fail(
        "invalid-document",
        `shape declaration cannot contain ${JSON.stringify(child.type)} child`,
        `${ctx.path}/${label}`,
      );
    }
    childIndex += 1;
  }
}

function serializeGradientValue(
  value: unknown,
  ctx: CodegenContext,
): CodegenExpr | undefined {
  if (!isRecord(value)) return undefined;
  const type = value["type"];
  if (type === "linear-gradient") {
    const angle = value["angle"];
    const stops = value["stops"];
    if (typeof angle !== "number" || !Array.isArray(stops)) return undefined;
    const fn = ctx.useImport("linearGradient");
    const args = [
      ctx.emitValueExpr(angle, "@angle"),
      ...stops.map((stop, idx) => ctx.emitValueExpr(stop, `@stops[${idx}]`)),
    ];
    return expr(`${fn}(${args.join(", ")})`);
  }
  if (type === "radial-gradient") {
    const stops = value["stops"];
    if (!Array.isArray(stops)) return undefined;
    const fn = ctx.useImport("radialGradient");
    const args = stops.map((stop, idx) =>
      ctx.emitValueExpr(stop, `@stops[${idx}]`),
    );
    return expr(`${fn}(${args.join(", ")})`);
  }
  return undefined;
}

function serializeShapeStyleProp(
  style: unknown,
  ctx: CodegenContext,
): CodegenExpr {
  if (!isPlainRecord(style)) {
    ctx.fail(
      "unexpressible-value",
      "Shape.style must be a plain object",
      "@style",
    );
  }
  const parsed = shapeStyleSchema.safeParse(style);
  if (!parsed.success) {
    const issue = parsed.error.issues[0];
    const issuePath =
      issue !== undefined && issue.path.length > 0
        ? `@style.${issue.path.join(".")}`
        : "@style";
    ctx.fail(
      "unexpressible-value",
      issue?.message ?? "Shape.style cannot be expressed",
      issuePath,
    );
  }
  const entries: [string, unknown][] = [];
  for (const [key, entryValue] of Object.entries(style)) {
    if (entryValue === undefined) continue;
    if (key === "background") {
      const serializedImage = serializeImageDescriptorValue(entryValue, ctx);
      entries.push([key, serializedImage ?? entryValue]);
      continue;
    }
    entries.push([key, entryValue]);
  }
  return expr(ctx.formatProps(entries));
}

function collectShapeProps(
  node: CommonNode,
  ctx: CodegenContext,
): readonly (readonly [string, unknown])[] {
  const props = readInternalDeclarationProps(node);
  const extra = ctx.emitObjectExtraProps(props);
  const entries: [string, unknown][] = [];
  for (const [key, value] of Object.entries(props)) {
    if (value === undefined) continue;
    if (!shapeAllowedPropKeys.has(key)) {
      ctx.fail(
        "invalid-document",
        `shape declaration does not support property ${JSON.stringify(key)}`,
        `@${key}`,
      );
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
    if (key === "geometry") {
      entries.push([key, serializeGeometryProp(value, ctx)]);
      continue;
    }
    if (key === "style") {
      entries.push([key, serializeShapeStyleProp(value, ctx)]);
      continue;
    }
    entries.push([key, value]);
  }
  return entries;
}

function emitShapeVanilla(node: CommonNode, ctx: CodegenContext): string {
  assertAllowedShapeChildren(node, ctx);
  const callee = ctx.useImport("shape");
  const propsEntries = collectShapeProps(node, ctx);
  const leafText = singleTextLeaf(node);
  if (leafText !== undefined) {
    const args =
      propsEntries.length === 0
        ? [JSON.stringify(leafText)]
        : [JSON.stringify(leafText), ctx.formatProps(propsEntries)];
    return ctx.formatVanillaCall(callee, args);
  }
  if (node.children.length === 0) {
    const args =
      propsEntries.length === 0 ? [] : [ctx.formatProps(propsEntries)];
    return ctx.formatVanillaCall(callee, args);
  }
  const children = ctx.emitRichTextChildren(node.children);
  const contentArg = ctx.emitValueExpr(children.map((code) => expr(code)));
  const args =
    propsEntries.length === 0
      ? [contentArg]
      : [contentArg, ctx.formatProps(propsEntries)];
  return ctx.formatVanillaCall(callee, args);
}

function emitShapeReact(node: CommonNode, ctx: CodegenContext): string {
  assertAllowedShapeChildren(node, ctx);
  const tag = ctx.useImport("Shape");
  const propsEntries = collectShapeProps(node, ctx);
  const children =
    node.children.length === 0 ? [] : ctx.emitRichTextChildren(node.children);
  return ctx.formatJsxElement(tag, propsEntries, children);
}

/** Source codegen contribution for `shape` declarations and DrawingML gradient values. */
export const shapeCodegen = defineObjectCodegen({
  declarations: {
    shape: {
      emitVanilla: emitShapeVanilla,
      emitReact: emitShapeReact,
    },
  },
  valueSerializers: [serializeGradientValue],
});
