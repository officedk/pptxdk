import { serializeImageDescriptorValue } from "#/capabilities/shared/image-codegen.ts";
import {
  headerFooterSchema,
  layoutPlaceholderSpecSchema,
  masterPlaceholderSpecSchema,
  placeholderRoleSchema,
} from "#/kernel/capability.ts";
import {
  defineSlideCodegen,
  expr,
  serializeValidatedValue,
  type CodegenContext,
  type CodegenExpr,
} from "#/kernel/codegen.ts";

const masterOrLayoutPathPattern =
  /^deck\/slide-master\[[^\]]+\](?:\/slide-layout\[[^\]]+\])?$/u;

function isPlainRecord(value: unknown): value is Record<string, unknown> {
  if (typeof value !== "object" || value === null || Array.isArray(value)) {
    return false;
  }
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}

function serializePlaceholderStyleValue(
  style: Record<string, unknown>,
  ctx: CodegenContext,
): CodegenExpr {
  const entries: [string, unknown][] = [];
  for (const [key, value] of Object.entries(style)) {
    if (value === undefined) continue;
    if (key === "background") {
      const serializedImage = serializeImageDescriptorValue(value, ctx);
      entries.push([key, serializedImage ?? value]);
      continue;
    }
    entries.push([key, value]);
  }
  return expr(ctx.formatProps(entries));
}

function serializeMasterOrLayoutPlaceholderSpec(
  value: unknown,
  ctx: CodegenContext,
): CodegenExpr | undefined {
  if (
    !masterOrLayoutPathPattern.test(ctx.path) ||
    !isPlainRecord(value) ||
    !placeholderRoleSchema.safeParse(value["type"]).success
  ) {
    return undefined;
  }

  const parsed = (
    ctx.path.includes("/slide-layout[")
      ? layoutPlaceholderSpecSchema
      : masterPlaceholderSpecSchema
  ).safeParse(value);
  if (!parsed.success) {
    const issue = parsed.error.issues[0];
    ctx.fail(
      "unexpressible-value",
      `Invalid placeholder declaration: ${issue?.message ?? "invalid value"}`,
      "@placeholders",
    );
  }

  const specEntries: [string, unknown][] = [];
  for (const [key, entryValue] of Object.entries(value)) {
    if (entryValue === undefined) continue;
    if (key === "style") {
      if (!isPlainRecord(entryValue)) {
        ctx.fail(
          "unexpressible-value",
          "Placeholder.style must be a plain object",
          "@placeholders.style",
        );
      }
      specEntries.push([
        "style",
        serializePlaceholderStyleValue(entryValue, ctx),
      ]);
      continue;
    }
    specEntries.push([key, entryValue]);
  }

  return expr(ctx.formatProps(specEntries));
}

/** Source codegen contribution for `SlideMaster` and `SlideLayout` `headerFooter` and placeholder specs. */
export const mastersCodegen = defineSlideCodegen({
  slideProps: {
    headerFooter: (value, ctx) =>
      serializeValidatedValue(
        "headerFooter",
        (candidate) => headerFooterSchema.safeParse(candidate),
        value,
        ctx,
      ),
  },
  valueSerializers: [serializeMasterOrLayoutPlaceholderSpec],
});
