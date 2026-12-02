import type { z } from "zod";

import { motionPropKeySet } from "#/capabilities/shared/motion-schemas.ts";
import {
  CapabilityError,
  colorMapSchema,
  themeOverrideSchema,
  readInternalDeclarationProps,
} from "#/kernel/capability.ts";
import {
  defineObjectCodegen,
  parseCodegenSchemaProp,
  type CodegenContext,
  type CodegenExpr,
} from "#/kernel/codegen.ts";
import type { CommonNode } from "#/kernel/document.ts";

import {
  chartAllowedPropKeys,
  chartLegendSchema,
  chartPlotAreaSchema,
  chartStyleSchema,
  chartTitleSchema,
} from "./chart-schemas.ts";
import { resolveChartTopology } from "./chart-topology.ts";

const chartAllowedPropKeySet = new Set(chartAllowedPropKeys);
const objectMotionPropKeys = motionPropKeySet;

function validatePropWithSchema(
  schema: z.ZodType,
  value: unknown,
  propKey: string,
  ctx: CodegenContext,
): void {
  if (value === undefined) return;
  const parsed = schema.safeParse(value);
  if (!parsed.success) {
    const issue = parsed.error.issues[0];
    ctx.fail(
      "unexpressible-value",
      issue?.message ?? `Chart.${propKey} cannot be expressed`,
      `@${propKey}`,
    );
  }
}

function validateChartStructure(
  props: Readonly<Record<string, unknown>>,
  ctx: CodegenContext,
): void {
  try {
    resolveChartTopology(props);
  } catch (error) {
    if (!(error instanceof CapabilityError)) throw error;
    const field = error.details?.["field"];
    const path =
      typeof field === "string"
        ? field.replace(/\.(\d+)(?=\.|$)/gu, "[$1]")
        : "groups";
    ctx.fail("unexpressible-value", error.message, `@${path}`);
  }
  validatePropWithSchema(chartTitleSchema, props["title"], "title", ctx);
  validatePropWithSchema(chartLegendSchema, props["legend"], "legend", ctx);
  validatePropWithSchema(
    chartPlotAreaSchema,
    props["plotArea"],
    "plotArea",
    ctx,
  );
  validatePropWithSchema(chartStyleSchema, props["style"], "style", ctx);
}

function collectChartProps(
  node: CommonNode,
  ctx: CodegenContext,
): readonly (readonly [string, unknown])[] {
  if (node.children.length > 0) {
    ctx.fail("invalid-document", "Chart declaration cannot have children");
  }

  const props = readInternalDeclarationProps(node);
  const extra: Readonly<Record<string, CodegenExpr>> =
    ctx.emitObjectExtraProps(props);
  const entries: [string, unknown][] = [];

  for (const [key, value] of Object.entries(props)) {
    if (value === undefined) continue;
    if (!chartAllowedPropKeySet.has(key)) {
      ctx.fail(
        "invalid-document",
        `chart declaration does not support property ${JSON.stringify(key)}`,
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
    entries.push([
      key,
      key === "colorMapOverride"
        ? parseCodegenSchemaProp(ctx, key, value, colorMapSchema)
        : key === "themeOverride"
          ? parseCodegenSchemaProp(ctx, key, value, themeOverrideSchema)
          : value,
    ]);
  }

  return entries;
}

function emitChartVanilla(node: CommonNode, ctx: CodegenContext): string {
  const callee = ctx.useImport("chart");
  const propsEntries = collectChartProps(node, ctx);
  const formattedProps = ctx.formatProps(propsEntries);
  validateChartStructure(readInternalDeclarationProps(node), ctx);
  return ctx.formatVanillaCall(callee, [formattedProps]);
}

function emitChartReact(node: CommonNode, ctx: CodegenContext): string {
  const tag = ctx.useImport("Chart");
  const propsEntries = collectChartProps(node, ctx);
  const jsx = ctx.formatJsxElement(tag, propsEntries, []);
  validateChartStructure(readInternalDeclarationProps(node), ctx);
  return jsx;
}

/** Source codegen contribution for `chart` (`chart(props)` / `<Chart {...props} />`) declarations. */
export const chartCodegen = defineObjectCodegen({
  declarations: {
    chart: {
      emitVanilla: emitChartVanilla,
      emitReact: emitChartReact,
    },
  },
});
