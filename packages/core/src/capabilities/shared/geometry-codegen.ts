import {
  expr,
  type CodegenContext,
  type CodegenExpr,
} from "#/kernel/codegen.ts";

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function formatSvgNumber(
  value: unknown,
  ctx: CodegenContext,
  propPath: string,
): string {
  if (typeof value !== "number" || !Number.isFinite(value)) {
    ctx.fail(
      "unexpressible-value",
      `Non-finite geometry coordinate ${String(value)} cannot be expressed in source`,
      propPath,
    );
  }
  return Object.is(value, -0) ? "0" : String(value);
}

function commandsToSvgPath(
  commands: readonly unknown[],
  ctx: CodegenContext,
  basePath: string,
): string | undefined {
  if (commands.length === 0) return undefined;
  const segments: string[] = [];
  for (let index = 0; index < commands.length; index += 1) {
    const command = commands[index];
    if (!isRecord(command) || typeof command["op"] !== "string") {
      return undefined;
    }
    const cmdPath = `${basePath}.commands[${index}]`;
    switch (command["op"]) {
      case "M":
      case "L": {
        if (index === 0 && command["op"] !== "M") return undefined;
        const x = formatSvgNumber(command["x"], ctx, `${cmdPath}.x`);
        const y = formatSvgNumber(command["y"], ctx, `${cmdPath}.y`);
        segments.push(`${command["op"]} ${x} ${y}`);
        break;
      }
      case "C": {
        if (index === 0) return undefined;
        const x1 = formatSvgNumber(command["x1"], ctx, `${cmdPath}.x1`);
        const y1 = formatSvgNumber(command["y1"], ctx, `${cmdPath}.y1`);
        const x2 = formatSvgNumber(command["x2"], ctx, `${cmdPath}.x2`);
        const y2 = formatSvgNumber(command["y2"], ctx, `${cmdPath}.y2`);
        const x = formatSvgNumber(command["x"], ctx, `${cmdPath}.x`);
        const y = formatSvgNumber(command["y"], ctx, `${cmdPath}.y`);
        segments.push(`C ${x1} ${y1} ${x2} ${y2} ${x} ${y}`);
        break;
      }
      case "Q": {
        if (index === 0) return undefined;
        const x1 = formatSvgNumber(command["x1"], ctx, `${cmdPath}.x1`);
        const y1 = formatSvgNumber(command["y1"], ctx, `${cmdPath}.y1`);
        const x = formatSvgNumber(command["x"], ctx, `${cmdPath}.x`);
        const y = formatSvgNumber(command["y"], ctx, `${cmdPath}.y`);
        segments.push(`Q ${x1} ${y1} ${x} ${y}`);
        break;
      }
      case "Z":
        if (index === 0) return undefined;
        segments.push("Z");
        break;
      default:
        return undefined;
    }
  }
  return segments.join(" ");
}

function trySerializeCustomAsPath(
  value: Record<string, unknown>,
  ctx: CodegenContext,
): CodegenExpr | undefined {
  if (value["connectionSites"] !== undefined) {
    return undefined;
  }
  const width = value["width"];
  const height = value["height"];
  const paths = value["paths"];
  if (
    typeof width !== "number" ||
    !Number.isFinite(width) ||
    width <= 0 ||
    typeof height !== "number" ||
    !Number.isFinite(height) ||
    height <= 0 ||
    !Array.isArray(paths) ||
    paths.length === 0
  ) {
    return undefined;
  }

  const firstPath = paths[0];
  if (!isRecord(firstPath)) return undefined;
  const uniformFill = firstPath["fill"];
  const uniformStroke = firstPath["stroke"];

  const svgStrings: string[] = [];
  for (let index = 0; index < paths.length; index += 1) {
    const entry = paths[index];
    if (!isRecord(entry) || !Array.isArray(entry["commands"])) {
      return undefined;
    }
    if (entry["fill"] !== uniformFill || entry["stroke"] !== uniformStroke) {
      return undefined;
    }
    const svg = commandsToSvgPath(
      entry["commands"],
      ctx,
      `@geometry.paths[${index}]`,
    );
    if (svg === undefined) return undefined;
    svgStrings.push(svg);
  }

  const pathFn = ctx.useImport("path");
  const dataExpr =
    svgStrings.length === 1
      ? JSON.stringify(svgStrings[0])
      : ctx.emitValueExpr(svgStrings, "@geometry.paths");
  const optionsObj: Record<string, unknown> = {
    viewBox: [width, height],
    ...(uniformFill === undefined ? {} : { fill: uniformFill }),
    ...(uniformStroke === undefined ? {} : { stroke: uniformStroke }),
  };
  return expr(
    `${pathFn}(${dataExpr}, ${ctx.emitValueExpr(optionsObj, "@geometry")})`,
  );
}

export function serializeGeometryProp(
  value: unknown,
  ctx: CodegenContext,
): unknown {
  if (typeof value === "string") return value;
  if (!isRecord(value)) {
    return expr(ctx.emitValueExpr(value, "@geometry"));
  }
  if (value["type"] === "preset" && typeof value["name"] === "string") {
    const presetFn = ctx.useImport("preset");
    const adjust = value["adjust"];
    if (adjust !== undefined) {
      if (!isRecord(adjust)) {
        ctx.fail(
          "unexpressible-value",
          "Preset geometry adjust must be a plain record",
          "@geometry.adjust",
        );
      }
      const definedAdjustEntries = Object.entries(adjust).filter(
        ([, entryValue]) => entryValue !== undefined,
      );
      if (definedAdjustEntries.length > 0) {
        return expr(
          `${presetFn}(${JSON.stringify(value["name"])}, ${ctx.emitValueExpr(adjust, "@geometry.adjust")})`,
        );
      }
    }
    return expr(`${presetFn}(${JSON.stringify(value["name"])})`);
  }
  if (value["type"] === "custom") {
    const asPath = trySerializeCustomAsPath(value, ctx);
    if (asPath !== undefined) return asPath;
  }
  return expr(ctx.emitValueExpr(value, "@geometry"));
}
