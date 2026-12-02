import assert from "node:assert/strict";
import { mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";

import { runCheck, type Rule } from "@boringparts/verule";
import { it } from "vitest";

import config from "../verule.ts";

async function checkFixture(
  ruleId: string,
  files: Record<string, string>,
  projects: string[],
) {
  const cwd = await mkdtemp(join(tmpdir(), "pptxdk-verule-"));
  const previous = process.cwd();
  try {
    process.chdir(cwd);
    for (const project of projects) {
      files[project] = JSON.stringify({
        compilerOptions: {
          strict: true,
          module: "ESNext",
          moduleResolution: "bundler",
          target: "ESNext",
        },
        include: ["src/**/*.ts"],
      });
    }
    for (const [path, source] of Object.entries(files)) {
      const file = join(cwd, path);
      await mkdir(dirname(file), { recursive: true });
      await writeFile(file, source);
    }
    const rules: readonly Rule[] = (config.rules ?? []).filter(
      (rule) => rule.id === ruleId,
    );
    return await runCheck({ cwd, config: { projects, rules } });
  } finally {
    process.chdir(previous);
    await rm(cwd, { recursive: true, force: true });
  }
}

it("restricts capability and chart family imports at their actual resolved module", async () => {
  const core = "packages/core/src/capabilities";
  const chart = core + "/chart";
  const report = await checkFixture(
    "capability-encapsulation",
    {
      [chart + "/entry.ts"]: "export { draw } from './groups/bar/draw';",
      [chart + "/groups/bar/draw.ts"]: "export const draw = 1;",
      [chart + "/groups/line/draw.ts"]: "export { draw } from '../bar/draw';",
      [core + "/shape/index.ts"]: "import '../chart/groups/bar/draw';",
      "packages/react/src/view.ts": [
        "import '../../core/src/capabilities/chart/entry';",
        "import '../../core/src/capabilities/chart/groups/bar/draw';",
        "import '@pptxdk/core/capabilities/chart/private';",
        "export function load(path: string) { return import(path); }",
      ].join("\n"),
    },
    ["packages/core/tsconfig.json", "packages/react/tsconfig.json"],
  );
  assert.deepEqual(
    report.diagnostics.map((d) => [d.at.file, d.at.line]),
    [
      [chart + "/groups/line/draw.ts", 1],
      [core + "/shape/index.ts", 1],
      ["packages/react/src/view.ts", 2],
      ["packages/react/src/view.ts", 3],
    ],
  );
  assert.ok(report.gaps.some((g) => g.kind === "dynamic-module-specifier"));
});

it("distinguishes handwritten property allowlists from schema keys and enum values", async () => {
  const file = "packages/core/src/capabilities/chart/options.ts";
  const report = await checkFixture(
    "schema-shape-keys",
    {
      [file]: [
        "declare const schema: { shape: { color: unknown; width: unknown } };",
        "export const allowedPropKeys = Object.keys(schema.shape);",
        "export const allowedStyleKeys = ['color', 'width'] as const;",
        "const permitted = new Set(['width']);",
        "export const unknown = Object.keys(schema.shape).filter(key => !permitted.has(key));",
        "export const valid = (position: string) => ['top','bottom'].includes(position);",
        "export const other = (props: object) => Object.keys(props).filter(k => !['color'].includes(k));",
        "const permittedNames = ['opacity'];",
        "export function inEntries(props: object) { for (const [name] of Object.entries(props)) if (permittedNames.includes(name)) return name; }",
        "const values = ['top'];",
        "export const allowedExtraKeys = [...Object.keys(schema.shape), 'synthetic'];",
        "export function inValues(props: Record<string,string>) { for (const [,value] of Object.entries(props)) if (values.includes(value)) return value; }",
      ].join("\n"),
    },
    ["packages/core/tsconfig.json"],
  );
  assert.deepEqual(
    report.diagnostics.map((d) => d.at.line),
    [3, 4, 7, 8],
  );
  assert.ok(report.gaps.some((g) => g.kind === "composed-property-keys"));
});

it("follows every public package entry, aliases and type signatures without inspecting private values", async () => {
  const prefix = "packages/pptxdk/";
  const report = await checkFixture(
    "public-api-exports",
    {
      [prefix + "package.json"]: JSON.stringify({
        name: "@officedk/pptxdk",
        dependencies: {
          zod: "*",
          fontkit: "*",
          "@xmldom/xmldom": "*",
          "@babel/traverse": "*",
        },
        exports: {
          ".": { source: "./src/index.ts" },
          "./drawing": { source: "./src/drawing.ts" },
          "./default": { source: "./src/default.ts" },
        },
      }),
      [prefix + "src/index.ts"]:
        "export { flat, explicitButInferred } from './schemas';",
      [prefix + "src/default.ts"]:
        "import { z } from 'zod'; export default z.string();",
      [prefix + "src/drawing.ts"]: "export * from './barrel';",
      [prefix + "src/barrel.ts"]:
        "export { raw as options } from './schemas'; export type { Options, Unknown, Parser, Visitor } from './types';",
      [prefix + "src/schemas.ts"]: [
        "import { z } from 'zod';",
        "export const flat: z.ZodType<string> = z.string();",
        "export const raw = z.object({});",
        "export const explicitButInferred = flat;",
        "export const privateSchema = z.object({});",
      ].join("\n"),
      [prefix + "src/types.ts"]: [
        "import type { ZodObject as ObjectType } from 'zod';",
        "import type { Font as InternalFont } from 'fontkit';",
        "type PrivateAlias = InternalFont;",
        "export interface Options { nested: { schema: ObjectType; font: PrivateAlias } }",
        "export type Visitor = import('@babel/traverse').Visitor;",
        "export type Parser = import('@xmldom/xmldom').DOMParser;",
        "export type Unknown = import('unavailable-library').Unknown;",
      ].join("\n"),
      "node_modules/zod/index.d.ts":
        "export interface ZodType<T> { parse(x: unknown): T }; export interface ZodObject extends ZodType<object> { shape: object }; export declare namespace z { export type ZodType<T> = import('zod').ZodType<T>; function string(): ZodType<string>; function object(s: object): ZodObject; }",
      "node_modules/@types/babel__traverse/index.d.ts":
        "export interface Visitor { enter(): void }",
      "node_modules/@xmldom/xmldom/index.d.ts":
        "export declare class DOMParser { parse(s:string): object }",
      "node_modules/fontkit/index.d.ts":
        "export interface Font { family: string }",
    },
    [prefix + "tsconfig.json"],
  );
  const diagnostics = report.diagnostics.map((d) => [
    d.at.file.slice(prefix.length),
    d.at.line,
  ]);
  assert.deepEqual(
    diagnostics.filter(([f]) => f === "src/schemas.ts"),
    [
      ["src/schemas.ts", 3],
      ["src/schemas.ts", 4],
    ],
  );
  assert.ok(
    report.diagnostics.some((d) => d.at.file === prefix + "src/default.ts"),
  );
  assert.ok(report.diagnostics.some((d) => d.message.includes("ZodObject")));
  assert.ok(report.diagnostics.some((d) => d.message.includes("fontkit")));
  assert.ok(
    report.diagnostics.some((d) => d.message.includes("@xmldom/xmldom")),
  );
  assert.ok(
    report.diagnostics.some((d) => d.message.includes("@babel/traverse")),
  );
  assert.ok(report.gaps.some((g) => g.kind === "unresolved-public-type"));
});
