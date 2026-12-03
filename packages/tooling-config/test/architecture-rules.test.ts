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
        "const manual = new Set(['left', 'right']);",
        "export function aliased(props: object) { const keys = Object.keys(props); for (const key of keys) if (manual.has(key)) return key; }",
        "const lookup = { color: true, width: true } as const;",
        "export function objectLookup(props: object) { for (const key of Object.keys(props)) if (Object.hasOwn(lookup, key)) return key; }",
        "const inLookup = { height: true, depth: false };",
        "export function inObjectLookup(props: object) { for (const key of Object.keys(props)) if (key in inLookup) return key; }",
        "export function schemaLookup(props: object) { for (const key of Object.keys(props)) if (Object.hasOwn(schema.shape, key) || key in schema.shape) return key; }",
        "const cycleA: string[] = cycleB; const cycleB: string[] = cycleA;",
        "export function cycleKeys() { for (const key of cycleA) if (['x'].includes(key)) return key; }",
      ].join("\n"),
    },
    ["packages/core/tsconfig.json"],
  );
  assert.deepEqual(
    report.diagnostics.map((d) => d.at.line),
    [3, 4, 7, 8, 13, 15, 17],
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
          "@babel/parser": "*",
          "@xmldom/xmldom": "*",
          "@babel/traverse": "*",
        },
        exports: {
          ".": { source: "./src/index.ts" },
          "./drawing": { source: "./src/drawing.ts" },
          "./default": { source: "./src/default.ts" },
        },
      }),
      [prefix + "src/index.ts"]: [
        "export { flat, explicitButInferred, branded, intersectionBranded } from './schemas';",
        "import { parse } from '@babel/parser';",
        "import { flat } from './schemas';",
        "export function program() { return parse('1').program; }",
        "export function scalar() { return parse('1').program.body.length; }",
        "export function getFlat() { return flat; }",
      ].join("\n"),
      [prefix + "src/default.ts"]:
        "import { z } from 'zod'; export default z.string();",
      [prefix + "src/drawing.ts"]: "export * from './barrel';",
      [prefix + "src/barrel.ts"]:
        "export { raw as options } from './schemas'; export type { Options, Unknown, Parser, Visitor, BrandedType } from './types';",
      [prefix + "src/schemas.ts"]: [
        "import { z } from 'zod';",
        "export const flat: z.ZodType<string> = z.string();",
        "export const raw = z.object({});",
        "export const explicitButInferred = flat;",
        "export const privateSchema = z.object({});",
        "export const branded = z.string().brand<'name'>();",
        "export const intersectionBranded = z.intersectionBrand();",
      ].join("\n"),
      [prefix + "src/types.ts"]: [
        "import type { ZodObject as ObjectType, $ZodBranded } from 'zod';",
        "import type { Font as InternalFont } from 'fontkit';",
        "type PrivateAlias = InternalFont;",
        "export interface Options { nested: { schema: ObjectType; font: PrivateAlias } }",
        "export type Visitor = import('@babel/traverse').Visitor;",
        "export type Parser = import('@xmldom/xmldom').DOMParser;",
        "export type BrandedType = $ZodBranded<import('zod').ZodType<string>, 'name'>;",
        "export type Unknown = import('unavailable-library').Unknown;",
      ].join("\n"),
      "node_modules/zod/index.d.ts": [
        "export interface $ZodTypeInternals<O, I> { output: O; input: I }",
        "export interface $ZodBranded<T, B> { _zod: T; _brand: B }",
        "export interface ZodType<T, I = T, Internals = $ZodTypeInternals<T, I>> { parse(x: unknown): T; brand<B>(): $ZodBranded<ZodType<T>, B> }",
        "export interface ZodObject extends ZodType<object> { shape: object }",
        "export declare namespace z { export type ZodType<T> = import('zod').ZodType<T>; function string(): ZodType<string>; function object(s: object): ZodObject; function intersectionBrand(): ZodType<string> & { _brand: 'id' }; }",
      ].join("\n"),
      "node_modules/@babel/parser/index.d.ts":
        "export declare function parse(input: string): { program: import('@babel/types').Program };",
      "node_modules/@babel/types/index.d.ts":
        "export interface Program { body: unknown[] }",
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
      ["src/schemas.ts", 6],
      ["src/schemas.ts", 7],
    ],
  );
  assert.deepEqual(
    diagnostics.filter(([f]) => f === "src/index.ts"),
    [["src/index.ts", 4]],
  );
  assert.ok(
    report.diagnostics.some((d) => d.at.file === prefix + "src/default.ts"),
  );
  assert.ok(
    report.diagnostics.some((d) => d.message.includes("@babel/types.Program")),
  );
  assert.ok(
    report.diagnostics.some((d) => d.message.includes("zod.$ZodBranded")),
  );
  assert.ok(
    !report.diagnostics.some((d) => d.message.includes("$ZodTypeInternals")),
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
