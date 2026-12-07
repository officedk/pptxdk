import assert from "node:assert/strict";
import { mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";

import { runCheck, type Rule } from "@boringparts/verule";
import { it } from "vitest";

import { createTestOutputExitRule } from "../rules/test-output-exit.ts";
import { createTestSeamRule } from "../rules/test-seam.ts";
import config from "../verule.ts";

async function checkFixture(
  ruleId: string,
  files: Record<string, string>,
  projects: string[],
  compilerOptions: Record<string, unknown> = {},
  ruleOverride?: Rule,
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
          ...compilerOptions,
        },
        include: [
          "src/**/*.ts",
          "test/**/*.ts",
          "test/**/*.tsx",
          "scripts/**/*.ts",
          "scripts/**/*.tsx",
        ],
      });
    }
    for (const [path, source] of Object.entries(files)) {
      const file = join(cwd, path);
      await mkdir(dirname(file), { recursive: true });
      await writeFile(file, source);
    }
    const rules: readonly Rule[] = ruleOverride
      ? [ruleOverride]
      : (config.rules ?? []).filter((rule) => rule.id === ruleId);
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

it("blocks @types/node exposure on cross-platform entries while allowing ./node and isolating visited caches per entry", async () => {
  const prefix = "packages/pptxdk/";
  const report = await checkFixture(
    "public-api-exports",
    {
      [prefix + "package.json"]: JSON.stringify({
        name: "@officedk/pptxdk",
        exports: {
          // Put ./node first to ensure shared symbol traversal does not hide leaks on later entries.
          "./node": { source: "./src/node.ts" },
          ".": { source: "./src/index.ts" },
          "./react": { source: "./src/react.ts" },
          "./vanilla": { source: "./src/vanilla.ts" },
          "./capabilities": { source: "./src/capabilities.ts" },
          "./preview": { source: "./src/preview.ts" },
        },
      }),
      [prefix + "src/shared.ts"]: [
        "import type { URL } from 'node:url';",
        "export interface SharedNodePayload { raw: Buffer; location: URL }",
        "export interface SharedPortable { bytes: Uint8Array }",
      ].join("\n"),
      [prefix + "src/node.ts"]: [
        "import type { Stats } from 'node:fs';",
        "export type { SharedNodePayload, SharedPortable } from './shared';",
        "export function statBuffer(buf: Buffer): Stats { throw new Error(String(buf.byteLength)); }",
      ].join("\n"),
      [prefix + "src/index.ts"]: [
        "export type { SharedNodePayload, SharedPortable } from './shared';",
        "export function readBytes(buf: Buffer): Uint8Array { return buf; }",
      ].join("\n"),
      [prefix + "src/react.ts"]:
        "export type { SharedPortable } from './shared';",
      [prefix + "src/vanilla.ts"]:
        "export type { SharedPortable } from './shared';",
      [prefix + "src/capabilities.ts"]:
        "export type { SharedPortable } from './shared';",
      [prefix + "src/preview.ts"]: [
        "export type { SharedNodePayload } from './shared';",
        "export function fromUrl(url: import('node:url').URL): string { return url.href; }",
      ].join("\n"),
      "node_modules/@types/node/package.json": JSON.stringify({
        name: "@types/node",
        types: "index.d.ts",
      }),
      "node_modules/@types/node/index.d.ts": [
        "declare class Buffer extends Uint8Array {}",
        "declare module 'node:url' { export class URL { href: string } }",
        "declare module 'node:fs' { export interface Stats { size: number } }",
      ].join("\n"),
    },
    [prefix + "tsconfig.json"],
    { types: ["node"] },
  );

  const nodeDiagnostics = report.diagnostics.filter(
    (d) => d.at.file === prefix + "src/node.ts",
  );
  assert.deepEqual(nodeDiagnostics, []);
  assert.ok(
    report.diagnostics.some(
      (d) =>
        d.at.file === prefix + "src/index.ts" &&
        d.message.includes("node.Buffer"),
    ),
  );
  assert.ok(
    report.diagnostics.some(
      (d) =>
        d.at.file === prefix + "src/preview.ts" &&
        d.message.includes("node.URL"),
    ),
  );
  assert.ok(
    report.diagnostics.some(
      (d) =>
        d.at.file === prefix + "src/shared.ts" &&
        d.message.includes("of .") &&
        d.message.includes("node.Buffer"),
    ),
  );
  assert.ok(
    report.diagnostics.some(
      (d) =>
        d.at.file === prefix + "src/shared.ts" &&
        d.message.includes("of ./preview") &&
        d.message.includes("node.URL"),
    ),
  );
});

it("blocks static and dynamic dependencies from cross-platform pptxdk entries to Node-host modules and packages while allowing ./node and CLI and recording dynamic import gaps", async () => {
  const prefix = "packages/pptxdk/";
  const report = await checkFixture(
    "core-boundaries",
    {
      [prefix + "package.json"]: JSON.stringify({
        name: "@officedk/pptxdk",
        exports: {
          ".": { source: "./src/index.ts" },
          "./react": { source: "./src/react.ts" },
          "./vanilla": { source: "./src/vanilla.ts" },
          "./capabilities": { source: "./src/capabilities.ts" },
          "./preview": { source: "./src/preview.ts" },
          "./node": { source: "./src/node.ts" },
        },
      }),
      [prefix + "src/index.ts"]: [
        "export { runHelper } from './helper';",
        "export function loadDynamic(target: string) { return import(target); }",
      ].join("\n"),
      [prefix + "src/helper.ts"]: [
        "import './node';",
        "export { deepLeak } from './deep-helper';",
        "export async function runHelper() { return import('@resvg/resvg-js'); }",
      ].join("\n"),
      [prefix + "src/deep-helper.ts"]:
        "export async function deepLeak() { return import('./node'); }",
      [prefix + "src/react.ts"]: "import 'esbuild'; export const reactOk = 1;",
      [prefix + "src/vanilla.ts"]:
        "import '@babel/parser'; export const vanillaOk = 1;",
      [prefix + "src/capabilities.ts"]: [
        "import './bundled-fonts';",
        "import './system-fonts/linux';",
        "export const capsOk = 1;",
      ].join("\n"),
      [prefix + "src/preview.ts"]: [
        "import '@boringparts/cli-contract';",
        "import './source-placement';",
        "export async function runCliLeak() { return import('./cli-commands'); }",
      ].join("\n"),
      [prefix + "src/node.ts"]: [
        "import 'esbuild';",
        "import '@resvg/resvg-js';",
        "import '@babel/traverse';",
        "import '@boringparts/cli-contract';",
        "import './bundled-fonts';",
        "import './system-fonts';",
        "import './system-fonts/linux';",
        "import './source-placement';",
        "export const nodeOk = 1;",
      ].join("\n"),
      [prefix + "src/cli.ts"]: [
        "import { nodeCliOutput } from '@boringparts/cli-contract/node';",
        "import './cli-commands';",
        "export { nodeCliOutput };",
      ].join("\n"),
      [prefix + "src/cli-commands.ts"]: [
        "import './node';",
        "export const cliCmd = 1;",
      ].join("\n"),
      [prefix + "src/bundled-fonts.ts"]: "export const bundled = 1;",
      [prefix + "src/system-fonts.ts"]: "export const sys = 1;",
      [prefix + "src/system-fonts/linux.ts"]: "export const linux = 1;",
      [prefix + "src/source-placement.ts"]: "export const placement = 1;",
    },
    [prefix + "tsconfig.json"],
  );

  assert.deepEqual(
    report.diagnostics.map((d) => [d.at.file.slice(prefix.length), d.at.line]),
    [
      ["src/capabilities.ts", 1],
      ["src/capabilities.ts", 2],
      ["src/deep-helper.ts", 1],
      ["src/helper.ts", 1],
      ["src/helper.ts", 3],
      ["src/preview.ts", 1],
      ["src/preview.ts", 2],
      ["src/preview.ts", 3],
      ["src/react.ts", 1],
      ["src/vanilla.ts", 1],
    ],
  );
  assert.ok(
    report.gaps.some(
      (g) =>
        g.kind === "dynamic-module-specifier" &&
        g.at?.file === prefix + "src/index.ts",
    ),
  );
});

it("blocks Node-host modules and packages in core, react, and preview production source while ignoring test directories", async () => {
  const report = await checkFixture(
    "core-boundaries",
    {
      "packages/core/src/index.ts": [
        "import '@resvg/resvg-js';",
        "export async function load(spec: string) { return import(spec); }",
      ].join("\n"),
      "packages/core/src/capabilities/text/entry.ts":
        "export async function bad() { return import('@babel/parser'); }",
      "packages/core/src/capabilities/text/test/text.test.ts":
        "import 'esbuild'; export const ok = 1;",
      "packages/react/src/index.ts": [
        "import '@officedk/pptxdk/node';",
        "import 'esbuild';",
      ].join("\n"),
      "packages/preview/src/index.ts": [
        "import '@resvg/resvg-js';",
        "import '@boringparts/cli-contract/node';",
      ].join("\n"),
    },
    [
      "packages/core/tsconfig.json",
      "packages/react/tsconfig.json",
      "packages/preview/tsconfig.json",
    ],
  );

  assert.deepEqual(
    report.diagnostics.map((d) => [d.at.file, d.at.line]),
    [
      ["packages/core/src/capabilities/text/entry.ts", 1],
      ["packages/core/src/index.ts", 1],
      ["packages/preview/src/index.ts", 1],
      ["packages/preview/src/index.ts", 2],
      ["packages/react/src/index.ts", 1],
      ["packages/react/src/index.ts", 2],
    ],
  );
  assert.ok(
    report.gaps.some(
      (g) =>
        g.kind === "dynamic-module-specifier" &&
        g.at?.file === "packages/core/src/index.ts",
    ),
  );
});

const outputFixture = {
  "packages/pptxdk/src/results.ts": [
    "export type BuildResult = { readonly pptx: Uint8Array; readonly report: string };",
    "export type EmitResult = { readonly pptx: Uint8Array; readonly report: string };",
    "export type Structured = { readonly pptx: Uint8Array; readonly report: string };",
  ].join("\n"),
  "packages/pptxdk/src/api.ts": [
    "import type { BuildResult, EmitResult, Structured } from './results';",
    "export declare function build(): Promise<BuildResult>;",
    "export declare function emit(): Promise<EmitResult>;",
    "export declare function createPresentation(): Promise<BuildResult>;",
    "export type AliasedBuild = Promise<BuildResult>;",
    "export declare function aliasBuild(): AliasedBuild;",
    "export type DirectBuild = BuildResult;",
    "export declare function directBuild(): DirectBuild;",
    "export type Boxed<T> = { readonly value: T };",
    "export declare function boxedBuild(): Boxed<BuildResult>;",
    "export interface Wrapper { readonly item: BuildResult }",
    "export declare function interfaceBuild(): Wrapper;",
    "export declare function objectBuild(): { readonly out: BuildResult };",
    "export declare function nestedObjectEmit(): Promise<{ readonly nested: { readonly res: EmitResult } }>;",
    "export declare function tupleBuild(): [string, BuildResult];",
    "export declare function readonlyTupleEmit(): readonly [number, Promise<EmitResult>];",
    "export declare function arrayBuild(): BuildResult[];",
    "export declare function readonlyArrayBuild(): ReadonlyArray<BuildResult>;",
    "export declare function recordEmit(): Record<string, EmitResult>;",
    "export declare function indexSignatureEmit(): { readonly [key: string]: EmitResult };",
    "export declare function mapBuild(): Map<string, BuildResult>;",
    "export declare function unionBuild(): { readonly ok: false } | { readonly ok: true; readonly data: BuildResult };",
    "export interface Meta { readonly version: number }",
    "export declare function intersectionEmit(): Meta & { readonly result: EmitResult };",
    "export declare function buildStructured(): Promise<Structured>;",
    "export type UnrelatedAlias = Structured;",
    "export declare function unrelatedAlias(): UnrelatedAlias;",
    "export interface CyclicNode { readonly self: CyclicNode; readonly children: CyclicNode[]; readonly label: string }",
    "export declare function cyclic(): CyclicNode;",
    "export type RecursiveTuple = [string, RecursiveTuple][];",
    "export declare function recursiveTuple(): RecursiveTuple;",
    "export declare function bytes(): Uint8Array;",
    "export declare function bufferBytes(): Buffer;",
  ].join("\n"),
  "packages/pptxdk/test/ordinary.test.ts": [
    "import { aliasBuild, arrayBuild, boxedBuild, bufferBytes, build, buildStructured, bytes, createPresentation, cyclic, directBuild, emit, indexSignatureEmit, interfaceBuild, intersectionEmit, mapBuild, nestedObjectEmit, objectBuild, readonlyArrayBuild, readonlyTupleEmit, recordEmit, recursiveTuple, tupleBuild, unionBuild, unrelatedAlias } from '../src/api';",
    "export async function run() {",
    "  await build();",
    "  await emit();",
    "  await createPresentation();",
    "  await aliasBuild();",
    "  await buildStructured();",
    "  await directBuild();",
    "  await boxedBuild();",
    "  await objectBuild();",
    "  await nestedObjectEmit();",
    "  await interfaceBuild();",
    "  await tupleBuild();",
    "  await readonlyTupleEmit();",
    "  await arrayBuild();",
    "  await recordEmit();",
    "  await mapBuild();",
    "  await unionBuild();",
    "  await intersectionEmit();",
    "  await readonlyArrayBuild();",
    "  await indexSignatureEmit();",
    "  await unrelatedAlias();",
    "  cyclic().self.children.length;",
    "  recursiveTuple().length;",
    "  bytes().subarray(0);",
    "  bufferBytes().subarray(0);",
    "}",
  ].join("\n"),
  "packages/pptxdk/test/support/helper.ts": [
    "import { build } from '../../src/api';",
    "export async function prepare() {",
    "  await build();",
    "}",
  ].join("\n"),
  "packages/pptxdk/test/acceptance/acceptance-runner.ts": [
    "import { build, emit } from '../../src/api';",
    "export async function runScenario() {",
    "  await build();",
    "  await emit();",
    "}",
  ].join("\n"),
  "packages/pptxdk/test/generative/oracle-runner.ts": [
    "import { build, emit } from '../../src/api';",
    "export async function runOracle() {",
    "  await build();",
    "  await emit();",
    "}",
  ].join("\n"),
  "packages/pptxdk/test/cli/cli.test.ts": [
    "import { build } from '../../src/api';",
    "export async function runCli() {",
    "  await build();",
    "}",
  ].join("\n"),
  "packages/pptxdk/src/production.ts": [
    "import { build } from './api';",
    "export async function generate() { return build(); }",
  ].join("\n"),
};

it("allows BuildResult and EmitResult calls only in registered scenario, property oracle, and CLI exits and governs object, tuple, alias, and Promise wrappers by return type", async () => {
  const rule = createTestOutputExitRule([
    {
      file: "packages/pptxdk/test/acceptance/acceptance-runner.ts",
      reason: "Capability scenario runner fixture",
    },
    {
      file: "packages/pptxdk/test/generative/oracle-runner.ts",
      reason: "Generative property oracle runner fixture",
    },
    {
      file: "packages/pptxdk/test/cli/cli.test.ts",
      reason: "CLI behavior fixture",
    },
  ]);
  const report = await checkFixture(
    "test-output-exit",
    { ...outputFixture },
    ["packages/pptxdk/tsconfig.json"],
    { types: ["node"] },
    rule,
  );
  assert.deepEqual(
    [...new Set(report.diagnostics.map((d) => d.at.file))],
    [
      "packages/pptxdk/test/ordinary.test.ts",
      "packages/pptxdk/test/support/helper.ts",
    ],
  );
  assert.deepEqual(
    report.diagnostics
      .filter((d) => d.at.file === "packages/pptxdk/test/ordinary.test.ts")
      .map((d) => d.at.line),
    [3, 4, 5, 6, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21],
  );
  assert.deepEqual(
    report.diagnostics
      .filter((d) => d.at.file === "packages/pptxdk/test/support/helper.ts")
      .map((d) => d.at.line),
    [3],
  );
  assert.ok(
    !report.diagnostics.some(
      (d) => d.at.file === "packages/pptxdk/src/production.ts",
    ),
  );
});

it("fails on stale or unexplained test-output exemptions", async () => {
  const report = await checkFixture(
    "test-output-exit",
    {
      "packages/pptxdk/test/acceptance/acceptance-runner.ts":
        "export const runner = 1;",
    },
    ["packages/pptxdk/tsconfig.json"],
    {},
    createTestOutputExitRule([
      {
        file: "packages/pptxdk/test/removed-runner.ts",
        reason: "Removed runner",
      },
      {
        file: "packages/pptxdk/test/acceptance/acceptance-runner.ts",
        reason: " ",
      },
    ]),
  );
  assert.deepEqual(
    report.diagnostics.map((d) => [d.at.file, d.at.line, d.message]),
    [
      [
        "packages/pptxdk/test/acceptance/acceptance-runner.ts",
        1,
        'Exemption "packages/pptxdk/test/acceptance/acceptance-runner.ts" must state a reason.',
      ],
      [
        "packages/pptxdk/test/removed-runner.ts",
        1,
        'Exemption "packages/pptxdk/test/removed-runner.ts" no longer exists; remove the stale entry.',
      ],
    ],
  );
});

it("reports test-output exemptions scoped to a test-less project before the early return", async () => {
  const report = await checkFixture(
    "test-output-exit",
    {
      "packages/react/src/index.ts": "export const react = 1;",
    },
    ["packages/react/tsconfig.json"],
    {},
    createTestOutputExitRule([
      {
        file: "packages/react/test/stale.test.ts",
        reason: "Stale exemption",
      },
    ]),
  );
  assert.deepEqual(
    report.diagnostics.map((d) => [d.at.file, d.message]),
    [
      [
        "packages/react/test/stale.test.ts",
        'Exemption "packages/react/test/stale.test.ts" no longer exists; remove the stale entry.',
      ],
    ],
  );
});

const seamFixture = {
  "packages/pptxdk/package.json": JSON.stringify({
    name: "@officedk/pptxdk",
    imports: {
      "#/*": { source: "./src/*" },
    },
    bin: { pptxdk: "./dist/cli.js" },
    exports: {
      ".": { source: "./src/index.ts" },
      "./capabilities": { source: "./src/capabilities.ts" },
      "./capabilities/*": { source: "./src/capabilities/*/entry.ts" },
      "./react": { source: "./src/react.ts" },
      "./vanilla": { source: "./src/vanilla.ts" },
      "./node": { source: "./src/node.ts" },
      "./preview": { source: "./src/preview.ts" },
    },
  }),
  "packages/core/package.json": JSON.stringify({
    name: "@pptxdk/core",
    private: true,
    imports: {
      "#/*": { source: "./src/*" },
    },
    exports: {
      ".": { source: "./src/index.ts" },
      "./kernel": { source: "./src/kernel.ts" },
      "./document": { source: "./src/document.ts" },
      "./capabilities/*": { source: "./src/capabilities/*/entry.ts" },
    },
  }),
  "packages/preview/package.json": JSON.stringify({
    name: "@pptxdk/preview",
    private: true,
    exports: {
      ".": { source: "./src/index.ts" },
      "./png": { source: "./src/png.ts" },
    },
  }),
  "packages/react/package.json": JSON.stringify({
    name: "@pptxdk/react",
    private: true,
    exports: {
      ".": { source: "./src/index.ts" },
    },
  }),
  "packages/tooling-config/package.json": JSON.stringify({
    name: "@pptxdk/tooling-config",
    private: true,
    exports: {
      ".": { source: "./verule.ts" },
      "./rules/test-seam": { source: "./rules/test-seam.ts" },
    },
  }),
  "packages/validation/package.json": JSON.stringify({
    name: "@pptxdk/validation",
    private: true,
    exports: {
      ".": { source: "./src/index.ts" },
    },
  }),
  "examples/aether-link/package.json": JSON.stringify({
    name: "@pptxdk/aether-link",
    private: true,
    exports: {
      ".": { source: "./src/index.ts" },
    },
  }),
  "packages/pptxdk/src/index.ts": "export const publicValue = 1;",
  "packages/pptxdk/src/capabilities.ts": "export const capabilityValue = 1;",
  "packages/pptxdk/src/capabilities/shape/entry.ts":
    "export const shapeValue = 1;",
  "packages/pptxdk/src/react.ts": "export const reactValue = 1;",
  "packages/pptxdk/src/vanilla.ts": "export const vanillaValue = 1;",
  "packages/pptxdk/src/node.ts": "export const nodeValue = 1;",
  "packages/pptxdk/src/preview.ts": "export const previewValue = 1;",
  "packages/pptxdk/src/internal.ts": "export const internalValue = 1;",
  "packages/core/src/index.ts": "export const coreValue = 1;",
  "packages/core/src/kernel.ts": "export const kernelValue = 1;",
  "packages/core/src/document.ts": "export const documentValue = 1;",
  "packages/core/src/capabilities/shape/entry.ts":
    "export const coreShapeValue = 1;",
  "packages/core/src/capabilities/chart/private.ts":
    "export const privateChart = 1;",
  "packages/preview/src/index.ts": "export const previewPackageValue = 1;",
  "packages/preview/src/png.ts": "export const pngValue = 1;",
  "packages/react/src/index.ts": "export const reactPackageValue = 1;",
  "packages/tooling-config/verule.ts": "export default {};",
  "packages/tooling-config/rules/test-seam.ts":
    "export const createTestSeamRule = () => undefined;",
  "packages/validation/src/index.ts":
    "export const validate = () => undefined;",
  "examples/aether-link/src/index.ts": "export const AetherLinkDeck = 1;",
  "examples/aether-link/src/components/cards.ts": "export const cards = 1;",
  "packages/pptxdk/test/public-imports.test.ts": [
    'import { publicValue } from "@officedk/pptxdk";',
    'import { capabilityValue } from "@officedk/pptxdk/capabilities";',
    'import { shapeValue } from "@officedk/pptxdk/capabilities/shape";',
    'import { reactValue } from "@officedk/pptxdk/react";',
    'import { vanillaValue } from "@officedk/pptxdk/vanilla";',
    'import { nodeValue } from "@officedk/pptxdk/node";',
    'import { previewValue } from "@officedk/pptxdk/preview";',
    'import { validate } from "@pptxdk/validation";',
    'import { internalValue } from "../src/internal";',
    'import { coreValue } from "@pptxdk/core";',
    'import { kernelValue } from "@pptxdk/core/kernel";',
    'import { coreShapeValue } from "@pptxdk/core/capabilities/shape";',
    'import { pngValue } from "@pptxdk/preview/png";',
    'import { reactPackageValue } from "@pptxdk/react";',
    'import { createTestSeamRule } from "@pptxdk/tooling-config/rules/test-seam";',
    'import { missing } from "@officedk/pptxdk/src/index";',
    'import { invalid } from "@pptxdk/validation/src/index";',
    'import { mapped } from "#/internal.ts";',
    "export const values = [publicValue, capabilityValue, shapeValue, reactValue, vanillaValue, nodeValue, previewValue, validate];",
    "export async function load(name: string) { return import(name); }",
  ].join("\n"),
  "packages/pptxdk/test/helpers/png.ts": "export const png = 1;",
  "packages/pptxdk/test/helpers/usage.test.ts": [
    'import { png } from "./png";',
    "export const value = png;",
  ].join("\n"),
  "packages/pptxdk/test/cli/runner.test.ts": [
    'import { internalValue } from "../../src/internal";',
    "export const value = internalValue;",
  ].join("\n"),
  "packages/pptxdk/scripts/check-consumer.ts": [
    'import { kernelValue } from "@pptxdk/core/kernel";',
    "export const value = kernelValue;",
  ].join("\n"),
  "packages/pptxdk/scripts/public-script.ts": [
    'import { publicValue } from "@officedk/pptxdk";',
    "export const scriptValue = publicValue;",
  ].join("\n"),
  "packages/pptxdk/scripts/computed-script.ts": [
    "export async function load(name: string) { return import(name); }",
  ].join("\n"),
  "packages/core/scripts/private-script.ts": [
    'import { mapped } from "#/internal.ts";',
    "export const scriptValue = mapped;",
  ].join("\n"),
  "examples/aether-link/scripts/private-script.ts": [
    'import { core } from "@pptxdk/core";',
    "export const scriptValue = core;",
  ].join("\n"),
  "packages/pptxdk/src/unmanaged.ts": "export const unmanaged = 1;",
  "packages/pptxdk/test/scripts-import.test.ts": [
    'import { unmanaged } from "../src/unmanaged";',
    'import { scriptValue } from "../scripts/public-script";',
    "export const value = [unmanaged, scriptValue];",
  ].join("\n"),
  "packages/pptxdk/test/literal-dynamic.test.ts": [
    'export async function load() { return import("@officedk/pptxdk/vanilla"); }',
  ].join("\n"),
  "packages/pptxdk/test/computed-dynamic.test.ts": [
    "export async function load(name: string) { return import(name); }",
  ].join("\n"),
  "packages/core/test/internal-import.test.ts": [
    'import { mapped } from "#/internal.ts";',
    'import { coreShapeValue } from "@pptxdk/core/capabilities/shape";',
    "export { mapped, coreShapeValue };",
  ].join("\n"),
  "packages/tooling-config/test/unexempted.test.ts": [
    'import { createTestSeamRule } from "../rules/test-seam";',
    'import config from "../verule";',
    "export { createTestSeamRule, config };",
  ].join("\n"),
  "packages/tooling-config/test/architecture-rules.test.ts": [
    'import { createTestSeamRule } from "../rules/test-seam";',
    'import config from "../verule";',
    "export async function load(name: string) { return import(name); }",
    "export { createTestSeamRule, config };",
  ].join("\n"),
  "examples/aether-link/test/aether-link.test.tsx": [
    'import { AetherLinkDeck } from "../src/index";',
    'import { cards } from "../src/components/cards";',
    'import { coreValue } from "../../../packages/core/src/index";',
    'import { core } from "@pptxdk/core";',
    "export const deck = [AetherLinkDeck, cards, coreValue, core];",
  ].join("\n"),
};

it("restricts test imports to public exports, rejects every private workspace package and non-verification relative target, and allows consumer and helper seams", async () => {
  const rule = createTestSeamRule([
    {
      file: "packages/tooling-config/test/architecture-rules.test.ts",
      category: "tooling-rule",
      reason: "Tooling rule fixture",
    },
  ]);
  const report = await checkFixture(
    "test-seam",
    { ...seamFixture },
    [
      "packages/pptxdk/tsconfig.json",
      "packages/core/tsconfig.json",
      "packages/tooling-config/tsconfig.json",
      "examples/aether-link/tsconfig.json",
    ],
    {},
    rule,
  );
  assert.deepEqual(
    report.diagnostics.map((d) => [d.at.file, d.at.line]),
    [
      ["examples/aether-link/scripts/private-script.ts", 1],
      ["examples/aether-link/test/aether-link.test.tsx", 3],
      ["examples/aether-link/test/aether-link.test.tsx", 4],
      ["packages/core/scripts/private-script.ts", 1],
      ["packages/core/test/internal-import.test.ts", 1],
      ["packages/core/test/internal-import.test.ts", 2],
      ["packages/pptxdk/scripts/check-consumer.ts", 1],
      ["packages/pptxdk/scripts/computed-script.ts", 1],
      ["packages/pptxdk/test/cli/runner.test.ts", 1],
      ["packages/pptxdk/test/computed-dynamic.test.ts", 1],
      ["packages/pptxdk/test/public-imports.test.ts", 9],
      ["packages/pptxdk/test/public-imports.test.ts", 10],
      ["packages/pptxdk/test/public-imports.test.ts", 11],
      ["packages/pptxdk/test/public-imports.test.ts", 12],
      ["packages/pptxdk/test/public-imports.test.ts", 13],
      ["packages/pptxdk/test/public-imports.test.ts", 14],
      ["packages/pptxdk/test/public-imports.test.ts", 15],
      ["packages/pptxdk/test/public-imports.test.ts", 16],
      ["packages/pptxdk/test/public-imports.test.ts", 17],
      ["packages/pptxdk/test/public-imports.test.ts", 18],
      ["packages/pptxdk/test/public-imports.test.ts", 20],
      ["packages/pptxdk/test/scripts-import.test.ts", 1],
      ["packages/tooling-config/test/unexempted.test.ts", 1],
      ["packages/tooling-config/test/unexempted.test.ts", 2],
    ],
  );
  assert.ok(
    report.diagnostics.some(
      (d) =>
        d.at.file === "packages/pptxdk/test/public-imports.test.ts" &&
        d.at.line === 10 &&
        d.message.includes("private workspace package @pptxdk/core"),
    ),
  );
  assert.ok(
    report.diagnostics.some(
      (d) =>
        d.at.file === "packages/pptxdk/test/public-imports.test.ts" &&
        d.at.line === 15 &&
        d.message.includes("@pptxdk/tooling-config"),
    ),
  );
  assert.ok(
    report.gaps.some(
      (g) =>
        g.kind === "dynamic-module-specifier" &&
        g.at?.file === "packages/pptxdk/test/public-imports.test.ts",
    ),
  );
  assert.ok(
    report.diagnostics.some(
      (d) =>
        d.at.file === "packages/pptxdk/test/computed-dynamic.test.ts" &&
        d.message.includes("not a string literal"),
    ),
  );
  assert.ok(
    !report.diagnostics.some(
      (d) => d.at.file === "packages/pptxdk/test/literal-dynamic.test.ts",
    ),
  );
});

it("reports non-literal dynamic imports in verification files while allowing literal public dynamic imports and justified exemptions", async () => {
  const report = await checkFixture(
    "test-seam",
    {
      "packages/pptxdk/package.json": JSON.stringify({
        name: "@officedk/pptxdk",
        exports: {
          ".": { source: "./src/index.ts" },
          "./vanilla": { source: "./src/vanilla.ts" },
        },
      }),
      "packages/pptxdk/src/index.ts": "export const value = 1;",
      "packages/pptxdk/src/vanilla.ts": "export const vanilla = 1;",
      "packages/pptxdk/test/literal-dynamic.test.ts": [
        'export async function load() { return import("@officedk/pptxdk/vanilla"); }',
      ].join("\n"),
      "packages/pptxdk/test/computed-dynamic.test.ts": [
        "export async function load(name: string) { return import(name); }",
      ].join("\n"),
      "packages/tooling-config/package.json": JSON.stringify({
        name: "@pptxdk/tooling-config",
        private: true,
      }),
      "packages/tooling-config/test/architecture-rules.test.ts": [
        "export async function load(name: string) { return import(name); }",
      ].join("\n"),
    },
    ["packages/pptxdk/tsconfig.json", "packages/tooling-config/tsconfig.json"],
    {},
    createTestSeamRule([
      {
        file: "packages/tooling-config/test/architecture-rules.test.ts",
        category: "tooling-rule",
        reason: "Tooling rule fixture",
      },
    ]),
  );
  assert.deepEqual(
    report.diagnostics.map((d) => [d.at.file, d.at.line]),
    [["packages/pptxdk/test/computed-dynamic.test.ts", 1]],
  );
  assert.match(report.diagnostics[0]?.message ?? "", /not a string literal/u);
  assert.ok(
    report.gaps.some(
      (gap) =>
        gap.kind === "dynamic-module-specifier" &&
        gap.at?.file === "packages/pptxdk/test/computed-dynamic.test.ts",
    ),
  );
});

it("applies verification scope to every workspace package and example scripts tree without a manual file allowlist", async () => {
  const report = await checkFixture(
    "test-seam",
    {
      "packages/pptxdk/package.json": JSON.stringify({
        name: "@officedk/pptxdk",
        exports: { ".": { source: "./src/index.ts" } },
      }),
      "packages/core/package.json": JSON.stringify({
        name: "@pptxdk/core",
        private: true,
        imports: { "#/*": { source: "./src/*" } },
        exports: { ".": { source: "./src/index.ts" } },
      }),
      "examples/aether-link/package.json": JSON.stringify({
        name: "@pptxdk/aether-link",
        private: true,
        exports: { ".": { source: "./src/index.ts" } },
      }),
      "packages/pptxdk/src/index.ts": "export const value = 1;",
      "packages/core/src/index.ts": "export const core = 1;",
      "packages/core/src/internal.ts": "export const internal = 1;",
      "examples/aether-link/src/index.ts": "export const deck = 1;",
      "packages/pptxdk/scripts/public-script.ts": [
        'import { value } from "@officedk/pptxdk";',
        "export const scriptValue = value;",
      ].join("\n"),
      "packages/pptxdk/scripts/computed-script.ts": [
        "export async function load(name: string) { return import(name); }",
      ].join("\n"),
      "packages/core/scripts/private-script.ts": [
        'import { internal } from "#/internal.ts";',
        "export const scriptValue = internal;",
      ].join("\n"),
      "examples/aether-link/scripts/private-script.ts": [
        'import { core } from "@pptxdk/core";',
        "export const scriptValue = core;",
      ].join("\n"),
    },
    [
      "packages/pptxdk/tsconfig.json",
      "packages/core/tsconfig.json",
      "examples/aether-link/tsconfig.json",
    ],
    {},
    createTestSeamRule(),
  );
  assert.deepEqual(
    report.diagnostics.map((d) => [d.at.file, d.at.line]),
    [
      ["examples/aether-link/scripts/private-script.ts", 1],
      ["packages/core/scripts/private-script.ts", 1],
      ["packages/pptxdk/scripts/computed-script.ts", 1],
    ],
  );
});

it("applies seam and output-exit scope to .tsx maintenance scripts in packages and examples", async () => {
  const files = {
    "packages/pptxdk/package.json": JSON.stringify({
      name: "@officedk/pptxdk",
      exports: { ".": { source: "./src/index.ts" } },
    }),
    "packages/pptxdk/src/index.ts": "export const value = 1;",
    "packages/pptxdk/src/results.ts":
      "export type BuildResult = { readonly pptx: Uint8Array; readonly report: string };",
    "packages/pptxdk/src/api.ts": [
      "import type { BuildResult } from './results';",
      "export declare function build(): Promise<BuildResult>;",
    ].join("\n"),
    "packages/pptxdk/scripts/consumer/private-import.tsx": [
      'import { core } from "@pptxdk/core";',
      "export const scriptValue = core;",
    ].join("\n"),
    "packages/pptxdk/scripts/consumer/build-call.tsx": [
      "import { build } from '../../src/api';",
      "export async function run() { await build(); }",
    ].join("\n"),
    "packages/core/package.json": JSON.stringify({
      name: "@pptxdk/core",
      private: true,
    }),
    "packages/core/src/index.ts": "export const core = 1;",
    "examples/aether-link/package.json": JSON.stringify({
      name: "@pptxdk/aether-link",
      private: true,
    }),
    "examples/aether-link/scripts/build-demo.tsx": [
      'import { core } from "@pptxdk/core";',
      "export const deck = core;",
    ].join("\n"),
  };
  const projects = [
    "packages/pptxdk/tsconfig.json",
    "packages/core/tsconfig.json",
    "examples/aether-link/tsconfig.json",
  ];

  const seamReport = await checkFixture(
    "test-seam",
    { ...files },
    projects,
    {},
    createTestSeamRule(),
  );
  assert.deepEqual(
    seamReport.diagnostics.map((d) => [d.at.file, d.at.line]),
    [
      ["examples/aether-link/scripts/build-demo.tsx", 1],
      ["packages/pptxdk/scripts/consumer/build-call.tsx", 1],
      ["packages/pptxdk/scripts/consumer/private-import.tsx", 1],
    ],
  );

  const outputReport = await checkFixture(
    "test-output-exit",
    { ...files },
    projects,
    {},
    createTestOutputExitRule([]),
  );
  assert.deepEqual(
    outputReport.diagnostics.map((d) => [d.at.file, d.at.line]),
    [["packages/pptxdk/scripts/consumer/build-call.tsx", 2]],
  );
});

it("fails on stale or unexplained test-seam exemptions", async () => {
  const report = await checkFixture(
    "test-seam",
    {
      "packages/pptxdk/package.json": JSON.stringify({
        name: "@officedk/pptxdk",
        exports: { ".": { source: "./src/index.ts" } },
      }),
      "packages/pptxdk/src/index.ts": "export const value = 1;",
      "packages/pptxdk/test/runner.test.ts": "export const runner = 1;",
    },
    ["packages/pptxdk/tsconfig.json"],
    {},
    createTestSeamRule([
      {
        file: "packages/pptxdk/test/removed.test.ts",
        category: "binary-codec",
        reason: "Removed test",
      },
      {
        file: "packages/pptxdk/test/runner.test.ts",
        category: "binary-codec",
        reason: "",
      },
    ]),
  );
  assert.deepEqual(
    report.diagnostics.map((d) => [d.at.file, d.at.line, d.message]),
    [
      [
        "packages/pptxdk/test/removed.test.ts",
        1,
        'Exemption "packages/pptxdk/test/removed.test.ts" no longer exists; remove the stale entry.',
      ],
      [
        "packages/pptxdk/test/runner.test.ts",
        1,
        'Exemption "packages/pptxdk/test/runner.test.ts" must state a reason.',
      ],
    ],
  );
});

it("reports test-seam exemptions scoped to a test-less project before the early return", async () => {
  const report = await checkFixture(
    "test-seam",
    {
      "packages/react/src/index.ts": "export const react = 1;",
    },
    ["packages/react/tsconfig.json"],
    {},
    createTestSeamRule([
      {
        file: "packages/react/test/stale.test.ts",
        category: "algorithmic-kernel",
        reason: "Stale exemption",
      },
    ]),
  );
  assert.deepEqual(
    report.diagnostics.map((d) => [d.at.file, d.message]),
    [
      [
        "packages/react/test/stale.test.ts",
        'Exemption "packages/react/test/stale.test.ts" no longer exists; remove the stale entry.',
      ],
    ],
  );
});

const globalFixture = {
  "test/root.test.ts": "export const root = 1;",
  "packages/pptxdk/package.json": JSON.stringify({
    name: "@officedk/pptxdk",
  }),
  "packages/react/package.json": JSON.stringify({
    name: "@pptxdk/react",
    private: true,
  }),
  "packages/pptxdk/src/index.ts": "export const production = 1;",
  "packages/react/src/index.ts": "export const react = 1;",
  "packages/pptxdk/test/valid.test.ts": "export const valid = 1;",
  "packages/pptxdk/test/blank.test.ts": "export const blank = 1;",
  "packages/pptxdk/test/bad-category.test.ts": "export const bad = 1;",
  "packages/pptxdk/test/duplicate.test.ts": "export const duplicate = 1;",
  "wrong-prefix/foo.test.ts": "export const misplaced = 1;",
  "packages/nonexistent-pkg/test/foo.test.ts": "export const unknown = 1;",
};

const globalProjects = [
  "tsconfig.json",
  "packages/pptxdk/tsconfig.json",
  "packages/react/tsconfig.json",
];

it("verifies the whole test-output exemption table once from the root project", async () => {
  const report = await checkFixture(
    "test-output-exit",
    { ...globalFixture },
    globalProjects,
    {},
    createTestOutputExitRule([
      {
        file: "packages/pptxdk/test/valid.test.ts",
        reason: "Valid exemption",
      },
      {
        file: "packages/react/test/stale.test.ts",
        reason: "Stale subpackage exemption",
      },
      {
        file: "wrong-prefix/foo.test.ts",
        reason: "Unknown owner",
      },
      {
        file: "packages/nonexistent-pkg/test/foo.test.ts",
        reason: "Unknown package",
      },
      {
        file: "packages/pptxdk/src/index.ts",
        reason: "Production module",
      },
      {
        file: "packages/pptxdk/test/blank.test.ts",
        reason: "   ",
      },
      {
        file: "packages/pptxdk/test/duplicate.test.ts",
        reason: "First entry",
      },
      {
        file: "packages/pptxdk/test/duplicate.test.ts",
        reason: "Second entry",
      },
      {
        file: "packages/pptxdk/test/removed.test.ts",
        reason: "Removed test",
      },
    ]),
  );
  const messages = report.diagnostics.map((d) => d.message);
  assert.equal(
    messages.filter((message) => message.includes("no longer exists")).length,
    2,
  );
  assert.equal(
    messages.filter((message) =>
      message.includes("does not belong to the root test directory"),
    ).length,
    2,
  );
  assert.equal(
    messages.filter((message) => message.includes("no longer a test-scope"))
      .length,
    1,
  );
  assert.equal(
    messages.filter((message) => message.includes("must state a reason"))
      .length,
    1,
  );
  assert.equal(
    messages.filter((message) => message.includes("Duplicate exemption"))
      .length,
    1,
  );
  assert.equal(report.diagnostics.length, 7);
  assert.ok(
    messages.includes(
      'Exemption "packages/nonexistent-pkg/test/foo.test.ts" does not belong to the root test directory or any workspace package.',
    ),
  );
  assert.ok(
    messages.includes(
      'Exemption "wrong-prefix/foo.test.ts" does not belong to the root test directory or any workspace package.',
    ),
  );
  assert.ok(
    messages.includes(
      'Exemption "packages/react/test/stale.test.ts" no longer exists; remove the stale entry.',
    ),
  );
  assert.ok(
    messages.includes(
      'Exemption "packages/pptxdk/src/index.ts" is no longer a test-scope module; remove the stale entry.',
    ),
  );
  assert.ok(
    messages.includes(
      'Exemption "packages/pptxdk/test/blank.test.ts" must state a reason.',
    ),
  );
  assert.ok(
    messages.includes(
      'Duplicate exemption for "packages/pptxdk/test/duplicate.test.ts".',
    ),
  );
});

it("verifies the whole test-seam exemption table once from the root project, including seam categories", async () => {
  const report = await checkFixture(
    "test-seam",
    { ...globalFixture },
    globalProjects,
    {},
    createTestSeamRule([
      {
        file: "packages/pptxdk/test/valid.test.ts",
        category: "binary-codec",
        reason: "Valid exemption",
      },
      {
        file: "packages/react/test/stale.test.ts",
        category: "algorithmic-kernel",
        reason: "Stale subpackage exemption",
      },
      {
        file: "wrong-prefix/foo.test.ts",
        category: "foreign-os-adapter",
        reason: "Unknown owner",
      },
      {
        file: "packages/nonexistent-pkg/test/foo.test.ts",
        category: "tooling-rule",
        reason: "Unknown package",
      },
      {
        file: "packages/pptxdk/src/index.ts",
        category: "binary-codec",
        reason: "Production module",
      },
      {
        file: "packages/pptxdk/test/blank.test.ts",
        category: "binary-codec",
        reason: "   ",
      },
      {
        file: "packages/pptxdk/test/bad-category.test.ts",
        category: "legacy" as never,
        reason: "Invalid category",
      },
      {
        file: "packages/pptxdk/test/duplicate.test.ts",
        category: "algorithmic-kernel",
        reason: "First entry",
      },
      {
        file: "packages/pptxdk/test/duplicate.test.ts",
        category: "algorithmic-kernel",
        reason: "Second entry",
      },
      {
        file: "packages/pptxdk/test/removed.test.ts",
        category: "foreign-os-adapter",
        reason: "Removed test",
      },
    ]),
  );
  const messages = report.diagnostics.map((d) => d.message);
  assert.equal(
    messages.filter((message) => message.includes("no longer exists")).length,
    2,
  );
  assert.equal(
    messages.filter((message) =>
      message.includes("does not belong to the root test directory"),
    ).length,
    2,
  );
  assert.equal(
    messages.filter((message) => message.includes("no longer a test-scope"))
      .length,
    1,
  );
  assert.equal(
    messages.filter((message) => message.includes("must state a reason"))
      .length,
    1,
  );
  assert.equal(
    messages.filter((message) => message.includes("Duplicate exemption"))
      .length,
    1,
  );
  assert.equal(
    messages.filter((message) =>
      message.includes("must declare a valid seam category"),
    ).length,
    1,
  );
  assert.equal(report.diagnostics.length, 8);
  assert.ok(
    messages.includes(
      'Exemption "packages/pptxdk/test/bad-category.test.ts" must declare a valid seam category (binary-codec, algorithmic-kernel, foreign-os-adapter, tooling-rule).',
    ),
  );
  assert.ok(
    messages.includes(
      'Exemption "packages/react/test/stale.test.ts" no longer exists; remove the stale entry.',
    ),
  );
  assert.ok(
    messages.includes(
      'Exemption "packages/nonexistent-pkg/test/foo.test.ts" does not belong to the root test directory or any workspace package.',
    ),
  );
  assert.ok(
    messages.includes(
      'Exemption "packages/pptxdk/src/index.ts" is no longer a test-scope module; remove the stale entry.',
    ),
  );
  assert.ok(
    messages.includes(
      'Duplicate exemption for "packages/pptxdk/test/duplicate.test.ts".',
    ),
  );
});

it("accepts a fully valid global exemption table under every root and subpackage project", async () => {
  const files = {
    "test/root.test.ts": "export const root = 1;",
    "packages/pptxdk/package.json": JSON.stringify({
      name: "@officedk/pptxdk",
    }),
    "packages/react/package.json": JSON.stringify({
      name: "@pptxdk/react",
      private: true,
    }),
    "packages/pptxdk/test/valid.test.ts": "export const valid = 1;",
    "packages/react/test/valid.test.ts": "export const reactValid = 1;",
  };
  const exemptions = [
    {
      file: "packages/pptxdk/test/valid.test.ts",
      category: "binary-codec" as const,
      reason: "Valid exemption",
    },
    {
      file: "packages/react/test/valid.test.ts",
      category: "algorithmic-kernel" as const,
      reason: "Valid exemption",
    },
  ];
  const outputReport = await checkFixture(
    "test-output-exit",
    { ...files },
    globalProjects,
    {},
    createTestOutputExitRule(exemptions),
  );
  const seamReport = await checkFixture(
    "test-seam",
    { ...files },
    globalProjects,
    {},
    createTestSeamRule(exemptions),
  );
  assert.deepEqual(outputReport.diagnostics, []);
  assert.deepEqual(seamReport.diagnostics, []);
});
