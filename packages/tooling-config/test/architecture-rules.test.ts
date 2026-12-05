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
        include: ["src/**/*.ts", "test/**/*.ts", "test/**/*.tsx"],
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
    "export declare function buildStructured(): Promise<Structured>;",
    "export declare function createPresentation(): Promise<BuildResult>;",
    "export type AliasedBuild = Promise<BuildResult>;",
    "export declare function aliasBuild(): AliasedBuild;",
    "export type DirectBuild = BuildResult;",
    "export declare function directBuild(): DirectBuild;",
    "export type Boxed<T> = { readonly value: T };",
    "export declare function boxedBuild(): Boxed<BuildResult>;",
    "export type UnrelatedAlias = Structured;",
    "export declare function unrelatedAlias(): UnrelatedAlias;",
  ].join("\n"),
  "packages/pptxdk/test/ordinary.test.ts": [
    "import { aliasBuild, boxedBuild, build, buildStructured, createPresentation, directBuild, emit, unrelatedAlias } from '../src/api';",
    "export async function run() {",
    "  await build();",
    "  await emit();",
    "  await createPresentation();",
    "  await aliasBuild();",
    "  await buildStructured();",
    "  await directBuild();",
    "  await boxedBuild();",
    "  await unrelatedAlias();",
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
  "packages/pptxdk/src/production.ts": [
    "import { build } from './api';",
    "export async function generate() { return build(); }",
  ].join("\n"),
};

it("allows BuildResult and EmitResult calls only in an exempted scenario runner and governs new wrappers by return type", async () => {
  const rule = createTestOutputExitRule([
    {
      file: "packages/pptxdk/test/acceptance/acceptance-runner.ts",
      reason: "Capability scenario runner fixture",
    },
  ]);
  const report = await checkFixture(
    "test-output-exit",
    { ...outputFixture },
    ["packages/pptxdk/tsconfig.json"],
    {},
    rule,
  );
  assert.deepEqual(
    report.diagnostics.map((d) => [d.at.file, d.at.line]),
    [
      ["packages/pptxdk/test/ordinary.test.ts", 3],
      ["packages/pptxdk/test/ordinary.test.ts", 4],
      ["packages/pptxdk/test/ordinary.test.ts", 5],
      ["packages/pptxdk/test/ordinary.test.ts", 6],
      ["packages/pptxdk/test/ordinary.test.ts", 8],
      ["packages/pptxdk/test/ordinary.test.ts", 9],
      ["packages/pptxdk/test/support/helper.ts", 3],
    ],
  );
  assert.ok(
    !report.diagnostics.some(
      (d) => d.at.file === "packages/pptxdk/src/production.ts",
    ),
  );
  assert.ok(
    !report.diagnostics.some(
      (d) =>
        d.at.file === "packages/pptxdk/test/acceptance/acceptance-runner.ts",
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

const seamFixture = {
  "packages/pptxdk/package.json": JSON.stringify({
    name: "@officedk/pptxdk",
    exports: {
      ".": { source: "./src/index.ts" },
      "./capabilities": { source: "./src/capabilities.ts" },
      "./capabilities/*": { source: "./src/capabilities/*/entry.ts" },
    },
  }),
  "packages/core/package.json": JSON.stringify({
    name: "@pptxdk/core",
    imports: {
      "#/*.ts": { source: "./src/*.ts" },
    },
    exports: {
      ".": { source: "./src/index.ts" },
      "./capabilities/*": { source: "./src/capabilities/*/entry.ts" },
    },
  }),
  "packages/pptxdk/src/index.ts": "export const publicValue = 1;",
  "packages/pptxdk/src/capabilities.ts": "export const capabilityValue = 1;",
  "packages/pptxdk/src/capabilities/shape/entry.ts":
    "export const shapeValue = 1;",
  "packages/pptxdk/src/internal.ts": "export const internalValue = 1;",
  "packages/core/src/index.ts": "export const coreValue = 1;",
  "packages/core/src/internal.ts": "export const coreInternal = 1;",
  "packages/core/src/capabilities/shape/entry.ts":
    "export const coreShapeValue = 1;",
  "packages/core/src/capabilities/chart/private.ts":
    "export const privateChart = 1;",
  "packages/pptxdk/test/public-imports.test.ts": [
    "import { publicValue } from '@officedk/pptxdk';",
    'import { capabilityValue } from "@officedk/pptxdk/capabilities";',
    'import { shapeValue } from "@officedk/pptxdk/capabilities/shape";',
    'import { internalValue } from "../src/internal";',
    'import { leaked } from "@pptxdk/core/capabilities/chart/private";',
    "export const values = [publicValue, capabilityValue, shapeValue];",
    "export { internalValue, leaked };",
  ].join("\n"),
  "packages/core/test/internal-import.test.ts": [
    'import { coreInternal } from "#/internal.ts";',
    `import { coreShapeValue } from "@pptxdk/core/capabilities/shape";`,
    "export { coreInternal, coreShapeValue };",
  ].join("\n"),
  "packages/pptxdk/test/cli/runner.test.ts": [
    'import { internalValue } from "../../src/internal";',
    "export { internalValue };",
  ].join("\n"),
};

it("restricts test imports to package exports and flags imports mapping, relative source, and deep package paths", async () => {
  const rule = createTestSeamRule([
    {
      file: "packages/pptxdk/test/cli/runner.test.ts",
      reason: "CLI fixture",
    },
  ]);
  const report = await checkFixture(
    "test-seam",
    { ...seamFixture },
    ["packages/pptxdk/tsconfig.json", "packages/core/tsconfig.json"],
    {},
    rule,
  );
  assert.deepEqual(
    report.diagnostics.map((d) => [d.at.file, d.at.line]),
    [
      ["packages/core/test/internal-import.test.ts", 1],
      ["packages/pptxdk/test/public-imports.test.ts", 4],
      ["packages/pptxdk/test/public-imports.test.ts", 5],
    ],
  );
  assert.ok(
    !report.diagnostics.some(
      (d) => d.at.file === "packages/pptxdk/test/cli/runner.test.ts",
    ),
  );
});

it("fails on stale or unexplained test-seam exemptions", async () => {
  const report = await checkFixture(
    "test-seam",
    {
      "packages/pptxdk/test/runner.test.ts": "export const runner = 1;",
    },
    ["packages/pptxdk/tsconfig.json"],
    {},
    createTestSeamRule([
      {
        file: "packages/pptxdk/test/removed.test.ts",
        reason: "Removed test",
      },
      {
        file: "packages/pptxdk/test/runner.test.ts",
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
