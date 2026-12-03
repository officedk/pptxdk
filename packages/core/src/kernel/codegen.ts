import { z } from "zod";

import type { DeclarationChild } from "#/kernel/build.ts";
import type { RegisteredCapabilityModule } from "#/kernel/capability.ts";
import type { CommonNode } from "#/kernel/document.ts";

type AssertExact<A, B> =
  (<T>() => T extends A ? 1 : 2) extends <T>() => T extends B ? 1 : 2
    ? true
    : never;

export type CodegenTarget = "vanilla" | "react";
const rawCodegenTargetSchema = z.enum(["vanilla", "react"]);
/** Supported author source generation syntax targets. */
export const codegenTargetSchema: z.ZodType<CodegenTarget> =
  rawCodegenTargetSchema satisfies z.ZodType<
    AssertExact<
      CodegenTarget,
      z.infer<typeof rawCodegenTargetSchema>
    > extends true
      ? CodegenTarget
      : never
  >;

export type CodegenRuntime = "node" | "web";
const rawCodegenRuntimeSchema = z.enum(["node", "web"]);
/** Target runtime controlling how `codegen` emits asset loaders in `assets.ts`. */
export const codegenRuntimeSchema: z.ZodType<CodegenRuntime> =
  rawCodegenRuntimeSchema satisfies z.ZodType<
    AssertExact<
      CodegenRuntime,
      z.infer<typeof rawCodegenRuntimeSchema>
    > extends true
      ? CodegenRuntime
      : never
  >;

export const codegenEntryNames = {
  vanilla: "deck.ts",
  react: "deck.tsx",
} as const satisfies Readonly<Record<CodegenTarget, string>>;

export type CodegenEntryName<T extends CodegenTarget = CodegenTarget> =
  (typeof codegenEntryNames)[T];

export type CodegenOptions<T extends CodegenTarget = CodegenTarget> = {
  readonly target: T;
  readonly runtime?: CodegenRuntime | undefined;
};

const rawCodegenOptionsSchema = z
  .strictObject({
    target: rawCodegenTargetSchema,
    runtime: rawCodegenRuntimeSchema.optional(),
  })
  .readonly();
/** Options controlling `codegen` target syntax and asset runtime output. */
export const codegenOptionsSchema: z.ZodType<CodegenOptions> =
  rawCodegenOptionsSchema satisfies z.ZodType<
    AssertExact<
      CodegenOptions,
      z.infer<typeof rawCodegenOptionsSchema>
    > extends true
      ? CodegenOptions
      : never
  >;

export type CodegenFileContent = string | Uint8Array;

export type CodegenResult<T extends CodegenTarget = CodegenTarget> = {
  readonly target: T;
  readonly entry: CodegenEntryName<T>;
  readonly files: Readonly<Record<string, CodegenFileContent>>;
};

export type CodegenDiagnosticCode =
  | "invalid-document"
  | "invalid-options"
  | "unsupported-declaration"
  | "unsupported-slide-property"
  | "unexpressible-value";

const rawCodegenDiagnosticCodeSchema = z.enum([
  "invalid-document",
  "invalid-options",
  "unsupported-declaration",
  "unsupported-slide-property",
  "unexpressible-value",
]);
export const codegenDiagnosticCodeSchema: z.ZodType<CodegenDiagnosticCode> =
  rawCodegenDiagnosticCodeSchema satisfies z.ZodType<
    AssertExact<
      CodegenDiagnosticCode,
      z.infer<typeof rawCodegenDiagnosticCodeSchema>
    > extends true
      ? CodegenDiagnosticCode
      : never
  >;

export type CodegenDiagnostic =
  | {
      readonly code: "invalid-document";
      readonly path: string;
      readonly message: string;
      readonly field?: string | undefined;
    }
  | {
      readonly code: "invalid-options";
      readonly path: string;
      readonly message: string;
      readonly field?: string | undefined;
    }
  | {
      readonly code: "unsupported-declaration";
      readonly path: string;
      readonly message: string;
      readonly field?: string | undefined;
      readonly declaration: string;
    }
  | {
      readonly code: "unsupported-slide-property";
      readonly path: string;
      readonly message: string;
      readonly field: string;
    }
  | {
      readonly code: "unexpressible-value";
      readonly path: string;
      readonly message: string;
      readonly field?: string | undefined;
    };

const rawCodegenDiagnosticSchema = z.discriminatedUnion("code", [
  z.strictObject({
    code: z.literal("invalid-document"),
    path: z.string(),
    message: z.string(),
    field: z.string().optional(),
  }),
  z.strictObject({
    code: z.literal("invalid-options"),
    path: z.string(),
    message: z.string(),
    field: z.string().optional(),
  }),
  z.strictObject({
    code: z.literal("unsupported-declaration"),
    path: z.string(),
    message: z.string(),
    field: z.string().optional(),
    declaration: z.string(),
  }),
  z.strictObject({
    code: z.literal("unsupported-slide-property"),
    path: z.string(),
    message: z.string(),
    field: z.string(),
  }),
  z.strictObject({
    code: z.literal("unexpressible-value"),
    path: z.string(),
    message: z.string(),
    field: z.string().optional(),
  }),
]);
export const codegenDiagnosticSchema: z.ZodType<CodegenDiagnostic> =
  rawCodegenDiagnosticSchema satisfies z.ZodType<
    AssertExact<
      CodegenDiagnostic,
      z.infer<typeof rawCodegenDiagnosticSchema>
    > extends true
      ? CodegenDiagnostic
      : never
  >;

/** Structured error thrown when an editable document cannot be expressed in generated source. */
export class CodegenError extends Error {
  readonly diagnostics: readonly CodegenDiagnostic[];

  constructor(diagnostics: readonly CodegenDiagnostic[]) {
    const first = diagnostics[0];
    super(
      first === undefined
        ? "Codegen failed"
        : `${first.path}: ${first.message} (${first.code})`,
    );
    this.name = "CodegenError";
    this.diagnostics = Object.freeze([...diagnostics]);
  }
}

const codegenExprBrand: unique symbol = Symbol("CodegenExpr");

export type CodegenExpr = {
  readonly [codegenExprBrand]: true;
  readonly code: string;
};

/** Marks a raw TypeScript/JSX expression string produced by a capability serializer. */
export function expr(code: string): CodegenExpr {
  return Object.freeze({
    [codegenExprBrand]: true as const,
    code,
  });
}

export function isCodegenExpr(value: unknown): value is CodegenExpr {
  return (
    typeof value === "object" &&
    value !== null &&
    codegenExprBrand in value &&
    typeof (value as { readonly code?: unknown }).code === "string"
  );
}

export type MediaAssetExtension = "mp4" | "mp3" | "wav" | "m4a";

/**
 * Capability-facing context exposed to `ObjectCodegenContribution` and `SlideCodegenContribution`
 * handlers while emitting a single deck file.
 */
export type CodegenContext = {
  readonly target: CodegenTarget;
  readonly path: string;
  useImport(symbol: string): string;
  registerImageAsset(bytes: Uint8Array, ext: string): string;
  /** Registers embedded media bytes and returns the binding for its `Uint8Array` asset constant. */
  registerMediaAsset(bytes: Uint8Array, ext: MediaAssetExtension): string;
  registerFontAsset(
    bytes: Uint8Array,
    family: string,
    ext?: "ttf" | "otf",
    knownSha256?: string,
  ): string;
  allocateMotionScope(identity: string): string;
  emitValueExpr(value: unknown, propPath?: string): string;
  emitChildNode(node: CommonNode, index: number): string;
  emitRichTextChildren(
    children: readonly DeclarationChild[],
  ): readonly string[];
  emitObjectExtraProps(
    props: Readonly<Record<string, unknown>>,
  ): Readonly<Record<string, CodegenExpr>>;
  formatProps(entries: readonly (readonly [string, unknown])[]): string;
  formatJsxElement(
    tag: string,
    entries: readonly (readonly [string, unknown])[],
    children?: readonly string[],
  ): string;
  formatVanillaCall(
    callee: string,
    args: readonly string[],
    children?: readonly string[],
  ): string;
  fail(code: CodegenDiagnosticCode, message: string, subPath?: string): never;
};

export type DeclarationCodegenHandler = {
  readonly emitVanilla: (node: CommonNode, ctx: CodegenContext) => string;
  readonly emitReact: (node: CommonNode, ctx: CodegenContext) => string;
};

export type CodegenPropSerializer = (
  value: unknown,
  ctx: CodegenContext,
) => CodegenExpr;

export type CodegenValueSerializer = (
  value: unknown,
  ctx: CodegenContext,
) => CodegenExpr | undefined;

export type ObjectCodegenContribution = {
  readonly declarations: Readonly<Record<string, DeclarationCodegenHandler>>;
  readonly objectProps?: Readonly<Record<string, CodegenPropSerializer>>;
  readonly ownerProps?: Readonly<Record<string, CodegenPropSerializer>>;
  readonly valueSerializers?: readonly CodegenValueSerializer[];
};

export type SlideCodegenContribution = {
  readonly slideProps: Readonly<Record<string, CodegenPropSerializer>>;
  readonly valueSerializers?: readonly CodegenValueSerializer[];
};

export type CodegenContribution =
  | ObjectCodegenContribution
  | SlideCodegenContribution;

/** Typed helper for authoring object capability `codegen` contributions. */
export function defineObjectCodegen(
  contribution: ObjectCodegenContribution,
): ObjectCodegenContribution {
  return Object.freeze(contribution);
}

/** Typed helper for authoring slide capability `codegen` contributions. */
export function defineSlideCodegen(
  contribution: SlideCodegenContribution,
): SlideCodegenContribution {
  return Object.freeze(contribution);
}

/** Parses a property for source emission and attaches validation failures to its field path. */
export function parseCodegenSchemaProp<T>(
  ctx: Pick<CodegenContext, "path" | "fail">,
  propName: string,
  value: unknown,
  schema: {
    readonly safeParse: (input: unknown) =>
      | { readonly success: true; readonly data: T }
      | {
          readonly success: false;
          readonly error: {
            readonly issues: readonly {
              readonly path: readonly PropertyKey[];
              readonly message: string;
              readonly code?: string;
              readonly keys?: readonly string[];
            }[];
          };
        };
  },
): T {
  const parsed = schema.safeParse(value);
  if (parsed.success) {
    return parsed.data;
  }
  const issue = parsed.error.issues[0];
  const segments = (issue?.path ?? []).map(String);
  if (
    issue?.code === "unrecognized_keys" &&
    issue.keys !== undefined &&
    issue.keys[0] !== undefined
  ) {
    segments.push(issue.keys[0]);
  }
  const subPath =
    segments.length > 0 ? `@${propName}.${segments.join(".")}` : `@${propName}`;
  return ctx.fail(
    "unexpressible-value",
    issue?.message ?? `Invalid ${propName} declaration on ${ctx.path}`,
    subPath,
  );
}

/** Validates a container or object property value before emitting it as a TypeScript expression. */
export function serializeValidatedValue(
  label: string,
  validate: (value: unknown) => {
    readonly success: boolean;
    readonly error?: {
      readonly issues: readonly { readonly message: string }[];
    };
  },
  value: unknown,
  ctx: CodegenContext,
): CodegenExpr {
  const parsed = validate(value);
  if (!parsed.success) {
    return ctx.fail(
      "unexpressible-value",
      `Invalid ${label} declaration: ${parsed.error?.issues[0]?.message ?? "invalid value"}`,
    );
  }
  return expr(ctx.emitValueExpr(value));
}

/** Complete set of production declaration kinds owned by capabilities. */
export type ProductionDeclarationKind =
  | "placeholder"
  | "text"
  | "paragraph"
  | "span"
  | "sup"
  | "sub"
  | "slide-number"
  | "date-time"
  | "comment"
  | "notes"
  | "image"
  | "video"
  | "audio"
  | "line"
  | "shape"
  | "box"
  | "group"
  | "table"
  | "row"
  | "cell"
  | "chart"
  | "motion-step"
  | "motion-scope";

export type CapabilityCodegenModule = RegisteredCapabilityModule;
