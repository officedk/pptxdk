import {
  footerPlaceholdersSchema,
  slideFooterValueSchema,
  slideNumberValueSchema,
} from "#/kernel/capability.ts";
import {
  expr,
  defineSlideCodegen,
  type CodegenExpr,
  type CodegenContext,
} from "#/kernel/codegen.ts";

function serializeFooterPlaceholdersValue(
  value: unknown,
  ctx: CodegenContext,
): CodegenExpr {
  const parsed = footerPlaceholdersSchema.safeParse(value);
  if (!parsed.success) {
    return ctx.fail(
      "unexpressible-value",
      `Invalid footerPlaceholders declaration: ${parsed.error.issues[0]?.message ?? "invalid value"}`,
    );
  }
  return expr(ctx.emitValueExpr(value));
}

function serializeValidatedValue(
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

/** Source codegen contribution for `footerPlaceholders` and slide `footer` / `dateTime` / `slideNumber`. */
export const footerPlaceholderCodegen = defineSlideCodegen({
  slideProps: {
    footerPlaceholders: serializeFooterPlaceholdersValue,
    footer: (value, ctx) =>
      serializeValidatedValue(
        "footer",
        (candidate) => slideFooterValueSchema.safeParse(candidate),
        value,
        ctx,
      ),
    dateTime: (value, ctx) =>
      serializeValidatedValue(
        "dateTime",
        (candidate) => slideFooterValueSchema.safeParse(candidate),
        value,
        ctx,
      ),
    slideNumber: (value, ctx) =>
      serializeValidatedValue(
        "slideNumber",
        (candidate) => slideNumberValueSchema.safeParse(candidate),
        value,
        ctx,
      ),
  },
});
