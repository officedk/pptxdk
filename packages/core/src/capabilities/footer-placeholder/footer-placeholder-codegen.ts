import {
  footerPlaceholdersSchema,
  slideDateTimeValueSchema,
  slideFooterValueSchema,
  slideNumberValueSchema,
} from "#/kernel/capability.ts";
import {
  defineSlideCodegen,
  serializeValidatedValue,
} from "#/kernel/codegen.ts";

/** Source codegen contribution for `footerPlaceholders` and slide `footer` / `dateTime` / `slideNumber`. */
export const footerPlaceholderCodegen = defineSlideCodegen({
  slideProps: {
    footerPlaceholders: (value, ctx) =>
      serializeValidatedValue(
        "footerPlaceholders",
        (candidate) => footerPlaceholdersSchema.safeParse(candidate),
        value,
        ctx,
      ),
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
        (candidate) => slideDateTimeValueSchema.safeParse(candidate),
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
