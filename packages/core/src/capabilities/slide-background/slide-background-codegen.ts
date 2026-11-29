import { serializeImageDescriptorValue } from "#/capabilities/shared/image-codegen.ts";
import { slideBackgroundSchema } from "#/kernel/capability.ts";
import { defineSlideCodegen, expr } from "#/kernel/codegen.ts";

/** Source codegen contribution for `Slide.background` / `SlideMaster.background` / `SlideLayout.background` and gradients. */
export const slideBackgroundCodegen = defineSlideCodegen({
  slideProps: {
    background: (value, ctx) => {
      const parsed = slideBackgroundSchema.safeParse(value);
      if (!parsed.success) {
        ctx.fail(
          "unexpressible-value",
          parsed.error.issues[0]?.message ??
            "Slide.background declaration is invalid",
        );
      }
      return expr(ctx.emitValueExpr(parsed.data));
    },
  },
  valueSerializers: [serializeImageDescriptorValue],
});
