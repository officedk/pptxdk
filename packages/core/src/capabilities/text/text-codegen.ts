import {
  inlineRichTextChildKinds,
  steppableRichTextChildKinds,
  createRichTextCodegenHandler,
  collectRichTextNodeProps,
} from "#/capabilities/shared/rich-text-codegen.ts";
import {
  paragraphAuthorPropsKeys,
  slideNumberAuthorPropsKeys,
  spanAuthorPropsKeys,
  subAuthorPropsKeys,
  supAuthorPropsKeys,
  textAuthorPropsKeys,
} from "#/capabilities/shared/text-schemas.ts";
import { defineObjectCodegen, type CodegenContext } from "#/kernel/codegen.ts";
import type { CommonNode } from "#/kernel/document.ts";

const textAllowedPropKeys = new Set(textAuthorPropsKeys);
const paragraphAllowedPropKeys = new Set(paragraphAuthorPropsKeys);
const spanAllowedPropKeys = new Set(spanAuthorPropsKeys);
const supAllowedPropKeys = new Set(supAuthorPropsKeys);
const subAllowedPropKeys = new Set(subAuthorPropsKeys);
const slideNumberAllowedPropKeys = new Set(slideNumberAuthorPropsKeys);

function emitSlideNumberProps(
  node: CommonNode,
  ctx: CodegenContext,
): readonly (readonly [string, unknown])[] {
  if (node.children.length > 0) {
    ctx.fail(
      "invalid-document",
      "SlideNumber declaration cannot have children",
    );
  }
  return collectRichTextNodeProps(node, ctx, slideNumberAllowedPropKeys, false);
}

/** Source codegen contribution for `text`, `paragraph`, `span`, and `slide-number` declarations. */
export const textCodegen = defineObjectCodegen({
  declarations: {
    text: createRichTextCodegenHandler({
      vanillaFactory: "text",
      reactComponent: "Text",
      allowedPropKeys: textAllowedPropKeys,
      allowedChildKinds: steppableRichTextChildKinds,
      supportObjectExtras: true,
    }),
    paragraph: createRichTextCodegenHandler({
      vanillaFactory: "paragraph",
      reactComponent: "P",
      allowedPropKeys: paragraphAllowedPropKeys,
      allowedChildKinds: inlineRichTextChildKinds,
      supportObjectExtras: true,
    }),
    span: createRichTextCodegenHandler({
      vanillaFactory: "span",
      reactComponent: "Span",
      allowedPropKeys: spanAllowedPropKeys,
      allowedChildKinds: inlineRichTextChildKinds,
      supportObjectExtras: false,
    }),
    sup: createRichTextCodegenHandler({
      vanillaFactory: "sup",
      reactComponent: "Sup",
      allowedPropKeys: supAllowedPropKeys,
      allowedChildKinds: inlineRichTextChildKinds,
      supportObjectExtras: false,
    }),
    sub: createRichTextCodegenHandler({
      vanillaFactory: "sub",
      reactComponent: "Sub",
      allowedPropKeys: subAllowedPropKeys,
      allowedChildKinds: inlineRichTextChildKinds,
      supportObjectExtras: false,
    }),
    "slide-number": {
      emitVanilla(node, ctx) {
        const callee = ctx.useImport("slideNumber");
        const propsEntries = emitSlideNumberProps(node, ctx);
        const args =
          propsEntries.length === 0 ? [] : [ctx.formatProps(propsEntries)];
        return ctx.formatVanillaCall(callee, args);
      },
      emitReact(node, ctx) {
        const tag = ctx.useImport("SlideNumber");
        const propsEntries = emitSlideNumberProps(node, ctx);
        return ctx.formatJsxElement(tag, propsEntries, []);
      },
    },
  },
});
