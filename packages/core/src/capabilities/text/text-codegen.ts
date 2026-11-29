import {
  inlineRichTextChildKinds,
  steppableRichTextChildKinds,
  createRichTextCodegenHandler,
  collectRichTextNodeProps,
} from "#/capabilities/shared/rich-text-codegen.ts";
import {
  dateTimeAuthorPropsKeys,
  paragraphAuthorPropsKeys,
  slideNumberAuthorPropsKeys,
  spanAuthorPropsKeys,
  subAuthorPropsKeys,
  supAuthorPropsKeys,
  textAuthorPropsKeys,
} from "#/capabilities/shared/text-schemas.ts";
import {
  defineObjectCodegen,
  type CodegenContext,
  type DeclarationCodegenHandler,
} from "#/kernel/codegen.ts";
import type { CommonNode } from "#/kernel/document.ts";

const textAllowedPropKeys = new Set(textAuthorPropsKeys);
const paragraphAllowedPropKeys = new Set(paragraphAuthorPropsKeys);
const spanAllowedPropKeys = new Set(spanAuthorPropsKeys);
const supAllowedPropKeys = new Set(supAuthorPropsKeys);
const subAllowedPropKeys = new Set(subAuthorPropsKeys);

function inlineFieldCodegen(
  vanilla: string,
  react: string,
  allowedPropKeys: ReadonlySet<string>,
): DeclarationCodegenHandler {
  const collectProps = (node: CommonNode, ctx: CodegenContext) => {
    if (node.children.length > 0) {
      ctx.fail("invalid-document", `${react} declaration cannot have children`);
    }
    return collectRichTextNodeProps(node, ctx, allowedPropKeys, false);
  };
  return {
    emitVanilla(node, ctx) {
      const callee = ctx.useImport(vanilla);
      const props = collectProps(node, ctx);
      return ctx.formatVanillaCall(
        callee,
        props.length === 0 ? [] : [ctx.formatProps(props)],
      );
    },
    emitReact(node, ctx) {
      return ctx.formatJsxElement(
        ctx.useImport(react),
        collectProps(node, ctx),
        [],
      );
    },
  };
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
    "slide-number": inlineFieldCodegen(
      "slideNumber",
      "SlideNumber",
      new Set(slideNumberAuthorPropsKeys),
    ),
    "date-time": inlineFieldCodegen(
      "dateTime",
      "DateTime",
      new Set(dateTimeAuthorPropsKeys),
    ),
  },
});
