import { readInternalDeclarationProps } from "#/kernel/capability.ts";
import { defineObjectCodegen, type CodegenContext } from "#/kernel/codegen.ts";
import type { CommonNode } from "#/kernel/document.ts";

import { commentDeclarationPropsSchema } from "./comment-declaration.ts";

function commentSource(node: CommonNode, ctx: CodegenContext) {
  const parsed = commentDeclarationPropsSchema.safeParse(
    readInternalDeclarationProps(node),
  );
  if (!parsed.success || node.children.length !== 0) {
    return ctx.fail(
      "invalid-document",
      "Comment requires valid author props and a plain text string",
    );
  }
  const { text, ...props } = parsed.data;
  return {
    props: Object.entries(props).filter(([, value]) => value !== undefined),
    text: ctx.emitValueExpr(text),
  };
}

export const commentCodegen = defineObjectCodegen({
  declarations: {
    comment: {
      emitVanilla(node, ctx) {
        const { props, text } = commentSource(node, ctx);
        return ctx.formatVanillaCall(ctx.useImport("comment"), [
          ctx.formatProps(props),
          text,
        ]);
      },
      emitReact(node, ctx) {
        const { props, text } = commentSource(node, ctx);
        return ctx.formatJsxElement(ctx.useImport("Comment"), props, [
          `{${text}}`,
        ]);
      },
    },
  },
});
