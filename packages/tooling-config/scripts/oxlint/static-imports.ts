type ImportSource = {
  readonly type: string;
  readonly expressions?: readonly unknown[];
};

type RuleContext = {
  report(diagnostic: {
    readonly node: ImportSource;
    readonly message: string;
  }): void;
};

export default {
  meta: { name: "pptxdk" },
  rules: {
    "quote-static-import": {
      create(context: RuleContext) {
        return {
          ImportExpression({ source }: { readonly source: ImportSource }) {
            // Oxlint's native import restrictions only inspect string literals.
            if (
              source.type === "TemplateLiteral" &&
              source.expressions?.length === 0
            ) {
              context.report({
                node: source,
                message:
                  "Use a quoted string so the static import is checked against layer boundaries.",
              });
            }
          },
        };
      },
    },
  },
};
