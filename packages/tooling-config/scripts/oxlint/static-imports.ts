type ImportSource = {
  readonly type: string;
  readonly value?: unknown;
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
            if (source.type !== "Literal" || typeof source.value !== "string") {
              context.report({
                node: source,
                message:
                  "Use a quoted string literal so dynamic import() is checked against layer boundaries.",
              });
            }
          },
        };
      },
    },
  },
};
