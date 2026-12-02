import {
  defineRule,
  type RuleContext,
  type SyntaxNodeResult,
  type SyntaxRef,
} from "@boringparts/verule";

const keyListName =
  /(?:allow(?:ed)?|supported|valid|known)(?:[a-z]*(?:keys?|props?|params?|parameters?|attributes?|properties|fields?))(?:list|set)?$|(?:prop|param|style|attribute|property|field)keys?(?:list|set)?$/iu;
const keyVariable =
  /^(?:key|propKey|fieldKey|styleKey|propertyName|attributeName)$/iu;
const literalArray = /^\s*(?:new\s+Set\s*(?:<[^>]+>)?\s*\(\s*)?\[\s*["'`]/u;

async function inspectList(
  ctx: RuleContext,
  ref: SyntaxRef,
  seen: Set<string>,
): Promise<void> {
  const [node] = await ctx.syntaxOf([ref], {
    select: {
      kind: true,
      initializer: true,
      text: true,
      location: true,
      expression: true,
      arguments: true,
    },
  });
  if (!node?.location || !node.text) return;
  const key =
    node.location.file + ":" + node.location.start + ":" + node.location.end;
  if (seen.has(key)) return;
  seen.add(key);
  if (node.kind === "Identifier") {
    const [declaration] = await ctx.resolveDeclarations([ref], {
      select: { syntax: true },
    });
    if (declaration?.syntax) await inspectList(ctx, declaration.syntax, seen);
  } else if (node.initializer) {
    await inspectList(ctx, node.initializer, seen);
  } else if (
    node.kind === "NewExpression" &&
    /^new\s+Set\b/u.test(node.text) &&
    node.arguments[0]
  ) {
    await inspectList(ctx, node.arguments[0], seen);
  } else if (
    node.kind === "AsExpression" ||
    node.kind === "ParenthesizedExpression" ||
    node.kind === "SatisfiesExpression"
  ) {
    if (node.expression) await inspectList(ctx, node.expression, seen);
  } else if (
    node.kind === "ArrayLiteralExpression" &&
    literalArray.test(node.text)
  ) {
    ctx.report({
      at: node.location,
      message:
        "Derive the allowed property keys from the owning Zod object shape.",
    });
  } else if (
    node.kind === "ArrayLiteralExpression" &&
    node.text.includes("...")
  ) {
    ctx.recordGaps([
      {
        at: node.location,
        kind: "composed-property-keys",
        message:
          "Runtime spreads can combine schema keys and fields owned by other declarations.",
      },
    ]);
  }
}

export const schemaShapeKeys = defineRule({
  id: "schema-shape-keys",
  description:
    "Derive capability property allowlists from the owning schema shape.",
  async run(ctx) {
    const files = ctx.project.sourceFiles.filter(
      (file) =>
        file.startsWith("packages/core/src/capabilities/") &&
        !/\/(?:test|fixtures)\//u.test(file),
    );
    if (!files.length || !ctx.project.configFile.startsWith("packages/core/"))
      return;
    const visited = new Set<string>();
    const variables = await ctx.findSyntax({
      files,
      kinds: ["VariableDeclaration"],
    });
    for (const variable of variables) {
      if (
        keyListName.test(/^([\w$]+)/u.exec(variable.text)?.[1] ?? "") &&
        variable.initializer
      ) {
        await inspectList(ctx, variable.initializer, visited);
      }
    }
    const calls = await ctx.findSyntax({
      files,
      kinds: ["CallExpression"],
      calleeNames: ["has", "includes"],
    });
    const enumerations: readonly SyntaxNodeResult[] = await ctx.findSyntax({
      files,
      kinds: ["CallExpression"],
      textIncludes: ["Object.keys(", ".keys.some("],
      calleeNames: ["filter", "find", "some", "every", "forEach", "map"],
    });
    for (const call of calls) {
      if (!call.arguments?.[0] || !call.expression) continue;
      const [argument, member] = await ctx.syntaxOf(
        [call.arguments[0], call.expression],
        { select: { kind: true, text: true, expression: true } },
      );
      if (
        argument?.kind !== "Identifier" ||
        !argument.text ||
        !member?.expression
      )
        continue;
      // A short key name is meaningful when the callback actually iterates property names.
      if (
        keyVariable.test(argument.text) ||
        enumerations.some(
          (outer) =>
            outer.location.file === call.location.file &&
            outer.location.start <= call.location.start &&
            outer.location.end >= call.location.end &&
            new RegExp(
              "\\(\\s*\\(?\\s*" + argument.text + "\\s*\\)?\\s*=>",
              "u",
            ).test(outer.text),
        )
      ) {
        await inspectList(ctx, member.expression, visited);
      }
    }
  },
});
