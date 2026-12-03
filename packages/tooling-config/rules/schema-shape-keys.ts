import path from "node:path";

import { defineRule, type RuleContext } from "@boringparts/verule";
import {
  isArrayBindingPattern,
  isArrayLiteralExpression,
  isAsExpression,
  isBinaryExpression,
  isBindingElement,
  isCallExpression,
  isForInStatement,
  isForOfStatement,
  isFunctionLikeDeclaration,
  isIdentifier,
  isLiteralExpression,
  isNewExpression,
  isObjectLiteralExpression,
  isParameterDeclaration,
  isParenthesizedExpression,
  isPropertyAccessExpression,
  isPropertyAssignment,
  isSatisfiesExpression,
  isSpreadAssignment,
  isSpreadElement,
  isStringLiteralLikeNode,
  isVariableDeclaration,
  NodeFlags,
  SyntaxKind,
  type Node,
} from "typescript-7/unstable/ast";
import {
  SymbolFlags,
  type Checker,
  type Project,
} from "typescript-7/unstable/sync";

import { location, withCompilerProject } from "./compiler-project.ts";

const keyListName =
  /(?:allow(?:ed)?|supported|valid|known)[a-z]*(?:keys?|props?|params?|parameters?|attributes?|properties|fields?)(?:list|set)?$|(?:prop|param|style|attribute|property|field)keys?(?:list|set)?$/iu;

function declaration(node: Node, checker: Checker) {
  const symbol = checker.getSymbolAtLocation(node);
  const resolved =
    symbol && symbol.flags & SymbolFlags.Alias
      ? checker.getAliasedSymbol(symbol)
      : symbol;
  return resolved?.valueDeclaration?.resolve();
}

function unwrapExpression(node: Node): Node {
  let current = node;
  while (
    isParenthesizedExpression(current) ||
    isAsExpression(current) ||
    isSatisfiesExpression(current)
  )
    current = current.expression;
  return current;
}

function isLiteralAllowlistValue(node: Node): boolean {
  const value = unwrapExpression(node);
  return (
    value.kind === SyntaxKind.TrueKeyword ||
    value.kind === SyntaxKind.FalseKeyword ||
    isLiteralExpression(value)
  );
}

/** The first binding of an Object.entries tuple is the key. The second can legitimately be checked against literal enum values. */
function isPropertyKey(node: Node, checker: Checker): boolean {
  let binding = declaration(node, checker);
  if (!binding) return false;
  let tuple = false;
  if (isBindingElement(binding)) {
    const pattern = binding.parent;
    if (!isArrayBindingPattern(pattern) || pattern.elements[0] !== binding)
      return false;
    tuple = true;
    binding = pattern.parent;
  }

  let source: Node | undefined;
  if (isVariableDeclaration(binding)) {
    const loop = binding.parent.parent;
    if (isForInStatement(loop)) return !tuple;
    if (isForOfStatement(loop)) source = loop.expression;
  } else if (isParameterDeclaration(binding)) {
    const callback = binding.parent;
    if (
      !isFunctionLikeDeclaration(callback) ||
      callback.parameters[0] !== binding
    )
      return false;
    const call = callback.parent;
    if (
      isCallExpression(call) &&
      isPropertyAccessExpression(call.expression) &&
      call.arguments[0] === callback
    )
      source = call.expression.expression;
  }
  const aliases = new Set<Node>();
  while (source) {
    source = unwrapExpression(source);
    if (!isIdentifier(source)) break;
    const local = declaration(source, checker);
    if (
      !local ||
      !isVariableDeclaration(local) ||
      !(local.parent.flags & NodeFlags.Const) ||
      aliases.has(local)
    )
      return false;
    aliases.add(local);
    source = local.initializer;
  }
  if (!source) return false;
  if (isPropertyAccessExpression(source))
    return !tuple && source.name.getText() === "keys";
  if (
    !isCallExpression(source) ||
    !isPropertyAccessExpression(source.expression)
  )
    return false;
  const iterator = source.expression;
  return (
    iterator.expression.getText() === "Object" &&
    iterator.name.getText() === (tuple ? "entries" : "keys")
  );
}

function checkLists(ctx: RuleContext, project: Project, files: string[]) {
  const seen = new Set<Node>();
  function inspectList(node: Node) {
    if (seen.has(node)) return;
    seen.add(node);
    if (isIdentifier(node)) {
      const binding = declaration(node, project.checker);
      if (binding && isVariableDeclaration(binding) && binding.initializer)
        inspectList(binding.initializer);
    } else if (
      isNewExpression(node) &&
      node.expression.getText() === "Set" &&
      node.arguments?.[0]
    ) {
      inspectList(node.arguments[0]);
    } else if (
      isAsExpression(node) ||
      isParenthesizedExpression(node) ||
      isSatisfiesExpression(node)
    ) {
      inspectList(node.expression);
    } else if (isObjectLiteralExpression(node)) {
      if (
        node.properties.length &&
        node.properties.every(
          (property) =>
            isPropertyAssignment(property) &&
            isLiteralAllowlistValue(property.initializer),
        )
      ) {
        ctx.report({
          at: location(node),
          message:
            "Derive the allowed property keys from the owning Zod object shape.",
        });
      } else if (node.properties.some(isSpreadAssignment)) {
        ctx.recordGaps([
          {
            at: location(node),
            kind: "composed-property-keys",
            message:
              "Runtime spreads can combine schema keys and fields owned by other declarations.",
          },
        ]);
      }
    } else if (isArrayLiteralExpression(node)) {
      if (
        node.elements.length &&
        node.elements.every(isStringLiteralLikeNode)
      ) {
        ctx.report({
          at: location(node),
          message:
            "Derive the allowed property keys from the owning Zod object shape.",
        });
      } else if (node.elements.some(isSpreadElement)) {
        ctx.recordGaps([
          {
            at: location(node),
            kind: "composed-property-keys",
            message:
              "Runtime spreads can combine schema keys and fields owned by other declarations.",
          },
        ]);
      }
    }
  }
  function visit(node: Node) {
    if (
      isVariableDeclaration(node) &&
      keyListName.test(node.name.getText()) &&
      node.initializer
    ) {
      inspectList(node.initializer);
    } else if (
      isCallExpression(node) &&
      isPropertyAccessExpression(node.expression) &&
      node.expression.expression.getText() === "Object" &&
      node.expression.name.getText() === "hasOwn"
    ) {
      const [lookup, key] = node.arguments;
      if (
        lookup &&
        key &&
        isIdentifier(key) &&
        isPropertyKey(key, project.checker)
      )
        inspectList(lookup);
    } else if (
      isBinaryExpression(node) &&
      node.operatorToken.kind === SyntaxKind.InKeyword
    ) {
      if (isIdentifier(node.left) && isPropertyKey(node.left, project.checker))
        inspectList(node.right);
    } else if (
      isCallExpression(node) &&
      isPropertyAccessExpression(node.expression) &&
      (node.expression.name.getText() === "includes" ||
        node.expression.name.getText() === "has")
    ) {
      const key = node.arguments[0];
      if (key && isIdentifier(key) && isPropertyKey(key, project.checker))
        inspectList(node.expression.expression);
    }
    node.forEachChild(visit);
  }
  for (const file of files) {
    const source = project.program.getSourceFile(path.resolve(file));
    if (source) visit(source);
  }
}

export const schemaShapeKeys = defineRule({
  id: "schema-shape-keys",
  description:
    "Derive capability property allowlists from the owning schema shape.",
  run(ctx) {
    if (!ctx.project.configFile.startsWith("packages/core/")) return;
    const files = ctx.project.sourceFiles.filter(
      (file) =>
        file.startsWith("packages/core/src/capabilities/") &&
        !/\/(?:test|fixtures)\//u.test(file),
    );
    if (files.length)
      withCompilerProject(ctx, (project) => checkLists(ctx, project, files));
  },
});
