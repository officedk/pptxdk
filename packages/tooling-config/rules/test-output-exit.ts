import path from "node:path";

import { defineRule, type RuleContext } from "@boringparts/verule";
import {
  isCallExpression,
  type Node,
  type SourceFile,
} from "typescript-7/unstable/ast";
import {
  TypeFlags,
  type Checker,
  type Project,
  type Type,
} from "typescript-7/unstable/sync";

import { location, withCompilerProject } from "./compiler-project.ts";
import {
  isVerificationFile,
  reportExemptionTableProblems,
  type VerificationExemption,
} from "./verification-files.ts";

const resultTypeNames = new Set(["BuildResult", "EmitResult"]);

const primitiveOrTopFlags =
  TypeFlags.Any |
  TypeFlags.Unknown |
  TypeFlags.Never |
  TypeFlags.Void |
  TypeFlags.Undefined |
  TypeFlags.Null |
  TypeFlags.StringLike |
  TypeFlags.NumberLike |
  TypeFlags.BigIntLike |
  TypeFlags.BooleanLike |
  TypeFlags.ESSymbolLike;

// Standard-library declarations ship inside the `@typescript/typescript-<platform>` package,
// bundled virtual roots, or `@types/node`, depending on the compiler host.
const standardLibraryPath =
  /(?:^|\/)typescript(?:-[^/]+)?\/lib\/lib\.[^/]+\.d\.ts$/u;
const bundledLibraryPath = /(?:^|\/)bundled:\/libs\/lib\.[^/]+\.d\.ts$/u;
const nodeTypesPath = /(?:^|\/)@types\/node\//u;

function isStdlibNonContainerSymbol(type: Type): boolean {
  const declarations = type.getSymbol()?.declarations;
  if (!declarations?.length) return false;
  return declarations.every(
    (declaration) =>
      standardLibraryPath.test(declaration.path) ||
      bundledLibraryPath.test(declaration.path) ||
      nodeTypesPath.test(declaration.path),
  );
}

/**
 * Returns the public result type wrapped anywhere in `type`, unwrapping unions, intersections,
 * aliases, generic arguments (Promise, Array, tuples, Map), index signatures, and plain object or
 * interface properties. `visited` carries the numeric type identity through the whole traversal so
 * self-referential types stop instead of overflowing the stack.
 */
function resultTypeName(
  checker: Checker,
  type: Type | undefined,
  visited: Set<number>,
): string | undefined {
  if (
    type === undefined ||
    (type.flags & primitiveOrTopFlags) !== 0 ||
    visited.has(type.id)
  ) {
    return undefined;
  }
  visited.add(type.id);

  if (type.isUnionType() || type.isIntersectionType()) {
    for (const part of type.getTypes()) {
      const name = resultTypeName(checker, part, visited);
      if (name !== undefined) return name;
    }
    return undefined;
  }

  // A type alias may hide the result type behind its own name, so check both the alias and the
  // resolved symbol. Aliases that wrap a result type are also reached through their type arguments.
  for (const symbol of [type.getAliasSymbol(), type.getSymbol()]) {
    if (symbol !== undefined && resultTypeNames.has(symbol.name)) {
      return symbol.name;
    }
  }

  for (const argument of type.getAliasTypeArguments()) {
    const name = resultTypeName(checker, argument, visited);
    if (name !== undefined) return name;
  }
  if (type.isTypeReference()) {
    for (const argument of checker.getTypeArguments(type)) {
      const name = resultTypeName(checker, argument, visited);
      if (name !== undefined) return name;
    }
  }

  for (const indexInfo of checker.getIndexInfosOfType(type)) {
    const name = resultTypeName(checker, indexInfo.valueType, visited);
    if (name !== undefined) return name;
  }

  // Standard-library containers were already inspected through their type arguments. Walking
  // their methods would inspect dozens of unrelated signatures on every built-in call.
  if (isStdlibNonContainerSymbol(type)) return undefined;
  for (const property of checker.getPropertiesOfType(type)) {
    const propertyType = checker.getTypeOfSymbol(property);
    const name = resultTypeName(checker, propertyType, visited);
    if (name !== undefined) return name;
  }
  return undefined;
}

function inspectFile(
  ctx: RuleContext,
  checker: Checker,
  source: SourceFile,
  exempted: boolean,
): void {
  const visit = (node: Node): void => {
    if (isCallExpression(node) && !exempted) {
      const name = resultTypeName(
        checker,
        checker.getTypeAtLocation(node),
        new Set(),
      );
      if (name !== undefined) {
        ctx.report({
          at: location(node),
          message: `Test module calls a function returning ${name}; capability scenarios and the property oracle runner must be the only test exits that produce PPTX.`,
        });
      }
    }
    node.forEachChild(visit);
  };
  visit(source);
}

function checkProject(
  ctx: RuleContext,
  project: Project,
  exemptions: readonly VerificationExemption[],
): void {
  const exempted = new Set(exemptions.map((exemption) => exemption.file));
  for (const file of ctx.project.sourceFiles) {
    if (!isVerificationFile(file)) continue;
    const source = project.program.getSourceFile(path.resolve(file));
    if (source === undefined) continue;
    inspectFile(ctx, project.checker, source, exempted.has(file));
  }
}

export function createTestOutputExitRule(
  exemptions: readonly VerificationExemption[],
) {
  return defineRule({
    id: "test-output-exit",
    description:
      "Keep test production of BuildResult and EmitResult inside the capability scenario runner and the property oracle runner.",
    run(ctx) {
      reportExemptionTableProblems(ctx, exemptions);
      if (!ctx.project.sourceFiles.some(isVerificationFile)) return;
      withCompilerProject(ctx, (project) =>
        checkProject(ctx, project, exemptions),
      );
    },
  });
}
