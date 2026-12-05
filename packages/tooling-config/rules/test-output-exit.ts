import path from "node:path";

import { defineRule, type RuleContext } from "@boringparts/verule";
import {
  isCallExpression,
  type Node,
  type SourceFile,
} from "typescript-7/unstable/ast";
import type { Checker, Project, Type } from "typescript-7/unstable/sync";

import { location, withCompilerProject } from "./compiler-project.ts";
import {
  exemptionsForProject,
  isVerificationFile,
  reportExemptionProblems,
  type VerificationExemption,
} from "./verification-files.ts";

const resultTypeNames = new Set(["BuildResult", "EmitResult"]);

function resultTypeName(
  checker: Checker,
  type: Type | undefined,
  visited: Set<number>,
): string | undefined {
  if (type === undefined || visited.has(type.id)) return undefined;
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
          message: `Test module calls a function returning ${name}; capability scenarios must be the only test exit that produces PPTX.`,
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
      "Keep test production of BuildResult and EmitResult inside the capability scenario runner.",
    run(ctx) {
      if (!ctx.project.sourceFiles.some(isVerificationFile)) return;
      reportExemptionProblems(
        ctx,
        exemptionsForProject(ctx.project.configFile, exemptions),
      );
      withCompilerProject(ctx, (project) =>
        checkProject(
          ctx,
          project,
          exemptionsForProject(ctx.project.configFile, exemptions),
        ),
      );
    },
  });
}
