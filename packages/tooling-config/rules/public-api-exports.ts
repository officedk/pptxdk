import path from "node:path";

import { defineRule, type RuleContext } from "@boringparts/verule";
import {
  isBlock,
  isExpressionWithTypeArguments,
  isExportAssignment,
  isIdentifier,
  isFunctionLikeDeclaration,
  isImportTypeNode,
  isParameterDeclaration,
  isPrivateIdentifier,
  isPropertyDeclaration,
  isQualifiedName,
  isSourceFile,
  isTypeQueryNode,
  isTypeReferenceNode,
  isVariableDeclaration,
  SyntaxKind,
  type Node,
} from "typescript-7/unstable/ast";
import {
  SignatureKind,
  SymbolFlags,
  type Project,
  type Symbol as CompilerSymbol,
  type Type,
} from "typescript-7/unstable/sync";

import { location, withCompilerProject } from "./compiler-project.ts";
import { runtimePackage } from "./package-name.ts";

const packageDirectory = "packages/pptxdk";
// Cross-platform entries may only expose React and Zod types; ./node also allows Node types.
const crossPlatformDependencies = new Set(["react", "zod"]);
const nodeEntryDependencies = new Set(["react", "node", "zod"]);
const expandedZod =
  /^(?:Zod(?:Object|Union|DiscriminatedUnion|Readonly)|\$Zod(?!TypeInternals$).+)$/u;
const zodSchemaName = /^\$?Zod/u;

type PublicEntry = {
  readonly subpath: string;
  readonly file: string;
};

function packageOf(symbol: CompilerSymbol | undefined): string | undefined {
  const file = symbol?.declarations[0]?.path;
  if (!file?.includes("/node_modules/")) return undefined;
  const [scope, name] = file.split("/node_modules/").at(-1)!.split("/");
  return scope?.startsWith("@") ? runtimePackage(scope + "/" + name) : scope;
}

function isTypeScriptStdlib(symbol: CompilerSymbol, pkg: string): boolean {
  if (pkg === "typescript" || pkg.startsWith("@typescript/typescript-"))
    return true;
  const file = symbol.declarations[0]?.path;
  return file !== undefined && file.includes("/typescript/lib/lib.");
}

/** Inspect declaration signatures reached through one entry's compiler export table, isolated per subpath. */
function inspectEntry(ctx: RuleContext, project: Project, entry: PublicEntry) {
  const checker = project.checker;
  const visited = new Set<number>();
  const inferred = new Set<number>();
  const allowedDependencies =
    entry.subpath === "./node"
      ? nodeEntryDependencies
      : crossPlatformDependencies;

  function gap(node: Node) {
    ctx.recordGaps([
      {
        at: location(node),
        kind: "unresolved-public-type",
        message:
          "The compiler could not resolve this public signature or its declaration.",
      },
    ]);
  }
  function unalias(symbol: CompilerSymbol | undefined) {
    return symbol && symbol.flags & SymbolFlags.Alias
      ? checker.getAliasedSymbol(symbol)
      : symbol;
  }
  function isZodSchemaSymbol(symbol: CompilerSymbol | undefined): boolean {
    const target = unalias(symbol);
    return (
      !!target && zodSchemaName.test(target.name) && packageOf(target) === "zod"
    );
  }
  function isSchema(type: Type | undefined): boolean {
    if (!type) return false;
    if (type.isIntersectionType()) return type.getTypes().some(isSchema);
    return (
      isZodSchemaSymbol(type.getAliasSymbol()) ||
      isZodSchemaSymbol(type.getSymbol())
    );
  }
  function checkSymbol(symbol: CompilerSymbol | undefined, site: Node) {
    const target = unalias(symbol);
    if (!target || checker.isUnknownSymbol(target)) {
      gap(site);
      return;
    }
    const pkg = packageOf(target);
    if (pkg) {
      if (
        !isTypeScriptStdlib(target, pkg) &&
        (!allowedDependencies.has(pkg) ||
          (pkg === "zod" && expandedZod.test(target.name)))
      ) {
        ctx.report({
          at: location(site),
          message: `Public signatures of ${entry.subpath} cannot expose ${pkg}.${target.name}.`,
        });
      }
      return;
    }
    if (visited.has(target.id)) return;
    visited.add(target.id);
    for (const handle of target.declarations) {
      const declaration = handle.resolve();
      if (declaration) visit(declaration);
      else gap(site);
    }
  }

  function inspectType(type: Type | undefined, site: Node) {
    if (!type || type.isErrorType()) {
      gap(site);
      return;
    }
    if (inferred.has(type.id)) return;
    inferred.add(type.id);
    if (type.isUnionType() || type.isIntersectionType())
      for (const part of type.getTypes()) inspectType(part, site);
    for (const arg of type.getAliasTypeArguments()) inspectType(arg, site);
    if (type.isTypeReference())
      for (const arg of checker.getTypeArguments(type)) inspectType(arg, site);
    const symbol = type.getAliasSymbol() ?? type.getSymbol();
    if (!symbol) return;
    if (
      packageOf(symbol) ||
      (symbol.name !== "__type" &&
        symbol.name !== "__object" &&
        symbol.name !== "__function")
    ) {
      checkSymbol(symbol, site);
      return;
    }
    for (const member of checker.getPropertiesOfType(type))
      inspectType(checker.getTypeOfSymbol(member), site);
    for (const signature of checker.getSignaturesOfType(
      type,
      SignatureKind.Call,
    )) {
      inspectType(checker.getReturnTypeOfSignature(signature), site);
      for (const param of signature.getParameters())
        inspectType(checker.getTypeOfSymbol(param), site);
    }
  }

  function inspectExport(exported: CompilerSymbol, site: Node) {
    let target = unalias(exported)!;
    let decl = target.valueDeclaration?.resolve();
    if (decl && isExportAssignment(decl) && isIdentifier(decl.expression)) {
      target = unalias(checker.getSymbolAtLocation(decl.expression)) ?? target;
      decl = target.valueDeclaration?.resolve();
    }
    if (decl && (isVariableDeclaration(decl) || isExportAssignment(decl))) {
      if (isSchema(checker.getTypeOfSymbol(target))) {
        const annotation = isVariableDeclaration(decl) ? decl.type : undefined;
        const typeName =
          annotation &&
          isTypeReferenceNode(annotation) &&
          annotation.typeArguments?.length === 1
            ? annotation.typeName
            : undefined;
        const actual =
          typeName &&
          unalias(
            checker.getSymbolAtLocation(
              isQualifiedName(typeName) ? typeName.right : typeName,
            ),
          );
        if (actual?.name !== "ZodType" || packageOf(actual) !== "zod") {
          ctx.report({
            at: location(
              isVariableDeclaration(decl) ? decl.name : decl.expression,
            ),
            message: `Declare the exported schema ${exported.name} explicitly as z.ZodType<T>.`,
          });
          return;
        }
      }
    }
    checkSymbol(target, decl ?? site);
  }

  function visit(node: Node) {
    if (isSourceFile(node)) {
      for (const symbol of checker.getExportsOfModule(
        checker.getSymbolAtLocation(node)!,
      ))
        inspectExport(symbol, node);
      return;
    }
    if (
      isBlock(node) ||
      ("name" in node && node.name && isPrivateIdentifier(node.name as Node)) ||
      ("modifiers" in node &&
        (node.modifiers as Node[] | undefined)?.some(
          (m) => m.kind === SyntaxKind.PrivateKeyword,
        ))
    )
      return;
    if (
      isTypeReferenceNode(node) ||
      isTypeQueryNode(node) ||
      isImportTypeNode(node) ||
      isExpressionWithTypeArguments(node)
    ) {
      const name = isTypeReferenceNode(node)
        ? node.typeName
        : isTypeQueryNode(node)
          ? node.exprName
          : isImportTypeNode(node)
            ? node.qualifier
            : node.expression;
      if (name)
        checkSymbol(
          checker.getSymbolAtLocation(
            isQualifiedName(name) ? name.right : name,
          ),
          node,
        );
      else inspectType(checker.getTypeAtLocation(node), node);
    }
    if (
      isVariableDeclaration(node) ||
      isPropertyDeclaration(node) ||
      isParameterDeclaration(node)
    ) {
      if (node.type) visit(node.type);
      else inspectType(checker.getTypeAtLocation(node.name), node.name);
      return;
    }
    if (
      isFunctionLikeDeclaration(node) &&
      !node.type &&
      node.kind !== SyntaxKind.Constructor
    ) {
      const signature = checker.getSignatureFromDeclaration(node);
      if (signature)
        inspectType(checker.getReturnTypeOfSignature(signature), node);
    }
    node.forEachChild(visit);
  }

  const file = project.program.getSourceFile(entry.file);
  const module = file && checker.getSymbolAtLocation(file);
  if (!file || !module) {
    ctx.recordGaps([
      {
        kind: "unresolved-public-entry",
        message: `No module symbol for ${entry.file}.`,
      },
    ]);
    return;
  }
  for (const exported of checker.getExportsOfModule(module))
    inspectExport(exported, file);
}

export const publicApiExports = defineRule({
  id: "public-api-exports",
  description:
    "Keep all published SDK entry signatures flat and independent of implementation libraries.",
  run(ctx) {
    const configBase = path.posix.basename(ctx.project.configFile);
    if (
      path.posix.dirname(ctx.project.configFile) !== packageDirectory ||
      (configBase !== "tsconfig.json" && configBase !== "tsconfig.node.json") ||
      !ctx.project.sourceFiles.length
    )
      return;
    const manifest = JSON.parse(
      ctx.readAdditionalInput(packageDirectory + "/package.json"),
    ) as {
      exports: Record<string, string | { source?: string }>;
    };
    const entries: PublicEntry[] = [];
    for (const [name, value] of Object.entries(manifest.exports)) {
      const source = typeof value === "string" ? value : value.source;
      if (source && !source.includes("*"))
        entries.push({
          subpath: name,
          file: path.resolve(packageDirectory, source),
        });
      else
        ctx.recordGaps([
          {
            kind: "unresolved-public-entry",
            message: `No individual source entry for ${name}.`,
          },
        ]);
    }
    withCompilerProject(ctx, (project) => {
      for (const entry of entries) inspectEntry(ctx, project, entry);
    });
  },
});
