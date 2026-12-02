import path from "node:path";

import {
  defineRule,
  type DiagnosticLocation,
  type RuleContext,
} from "@boringparts/verule";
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
  API,
  SignatureKind,
  SymbolFlags,
  type Project,
  type Symbol as CompilerSymbol,
  type Type,
} from "typescript-7/unstable/sync";

const packageDirectory = "packages/pptxdk";
const internalPackages = new Set([
  "@resvg/resvg-js",
  "esbuild",
  "fflate",
  "fontkit",
  "harfbuzzjs",
  "jpeg-js",
  "linebreak",
  "pngjs",
  "react-reconciler",
  "yoga-layout",
]);
const expandedZod = /^Zod(?:Object|Union|DiscriminatedUnion|Readonly)$/u;

function location(node: Node): DiagnosticLocation {
  const file = node.getSourceFile();
  const start = node.getStart(file);
  const end = node.getEnd();
  const first = file.getLineAndCharacterOfPosition(start);
  const last = file.getLineAndCharacterOfPosition(end);
  return {
    file: path.relative(process.cwd(), file.fileName).split(path.sep).join("/"),
    line: first.line + 1,
    column: first.character + 1,
    endLine: last.line + 1,
    endColumn: last.character + 1,
    start: Buffer.byteLength(file.text.slice(0, start)),
    end: Buffer.byteLength(file.text.slice(0, end)),
  };
}

function packageOf(symbol: CompilerSymbol | undefined): string | undefined {
  const file = symbol?.declarations[0]?.path;
  if (!file?.includes("/node_modules/")) return undefined;
  const parts = file.split("/node_modules/").at(-1)!.split("/");
  return parts[0] === "@types"
    ? parts[1]
    : parts[0]?.startsWith("@")
      ? parts.slice(0, 2).join("/")
      : parts[0];
}

/** Inspect declaration signatures reached through the compiler's actual export table, including star exports and overloads. */
function inspectExports(ctx: RuleContext, project: Project, entries: string[]) {
  const checker = project.checker;
  const visited = new Set<number>();
  const inferred = new Set<number>();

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
  function checkSymbol(symbol: CompilerSymbol | undefined, site: Node) {
    const target = unalias(symbol);
    if (!target || checker.isUnknownSymbol(target)) {
      gap(site);
      return;
    }
    const pkg = packageOf(target);
    if (pkg) {
      if (
        internalPackages.has(pkg) ||
        (pkg === "zod" && expandedZod.test(target.name))
      ) {
        ctx.report({
          at: location(site),
          message: `Public signatures cannot expose ${pkg}.${target.name}.`,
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
      const value = checker.getTypeOfSymbol(target)?.getSymbol();
      if (value?.name.startsWith("Zod") && packageOf(value) === "zod") {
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

  for (const entry of entries) {
    const file = project.program.getSourceFile(entry);
    const module = file && checker.getSymbolAtLocation(file);
    if (!file || !module) {
      ctx.recordGaps([
        {
          kind: "unresolved-public-entry",
          message: `No module symbol for ${entry}.`,
        },
      ]);
      continue;
    }
    for (const exported of checker.getExportsOfModule(module))
      inspectExport(exported, file);
  }
}

export const publicApiExports = defineRule({
  id: "public-api-exports",
  description:
    "Keep all published SDK entry signatures flat and independent of implementation libraries.",
  run(ctx) {
    if (
      path.posix.dirname(ctx.project.configFile) !== packageDirectory ||
      !ctx.project.sourceFiles.length
    )
      return;
    const manifest = JSON.parse(
      ctx.readAdditionalInput(packageDirectory + "/package.json"),
    ) as { exports: Record<string, string | { source?: string }> };
    const entries: string[] = [];
    for (const [name, value] of Object.entries(manifest.exports)) {
      const source = typeof value === "string" ? value : value.source;
      if (source && !source.includes("*"))
        entries.push(path.resolve(packageDirectory, source));
      else
        ctx.recordGaps([
          {
            kind: "unresolved-public-entry",
            message: `No individual source entry for ${name}.`,
          },
        ]);
    }
    // Verule runs this workspace config at its root. Its query API does not enumerate module exports.
    const api = new API({ cwd: process.cwd() });
    try {
      using snapshot = api.updateSnapshot({
        openProjects: [path.resolve(ctx.project.configFile)],
      });
      const project = snapshot.getProject(path.resolve(ctx.project.configFile));
      if (!project)
        throw new Error(`Unable to open ${ctx.project.configFile}.`);
      inspectExports(ctx, project, entries);
    } finally {
      api.close();
    }
  },
});
