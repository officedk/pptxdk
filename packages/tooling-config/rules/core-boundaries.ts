import { createRequire, isBuiltin } from "node:module";
import path from "node:path";

import {
  defineRule,
  type DiagnosticBasis,
  type ModuleDependency,
  type RuleContext,
  type SyntaxRef,
} from "@boringparts/verule";

import { runtimePackage } from "./package-name.ts";

const coreSource = "packages/core/src/";
const validation = {
  name: "@pptxdk/validation",
  directory: "packages/validation",
};
const adapters = [
  { name: "@pptxdk/preview", directory: "packages/preview" },
  { name: "@pptxdk/react", directory: "packages/react" },
  { name: "@officedk/pptxdk", directory: "packages/pptxdk" },
  { name: "react" },
];
const webPackageDirectories = new Set([
  "packages/core",
  "packages/react",
  "packages/preview",
]);
const pptxdkDirectory = "packages/pptxdk";
const defaultCrossPlatformEntries = [
  "packages/pptxdk/src/index.ts",
  "packages/pptxdk/src/react.ts",
  "packages/pptxdk/src/vanilla.ts",
  "packages/pptxdk/src/capabilities.ts",
  "packages/pptxdk/src/preview.ts",
];
const forbiddenHostPackages = new Set([
  "@resvg/resvg-js",
  "esbuild",
  "@boringparts/cli-contract",
  "@officedk/pptxdk/node",
]);
const forbiddenHostModule =
  /^packages\/pptxdk\/(?:src|dist)\/(?:(?:node|cli|cli-commands|bundled-fonts|system-fonts|source-placement)(?:\.(?:d\.[cm]?ts|[cm]?[jt]sx?))?|system-fonts\/.*)$/u;

function coreLayer(file: string): string {
  const [layer = "", capability] = file.slice(coreSource.length).split("/");
  return layer === "capabilities" ? `capabilities/${capability}` : layer;
}

function allowsLayer(source: string, target: string): boolean {
  if (source === target || target === "kernel" || source === "index.ts")
    return true;
  if (source === "document") return target !== "index.ts";
  return source.startsWith("capabilities/") && target === "capabilities/shared";
}

function boundaryViolation(
  directory: string,
  file: string,
  packageName: string | null,
  targetFile: string | null,
  specifier: string | null,
): string | undefined {
  function matches(pkg: { name: string; directory?: string }): boolean {
    if (targetFile !== null) {
      return (
        pkg.name === packageName ||
        (pkg.directory !== undefined &&
          targetFile.startsWith(`${pkg.directory}/`))
      );
    }
    // Undeclared workspace packages can be unreachable under pnpm. React may resolve to @types/react.
    return (
      pkg.name === packageName ||
      specifier === pkg.name ||
      specifier?.startsWith(`${pkg.name}/`) === true
    );
  }
  if (directory === "packages/core" && targetFile?.startsWith(coreSource)) {
    const sourceLayer = coreLayer(file);
    const targetLayer = coreLayer(targetFile);
    if (!allowsLayer(sourceLayer, targetLayer)) {
      return `The ${sourceLayer} layer cannot depend on the ${targetLayer} layer (${targetFile}).`;
    }
  }
  if (directory !== validation.directory && matches(validation)) {
    return "Production code cannot depend on the test-only @pptxdk/validation package.";
  }
  if (directory === "packages/core") {
    const adapter = adapters.find(matches);
    if (adapter)
      return `Core production code cannot depend on ${adapter.name}.`;
  }
  return undefined;
}

function isProduction(file: string, directory: string): boolean {
  if (directory === "packages/tooling-config") {
    // The tooling package exports its configuration and rules directly from TypeScript.
    return (
      file.startsWith(`${directory}/`) &&
      (file.endsWith(".config.ts") ||
        file === `${directory}/verule.ts` ||
        file.startsWith(`${directory}/rules/`))
    );
  }
  return (
    file.startsWith(`${directory}/src/`) && !/\/(?:fixtures|test)\//u.test(file)
  );
}

function matchesPackage(candidate: string | null, target: string): boolean {
  return (
    candidate === target ||
    (candidate !== null && candidate.startsWith(`${target}/`))
  );
}

/** Check whether a module dependency crosses from pure Web code into a Node-host module or package. */
function hostBoundaryViolation(
  dependency: ModuleDependency,
): string | undefined {
  const targetFile =
    dependency.status === "resolved" ? dependency.targetFile : null;
  if (targetFile !== null && forbiddenHostModule.test(targetFile)) {
    return `Cross-platform Web code cannot depend on Node host module ${targetFile}.`;
  }
  const spec = dependency.specifier;
  if (spec !== null && (spec.startsWith("./") || spec.startsWith("../"))) {
    const resolvedRelative = path.posix.normalize(
      path.posix.join(path.posix.dirname(dependency.file), spec),
    );
    if (forbiddenHostModule.test(resolvedRelative)) {
      return `Cross-platform Web code cannot depend on Node host module ${resolvedRelative}.`;
    }
  }
  const packageName =
    dependency.status === "inconclusive" || dependency.packageName === null
      ? null
      : runtimePackage(dependency.packageName);
  if (spec !== null && (spec.startsWith("node:") || isBuiltin(spec))) {
    return `Cross-platform Web code cannot depend on Node built-in module ${spec}.`;
  }
  if (packageName === "node") {
    return "Cross-platform Web code cannot depend on @types/node.";
  }
  if (packageName?.startsWith("@babel/") || spec?.startsWith("@babel/")) {
    return `Cross-platform Web code cannot depend on ${spec ?? packageName}.`;
  }
  for (const pkg of forbiddenHostPackages) {
    if (matchesPackage(packageName, pkg) || matchesPackage(spec, pkg)) {
      return `Cross-platform Web code cannot depend on ${pkg}.`;
    }
  }
  return undefined;
}

/** Collect cross-platform entry files from packages/pptxdk/package.json (excluding ./node). */
function resolveCrossPlatformEntries(
  ctx: RuleContext,
  productionFiles: ReadonlySet<string>,
): readonly string[] {
  try {
    const manifest = JSON.parse(
      ctx.readAdditionalInput(`${pptxdkDirectory}/package.json`),
    ) as {
      exports?: Record<string, string | { source?: string }>;
    };
    const entries: string[] = [];
    for (const [subpath, value] of Object.entries(manifest.exports ?? {})) {
      if (subpath === "./node") continue;
      const source = typeof value === "string" ? value : value.source;
      if (!source || source.includes("*")) continue;
      const normalized = path.posix.normalize(
        path.posix.join(pptxdkDirectory, source),
      );
      if (productionFiles.has(normalized)) {
        entries.push(normalized);
      }
    }
    if (entries.length > 0) return entries;
  } catch {
    // Minimal fixture projects can omit package.json and still define canonical entrypoints.
  }
  return defaultCrossPlatformEntries.filter((entry) =>
    productionFiles.has(entry),
  );
}

/** Walk the dependency closure from cross-platform pptxdk entries without traversing into Node-host modules. */
function checkPptxdkCrossPlatformBoundaries(
  ctx: RuleContext,
  files: readonly string[],
  dependencies: readonly ModuleDependency[],
): void {
  const productionFiles = new Set(files);
  const depsByFile = new Map<string, ModuleDependency[]>();
  for (const dependency of dependencies) {
    const bucket = depsByFile.get(dependency.file);
    if (bucket !== undefined) {
      bucket.push(dependency);
    } else {
      depsByFile.set(dependency.file, [dependency]);
    }
  }
  const queue = [...resolveCrossPlatformEntries(ctx, productionFiles)];
  const visited = new Set<string>(queue);
  for (let index = 0; index < queue.length; index += 1) {
    const current = queue[index]!;
    for (const dependency of depsByFile.get(current) ?? []) {
      const violation = hostBoundaryViolation(dependency);
      if (violation !== undefined) {
        ctx.report({
          at: dependency.location,
          message: violation,
          basis: [dependency],
        });
        continue;
      }
      if (dependency.status === "inconclusive") {
        ctx.recordGaps(dependency.gaps);
        continue;
      }
      if (dependency.status === "resolved") {
        const next = dependency.targetFile;
        if (productionFiles.has(next) && !visited.has(next)) {
          visited.add(next);
          queue.push(next);
        }
      }
    }
  }
}

/** Find the source module that supplied a Node resolver's import.meta.url. */
async function resolverBase(
  ctx: RuleContext,
  callee: SyntaxRef,
): Promise<string | undefined> {
  const [access] = await ctx.syntaxOf([callee], {
    select: { expression: true },
  });
  if (!access?.expression) return undefined;
  let factory = access.expression;
  const [receiver] = await ctx.syntaxOf([factory], { select: { kind: true } });
  if (receiver?.kind === "Identifier") {
    const [binding] = await ctx.resolveDeclarations([factory], {
      select: { kind: true, syntax: true, location: true },
    });
    if (
      binding?.kind !== "VariableDeclaration" ||
      !binding.syntax ||
      !binding.location
    )
      return undefined;
    const location = binding.location;
    const statements = await ctx.findSyntax({
      kinds: ["VariableStatement"],
      range: { ...location, match: "intersects" },
    });
    // Only a const binding fixes the receiver at its initializer across all control-flow paths.
    if (
      !statements.some((statement) => {
        const prefix = /^(?:export\s+)?const\s+/u.exec(statement.text)?.[0];
        return (
          prefix !== undefined &&
          statement.location.start + Buffer.byteLength(prefix) ===
            location.start
        );
      })
    )
      return undefined;
    const [variable] = await ctx.syntaxOf([binding.syntax], {
      select: { initializer: true },
    });
    if (!variable?.initializer) return undefined;
    factory = variable.initializer;
  }
  const [declaration] = await ctx.resolveDeclarations([factory], {
    select: { name: true, location: true },
  });
  if (
    declaration?.name !== "createRequire" ||
    !declaration.location?.file.endsWith("/@types/node/module.d.ts")
  )
    return undefined;
  const [creation] = await ctx.syntaxOf([factory], {
    select: { arguments: true },
  });
  const base = creation?.arguments[0];
  if (!base) return undefined;
  const [argument] = await ctx.syntaxOf([base], {
    select: { kind: true, text: true, location: true },
  });
  if (
    argument?.kind === "PropertyAccessExpression" &&
    /^import\s*\.\s*meta\s*\.\s*url$/u.test(argument.text ?? "")
  ) {
    return argument.location?.file;
  }
  return undefined;
}

async function checkRequireResolvers(
  ctx: RuleContext,
  directory: string,
  files: string[],
  dependencies: readonly ModuleDependency[],
): Promise<void> {
  // The module query recognizes global require.resolve, but it can miss createRequire() instances.
  const known = new Set(
    dependencies
      .filter((item) => item.kind === "module-resolve")
      .map((item) => `${item.file}:${item.location.start}`),
  );
  const calls = (
    await ctx.findSyntax({
      files,
      kinds: ["CallExpression"],
      calleeNames: ["resolve"],
    })
  ).filter(
    (call) => !known.has(`${call.location.file}:${call.location.start}`),
  );
  const declarations = await ctx.resolveDeclarations(
    calls.map((call) => call.ref),
    {
      select: { name: true, location: true },
    },
  );
  for (const [index, call] of calls.entries()) {
    const declaration = declarations[index];
    if (
      declaration?.name !== "resolve" ||
      !declaration.location?.file.endsWith("/@types/node/module.d.ts")
    )
      continue;
    const argument = call.arguments?.[0];
    const [type] = argument ? await ctx.typeAt([argument]) : [];
    const specifier =
      typeof type?.literalValue === "string" ? type.literalValue : null;
    let target: string | null = null;
    const basis: DiagnosticBasis[] = [declaration];
    if (
      specifier !== null &&
      /^\.{1,2}\//u.test(specifier) &&
      call.arguments?.length === 1 &&
      call.expression
    ) {
      const base = await resolverBase(ctx, call.expression);
      if (base !== undefined) {
        try {
          // Verule CLI source locations are relative to its working directory.
          const resolved = createRequire(path.resolve(base)).resolve(specifier);
          target = path
            .relative(process.cwd(), resolved)
            .split(path.sep)
            .join("/");
          basis.push({
            kind: "source",
            at: call.location,
            message: `Node resolved ${specifier} from ${base} to ${target}.`,
          });
        } catch {
          // Missing targets stay visible as unresolved-module gaps below.
        }
      }
    }
    const message = boundaryViolation(
      directory,
      call.location.file,
      null,
      target,
      specifier,
    );
    if (message) {
      ctx.report({ at: call.location, message, basis });
    } else if (target === null) {
      ctx.recordGaps([
        {
          at: call.location,
          kind:
            specifier === null
              ? "dynamic-module-specifier"
              : "unresolved-module",
          message:
            "The module target of this Node require resolver is unavailable to the compiler dependency query.",
        },
      ]);
    }
  }
}

export const coreBoundaries = defineRule({
  id: "core-boundaries",
  description:
    "Enforce core layer direction and keep test and adapter packages out of production dependencies.",
  async run(ctx) {
    const directory = path.posix.dirname(ctx.project.configFile);
    const files = ctx.project.sourceFiles.filter((file) =>
      isProduction(file, directory),
    );
    if (files.length === 0) return;
    const dependencies = await ctx.moduleDependencies({ files });
    for (const dependency of dependencies) {
      const target =
        dependency.status === "resolved" ? dependency.targetFile : null;
      const message = boundaryViolation(
        directory,
        dependency.file,
        dependency.status === "inconclusive" ? null : dependency.packageName,
        target,
        dependency.specifier,
      );
      if (message)
        ctx.report({ at: dependency.location, message, basis: [dependency] });
    }
    await checkRequireResolvers(ctx, directory, files, dependencies);
    if (webPackageDirectories.has(directory)) {
      for (const dependency of dependencies) {
        const violation = hostBoundaryViolation(dependency);
        if (violation !== undefined) {
          ctx.report({
            at: dependency.location,
            message: violation,
            basis: [dependency],
          });
        } else if (dependency.status === "inconclusive") {
          ctx.recordGaps(dependency.gaps);
        }
      }
    } else if (directory === pptxdkDirectory) {
      const configBase = path.posix.basename(ctx.project.configFile);
      if (
        configBase === "tsconfig.json" ||
        configBase === "tsconfig.node.json"
      ) {
        checkPptxdkCrossPlatformBoundaries(ctx, files, dependencies);
      }
    }
  },
});
