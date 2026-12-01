import path from "node:path";

import {
  defineRule,
  type ModuleDependency,
  type RuleContext,
} from "@boringparts/verule";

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

function packageViolation(
  directory: string,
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
    file.startsWith(`${directory}/src/`) &&
    !(directory === "packages/core" && /\/(?:fixtures|test)\//u.test(file))
  );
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
    const message = packageViolation(directory, null, null, specifier);
    if (message) {
      ctx.report({ at: call.location, message, basis: [declaration] });
    } else {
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
      let message = packageViolation(
        directory,
        dependency.status === "inconclusive" ? null : dependency.packageName,
        target,
        dependency.specifier,
      );
      if (directory === "packages/core" && target?.startsWith(coreSource)) {
        const sourceLayer = coreLayer(dependency.file);
        const targetLayer = coreLayer(target);
        if (!allowsLayer(sourceLayer, targetLayer)) {
          message = `The ${sourceLayer} layer cannot depend on the ${targetLayer} layer (${target}).`;
        }
      }
      if (message)
        ctx.report({ at: dependency.location, message, basis: [dependency] });
    }
    await checkRequireResolvers(ctx, directory, files, dependencies);
  },
});
