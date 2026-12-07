import { existsSync } from "node:fs";
import path from "node:path";

import {
  defineRule,
  type ModuleDependency,
  type RuleContext,
} from "@boringparts/verule";

import {
  isVerificationFile,
  reportExemptionTableProblems,
  testSeamCategoryProblem,
  workspacePackageDirectories,
  type TestSeamExemption,
} from "./verification-files.ts";

type ExportEntry = {
  readonly key: string;
  readonly source: string;
};

type WorkspacePackage = {
  readonly name: string;
  readonly directory: string;
  readonly private: boolean;
  readonly exports: readonly ExportEntry[];
};

type PackageTarget = {
  readonly pkg: WorkspacePackage;
  readonly target: string;
};

const publishedPackageName = "@officedk/pptxdk";
const validationPackageName = "@pptxdk/validation";

function readPackages(ctx: RuleContext): readonly WorkspacePackage[] {
  const packages: WorkspacePackage[] = [];
  for (const directory of workspacePackageDirectories()) {
    let manifest: {
      name?: string;
      private?: boolean;
      exports?: Record<string, string | { source?: string }>;
    };
    try {
      manifest = JSON.parse(
        ctx.readAdditionalInput(`${directory}/package.json`),
      ) as typeof manifest;
    } catch {
      continue;
    }
    if (manifest.name === undefined) continue;
    const entries: ExportEntry[] = [];
    for (const [key, value] of Object.entries(manifest.exports ?? {})) {
      const source = typeof value === "string" ? value : value.source;
      if (source !== undefined) entries.push({ key, source });
    }
    packages.push({
      name: manifest.name,
      directory,
      private: manifest.private === true,
      exports: entries,
    });
  }
  return packages;
}

function packageNameOf(specifier: string): string {
  const segments = specifier.split("/");
  return specifier.startsWith("@")
    ? segments.slice(0, 2).join("/")
    : segments[0]!;
}

function subpathOf(specifier: string): string {
  const name = packageNameOf(specifier);
  const rest = specifier.slice(name.length);
  return rest === "" ? "." : "." + rest;
}

function wildcardCapture(pattern: string, value: string): string | undefined {
  const star = pattern.indexOf("*");
  if (star === -1) return pattern === value ? "" : undefined;
  const prefix = pattern.slice(0, star);
  const suffix = pattern.slice(star + 1);
  if (!value.startsWith(prefix) || !value.endsWith(suffix)) return undefined;
  const middle = value.slice(prefix.length, value.length - suffix.length);
  return middle === "" ? undefined : middle;
}

function withoutDotSlash(value: string): string {
  return value.startsWith("./") ? value.slice(2) : value;
}

/** Whether the resolved package-relative target is reachable through one export entry. */
function matchesExport(
  entry: ExportEntry,
  subpath: string,
  target: string,
): boolean {
  const capture = wildcardCapture(entry.key, subpath);
  if (capture === undefined) return false;
  const source = withoutDotSlash(entry.source);
  const expanded = capture === "" ? source : source.replace("*", capture);
  return withoutDotSlash(target) === expanded;
}

function packageContaining(
  file: string,
  packages: readonly WorkspacePackage[],
): PackageTarget | undefined {
  const normalized = file.split(path.sep).join("/");
  for (const pkg of packages) {
    const prefix = pkg.directory + "/";
    if (normalized.startsWith(prefix)) {
      return { pkg, target: normalized.slice(prefix.length) };
    }
  }
  return undefined;
}

/**
 * Resolved target when the compiler found the file, or a reconstructed path when a dangling
 * relative import has no module on disk. The fallback keeps missing private targets visible.
 */
function dependencyTarget(
  dependency: ModuleDependency,
  packages: readonly WorkspacePackage[],
): PackageTarget | undefined {
  if (dependency.status === "resolved" && dependency.targetFile !== null) {
    return packageContaining(dependency.targetFile, packages);
  }
  const specifier = dependency.specifier;
  if (specifier === null || !/^\.\.?\//u.test(specifier)) return undefined;
  return packageContaining(
    path.posix.normalize(
      path.posix.join(path.posix.dirname(dependency.file), specifier),
    ),
    packages,
  );
}

function classifyDependency(
  dependency: ModuleDependency,
  packages: readonly WorkspacePackage[],
): string | undefined {
  const specifier = dependency.specifier;
  if (specifier === null) return undefined;
  if (specifier.startsWith("#")) {
    return `Test import ${JSON.stringify(specifier)} uses a package-internal imports mapping instead of a public export.`;
  }
  const resolved = dependencyTarget(dependency, packages);
  if (specifier.startsWith("./") || specifier.startsWith("../")) {
    if (resolved === undefined) return undefined;
    const source = packageContaining(dependency.file, packages);
    if (source === undefined || source.pkg !== resolved.pkg) {
      return `Relative test import crosses into ${resolved.pkg.name}/${resolved.target}; import a published package export instead.`;
    }
    const targetFile = `${resolved.pkg.directory}/${resolved.target}`;
    if (isVerificationFile(targetFile)) return undefined;
    if (
      resolved.pkg.directory.startsWith("examples/") &&
      resolved.target.startsWith("src/")
    ) {
      return undefined;
    }
    return `Relative test import reaches ${resolved.pkg.name}/${resolved.target}; import a published package export instead.`;
  }
  const packageName = packageNameOf(specifier);
  const pkg = packages.find((candidate) => candidate.name === packageName);
  if (pkg === undefined) return undefined;
  if (pkg.private && pkg.name !== validationPackageName) {
    return `Test import ${JSON.stringify(specifier)} targets private workspace package ${packageName}; import a published ${publishedPackageName} subpath instead.`;
  }
  const subpath = subpathOf(specifier);
  const entry = pkg.exports.find(
    (candidate) => wildcardCapture(candidate.key, subpath) !== undefined,
  );
  if (entry === undefined) {
    return `Test import ${JSON.stringify(specifier)} is not declared in ${packageName} exports.`;
  }
  if (resolved !== undefined && resolved.pkg === pkg) {
    if (!matchesExport(entry, subpath, resolved.target)) {
      return `Test import ${JSON.stringify(specifier)} resolves to internal ${packageName}/${resolved.target}.`;
    }
  } else {
    const capture = wildcardCapture(entry.key, subpath)!;
    const source = withoutDotSlash(entry.source);
    const expanded = capture === "" ? source : source.replace("*", capture);
    if (!existsSync(path.join(pkg.directory, expanded))) {
      return `Test import ${JSON.stringify(specifier)} does not resolve to an exported ${packageName} entry.`;
    }
  }
  return undefined;
}

export function createTestSeamRule(
  exemptions: readonly TestSeamExemption[] = [],
) {
  return defineRule({
    id: "test-seam",
    description:
      "Restrict test imports to published workspace exports; private packages and internal module paths are closed.",
    async run(ctx) {
      const files = ctx.project.sourceFiles.filter(isVerificationFile);
      reportExemptionTableProblems(ctx, exemptions, testSeamCategoryProblem);
      if (!files.length) return;
      const exempted = new Set(exemptions.map((exemption) => exemption.file));
      const packages = readPackages(ctx);
      const dependencies = await ctx.moduleDependencies({ files });
      for (const dependency of dependencies) {
        if (exempted.has(dependency.file)) continue;
        const message = classifyDependency(dependency, packages);
        if (message !== undefined) {
          ctx.report({
            at: dependency.specifierLocation ?? dependency.location,
            message,
            basis: [dependency],
          });
        } else if (
          dependency.status === "inconclusive" &&
          dependency.kind === "dynamic-import" &&
          dependency.specifier === null
        ) {
          ctx.report({
            at: dependency.specifierLocation ?? dependency.location,
            message:
              "Verification import uses a dynamic import() whose specifier is not a string literal; the public export check cannot verify it. Pass a literal specifier instead.",
            basis: [dependency],
          });
          ctx.recordGaps(dependency.gaps);
        } else if (dependency.status === "inconclusive") {
          ctx.recordGaps(dependency.gaps);
        }
      }
    },
  });
}
