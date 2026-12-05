import { existsSync } from "node:fs";
import path from "node:path";

import {
  defineRule,
  type ModuleDependency,
  type RuleContext,
} from "@boringparts/verule";

import {
  exemptionsForProject,
  isVerificationFile,
  reportExemptionProblems,
  type VerificationExemption,
} from "./verification-files.ts";

type ExportEntry = {
  readonly key: string;
  readonly source: string;
};

type WorkspacePackage = {
  readonly name: string;
  readonly directory: string;
  readonly exports: readonly ExportEntry[];
};

const workspaceManifests = [
  "packages/core/package.json",
  "packages/pptxdk/package.json",
  "packages/preview/package.json",
  "packages/react/package.json",
  "packages/tooling-config/package.json",
  "packages/validation/package.json",
  "examples/aether-link/package.json",
  "examples/deepseek-systems/package.json",
] as const;

function readPackages(ctx: RuleContext): readonly WorkspacePackage[] {
  const packages: WorkspacePackage[] = [];
  for (const manifestPath of workspaceManifests) {
    let manifest: {
      name?: string;
      exports?: Record<string, string | { source?: string }>;
    };
    try {
      manifest = JSON.parse(
        ctx.readAdditionalInput(manifestPath),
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
      directory: path.posix.dirname(manifestPath),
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

function packageLocation(
  dependency: ModuleDependency,
  packages: readonly WorkspacePackage[],
): { readonly pkg: WorkspacePackage; readonly target: string } | undefined {
  if (dependency.status !== "resolved" || dependency.targetFile === null) {
    return undefined;
  }
  for (const pkg of packages) {
    const prefix = pkg.directory + "/";
    if (dependency.targetFile.startsWith(prefix)) {
      return { pkg, target: dependency.targetFile.slice(prefix.length) };
    }
  }
  return undefined;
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
  const resolved = packageLocation(dependency, packages);
  if (specifier.startsWith("./") || specifier.startsWith("../")) {
    if (resolved?.target.startsWith("src/")) {
      return `Relative test import reaches ${resolved.pkg.name}/${resolved.target}; import a public package export instead.`;
    }
    return undefined;
  }
  const packageName = packageNameOf(specifier);
  const pkg = packages.find((candidate) => candidate.name === packageName);
  if (pkg === undefined) return undefined;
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
  exemptions: readonly VerificationExemption[] = [],
) {
  return defineRule({
    id: "test-seam",
    description:
      "Restrict test imports to the public exports declared by each workspace package.",
    async run(ctx) {
      const files = ctx.project.sourceFiles.filter(isVerificationFile);
      if (!files.length) return;
      const scoped = exemptionsForProject(ctx.project.configFile, exemptions);
      reportExemptionProblems(ctx, scoped);
      const exempted = new Set(scoped.map((exemption) => exemption.file));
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
        } else if (dependency.status === "inconclusive") {
          ctx.recordGaps(dependency.gaps);
        }
      }
    },
  });
}
