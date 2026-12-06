import { existsSync, readdirSync, type Dirent } from "node:fs";
import path from "node:path";

import type { DiagnosticLocation, RuleContext } from "@boringparts/verule";

/** A module allowed to bypass one test architecture rule, with the reason it is needed. */
export type VerificationExemption = {
  readonly file: string;
  readonly reason: string;
};

/** The only legitimate reasons a test module may bypass the public-seam rule. */
export const testSeamExemptionCategories = [
  "binary-codec",
  "algorithmic-kernel",
  "foreign-os-adapter",
  "tooling-rule",
] as const;

export type TestSeamExemptionCategory =
  (typeof testSeamExemptionCategories)[number];

/** A seam exemption that must also state which deep-module category it belongs to. */
export type TestSeamExemption = VerificationExemption & {
  readonly category: TestSeamExemptionCategory;
};

const rootConfigFile = "tsconfig.json";
const workspaceGroups = ["packages", "examples"] as const;
const testSeamCategorySet: ReadonlySet<string> = new Set(
  testSeamExemptionCategories,
);

/**
 * Test files include every tracked file under a `test` directory, every `.test.ts(x)` file, the
 * packaged-consumer acceptance scripts, the README snippet check, and the on-demand acceptance
 * artifact exporter.
 */
export function isVerificationFile(file: string): boolean {
  const normalized = file.split(path.sep).join("/");
  return (
    normalized.split("/").includes("test") ||
    /\.test\.tsx?$/u.test(normalized) ||
    normalized.startsWith("packages/pptxdk/scripts/consumer/") ||
    normalized === "packages/pptxdk/scripts/check-consumer.ts" ||
    normalized === "packages/pptxdk/scripts/check-external-corpus.ts" ||
    normalized === "packages/pptxdk/scripts/check-readme.ts" ||
    normalized === "packages/pptxdk/scripts/export-acceptance-artifacts.ts" ||
    normalized === "packages/pptxdk/scripts/static-http-server.ts" ||
    normalized === "packages/pptxdk/scripts/sweep-generative.ts"
  );
}

function directoryEntries(directory: string): readonly Dirent[] {
  try {
    return readdirSync(directory, { withFileTypes: true });
  } catch {
    // A fixture without this workspace group simply owns no packages in that group.
    return [];
  }
}

/**
 * Workspace package directories discovered from the filesystem. Reading the actual tree instead
 * of hardcoding package names keeps the global exemption check honest when packages are added,
 * renamed, or removed.
 */
export function workspacePackageDirectories(): readonly string[] {
  const directories: string[] = [];
  for (const group of workspaceGroups) {
    for (const entry of directoryEntries(group)) {
      if (!entry.isDirectory()) continue;
      const directory = `${group}/${entry.name}`;
      if (existsSync(`${directory}/package.json`)) directories.push(directory);
    }
  }
  return directories.toSorted();
}

/** Package directory owned by a tsconfig project; the root project owns only root test files. */
export function projectDirectory(configFile: string): string {
  const normalized = configFile.split(path.sep).join("/");
  const segments = normalized.split("/");
  if (segments[0] === "packages" || segments[0] === "examples") {
    return segments.slice(0, 2).join("/");
  }
  return ".";
}

/** Exemptions that belong to the same package as the current project. */
export function exemptionsForProject<Exemption extends VerificationExemption>(
  configFile: string,
  exemptions: readonly Exemption[],
): readonly Exemption[] {
  const directory = projectDirectory(configFile);
  const prefix = directory === "." ? "test/" : `${directory}/`;
  return exemptions.filter((exemption) => exemption.file.startsWith(prefix));
}

export function exemptionLocation(file: string): DiagnosticLocation {
  return {
    file,
    line: 1,
    column: 1,
    endLine: 1,
    endColumn: 1,
    start: 0,
    end: 0,
  };
}

/**
 * Fails when an exemption points at a missing or out-of-scope module, or omits its reason.
 * Stale entries must be removed instead of lingering as misleading exceptions.
 */
function reportExemptionFileProblems(
  ctx: RuleContext,
  exemption: VerificationExemption,
): void {
  const at = exemptionLocation(exemption.file);
  if (!existsSync(exemption.file)) {
    ctx.report({
      at,
      message: `Exemption ${JSON.stringify(exemption.file)} no longer exists; remove the stale entry.`,
    });
  } else if (!isVerificationFile(exemption.file)) {
    ctx.report({
      at,
      message: `Exemption ${JSON.stringify(exemption.file)} is no longer a test-scope module; remove the stale entry.`,
    });
  }
  if (exemption.reason.trim() === "") {
    ctx.report({
      at,
      message: `Exemption ${JSON.stringify(exemption.file)} must state a reason.`,
    });
  }
}

/** Rejects a missing, unknown, or blank seam category. */
export function testSeamCategoryProblem(
  exemption: VerificationExemption & { readonly category?: string },
): string | undefined {
  if (
    exemption.category === undefined ||
    !testSeamCategorySet.has(exemption.category)
  ) {
    return `Exemption ${JSON.stringify(exemption.file)} must declare a valid seam category (${testSeamExemptionCategories.join(", ")}).`;
  }
  return undefined;
}

function reportCategoryProblem<Exemption extends VerificationExemption>(
  ctx: RuleContext,
  exemption: Exemption,
  categoryProblem: ((exemption: Exemption) => string | undefined) | undefined,
): void {
  const problem = categoryProblem?.(exemption);
  if (problem !== undefined) {
    ctx.report({ at: exemptionLocation(exemption.file), message: problem });
  }
}

/**
 * Validates every entry once when the root project runs, including entries that no subpackage
 * project can see. Without a root project (unit-test fixtures), each package checks its own
 * entries before any no-test-file early return.
 */
export function reportExemptionTableProblems<
  Exemption extends VerificationExemption,
>(
  ctx: RuleContext,
  exemptions: readonly Exemption[],
  categoryProblem?: (exemption: Exemption) => string | undefined,
): void {
  const configFile = ctx.project.configFile.split(path.sep).join("/");
  if (configFile === rootConfigFile) {
    const ownerPrefixes = [
      "test/",
      ...workspacePackageDirectories().map((directory) => `${directory}/`),
    ];
    const seen = new Set<string>();
    for (const exemption of exemptions) {
      const at = exemptionLocation(exemption.file);
      if (!ownerPrefixes.some((prefix) => exemption.file.startsWith(prefix))) {
        ctx.report({
          at,
          message: `Exemption ${JSON.stringify(exemption.file)} does not belong to the root test directory or any workspace package.`,
        });
      }
      if (seen.has(exemption.file)) {
        ctx.report({
          at,
          message: `Duplicate exemption for ${JSON.stringify(exemption.file)}.`,
        });
      }
      seen.add(exemption.file);
      reportExemptionFileProblems(ctx, exemption);
      reportCategoryProblem(ctx, exemption, categoryProblem);
    }
    return;
  }
  // A root project exists in the real repository and owned the global check above.
  if (existsSync(rootConfigFile)) return;
  if (projectDirectory(ctx.project.configFile) === ".") return;
  for (const exemption of exemptionsForProject(
    ctx.project.configFile,
    exemptions,
  )) {
    reportExemptionFileProblems(ctx, exemption);
    reportCategoryProblem(ctx, exemption, categoryProblem);
  }
}
