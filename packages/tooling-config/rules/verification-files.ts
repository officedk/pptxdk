import { existsSync } from "node:fs";
import path from "node:path";

import type { DiagnosticLocation, RuleContext } from "@boringparts/verule";

/** A module allowed to bypass one test architecture rule, with the reason it is needed. */
export type VerificationExemption = {
  readonly file: string;
  readonly reason: string;
};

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
    normalized === "packages/pptxdk/scripts/check-readme.ts" ||
    normalized === "packages/pptxdk/scripts/export-acceptance-artifacts.ts" ||
    normalized === "packages/pptxdk/scripts/sweep-generative.ts"
  );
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
 * Fails when a scoped exemption points at a missing or out-of-scope module, or omits its reason.
 * Stale entries must be removed instead of lingering as misleading exceptions.
 */
export function reportExemptionProblems(
  ctx: RuleContext,
  exemptions: readonly VerificationExemption[],
): void {
  for (const exemption of exemptions) {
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
}
