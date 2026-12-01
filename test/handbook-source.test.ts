import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { expect, it } from "vitest";

import { resolveHandbookSource } from "../scripts/handbook-source.ts";

it("selects the release or a documentation-only revision based on that release", () => {
  const directory = mkdtempSync(join(tmpdir(), "pptxdk-handbook-source-"));
  const git = (...args: string[]) =>
    execFileSync("git", ["-C", directory, ...args], {
      encoding: "utf8",
    }).trim();

  try {
    git("init", "--quiet");
    git("config", "user.email", "test@example.com");
    git("config", "user.name", "Test");
    const handbook = "packages/pptxdk/handbook/pages";
    mkdirSync(join(directory, handbook), { recursive: true });
    writeFileSync(join(directory, handbook, "index.en.md"), "# Handbook\n");
    git("add", ".");
    git("commit", "--quiet", "-m", "Release");
    const published = git("rev-parse", "HEAD");

    expect(resolveHandbookSource(directory, published)).toBe(published);

    writeFileSync(
      join(directory, handbook, "index.en.md"),
      "# Updated handbook\n",
    );
    git("add", ".");
    git("commit", "--quiet", "-m", "Correct the handbook");
    const revision = git("rev-parse", "HEAD");
    expect(resolveHandbookSource(directory, published, revision)).toBe(
      revision,
    );

    writeFileSync(join(directory, "package.json"), "{}");
    git("add", ".");
    git("commit", "--quiet", "-m", "Change package configuration");
    expect(() =>
      resolveHandbookSource(directory, published, git("rev-parse", "HEAD")),
    ).toThrow(/package\.json/);
    expect(() => resolveHandbookSource(directory, revision, published)).toThrow(
      /descend/,
    );
  } finally {
    rmSync(directory, { recursive: true, force: true });
  }
});
