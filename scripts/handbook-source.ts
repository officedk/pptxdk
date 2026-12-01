import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";

const sha = /^[a-f0-9]{40}$/u;
const handbookContent = /^packages\/pptxdk\/handbook\/(?:pages|public)\//u;
const mechanismArticle = /^packages\/core\/src\/capabilities\/.+\.en\.md$/u;

/** Resolves an immutable handbook source, preserving the SDK tree of the verified release. */
export function resolveHandbookSource(
  cwd: string,
  releaseCommit: string,
  revision = releaseCommit,
): string {
  assert.match(releaseCommit, sha, "Expected a verified release commit SHA");
  assert.match(revision, sha, "Expected a handbook revision commit SHA");
  const git = (...args: string[]) =>
    execFileSync("git", args, { cwd, encoding: "utf8" });
  assert.equal(
    git("rev-parse", "--verify", revision + "^{commit}").trim(),
    revision,
  );
  assert.equal(
    git("merge-base", releaseCommit, revision).trim(),
    releaseCommit,
    "Handbook revision must descend from the verified release",
  );

  const changes = git(
    "diff",
    "--raw",
    "--no-abbrev",
    "--no-renames",
    "-z",
    releaseCommit,
    revision,
  ).split("\0");
  for (let index = 0; index + 1 < changes.length; index += 2) {
    const header = changes[index]!;
    const path = changes[index + 1]!;
    const mode = header.split(" ")[1];
    assert(
      (handbookContent.test(path) || mechanismArticle.test(path)) &&
        (mode === "100644" || mode === "000000"),
      "Handbook revision may only change documentation and its assets: " + path,
    );
  }
  return revision;
}
