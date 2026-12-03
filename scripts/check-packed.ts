import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { setTimeout as delay } from "node:timers/promises";

import { z } from "zod";

const packageName = "@officedk/pptxdk";
const latest = packageName + "@latest";
const planSchema = z.object({
  plan: z.array(
    z.array(
      z.object({
        name: z.string(),
        version: z.string(),
        kind: z.string(),
        tarball: z.object({ path: z.string() }).optional(),
      }),
    ),
  ),
});
const metadataSchema = z.object({
  version: z.string(),
  dist: z.object({
    integrity: z.string(),
    attestations: z.object({
      url: z.url(),
      provenance: z.object({
        predicateType: z.literal("https://slsa.dev/provenance/v1"),
      }),
    }),
  }),
});

/** Wait for npm's packument and attestation endpoints to expose the same release. */
export async function verifyRegistry(
  version: string,
  tarball?: string,
  { timeoutMs, intervalMs } = { timeoutMs: 5 * 60_000, intervalMs: 5_000 },
) {
  const deadline = performance.now() + timeoutMs;
  async function poll<T>(
    stage: string,
    read: (requestTimeout: number) => T | Promise<T>,
  ): Promise<T> {
    let lastError: unknown;
    let remaining = Math.ceil(deadline - performance.now());
    while (remaining > 0) {
      try {
        return await read(Math.min(30_000, remaining));
      } catch (error) {
        lastError = error;
      }
      remaining = Math.ceil(deadline - performance.now());
      if (remaining > 0) await delay(Math.min(intervalMs, remaining));
      remaining = Math.ceil(deadline - performance.now());
    }
    throw new Error(
      `Timed out waiting for npm ${stage} for ${packageName}@${version} after ${timeoutMs}ms`,
      { cause: lastError },
    );
  }

  const spec = tarball ? latest : packageName + "@" + version;
  const info = await poll("metadata", (timeout) => {
    const metadata = execFileSync(
      "npm",
      [
        "view",
        spec,
        "version",
        "dist",
        "--json",
        "--prefer-online",
        "--registry=https://registry.npmjs.org",
      ],
      { encoding: "utf8", timeout, killSignal: "SIGKILL" },
    );
    const result = metadataSchema.parse(JSON.parse(metadata));
    assert.equal(
      result.version,
      version,
      `Expected ${spec} to resolve to ${version}, got ${result.version}`,
    );
    return result;
  });
  const integrity = info.dist.integrity;
  assert.match(integrity, /^sha512-[A-Za-z0-9+/]+={0,2}$/u);
  const hash = Buffer.from(integrity.slice("sha512-".length), "base64");
  if (tarball) {
    assert.deepEqual(
      createHash("sha512")
        .update(await readFile(tarball))
        .digest(),
      hash,
      "Release tarball SHA-512 digest differs from npm dist.integrity",
    );
  }

  const type = info.dist.attestations.provenance.predicateType;
  const provenance = await poll("provenance", async (timeout) => {
    const response = await fetch(info.dist.attestations.url, {
      signal: AbortSignal.timeout(timeout),
    });
    assert(
      response.ok,
      "Unable to retrieve npm release attestations: " + response.status,
    );
    const { attestations } = z
      .object({
        attestations: z.array(
          z.object({
            predicateType: z.string(),
            bundle: z.object({
              dsseEnvelope: z.object({ payload: z.string() }),
            }),
          }),
        ),
      })
      .parse(await response.json());
    const provenance = attestations.find(
      ({ predicateType }) => predicateType === type,
    );
    assert(provenance, "Missing SLSA provenance bundle");
    return provenance;
  });
  const payload: unknown = JSON.parse(
    Buffer.from(provenance.bundle.dsseEnvelope.payload, "base64").toString(
      "utf8",
    ),
  );
  assert.partialDeepStrictEqual(
    payload,
    { subject: [{ digest: { sha512: hash.toString("hex") } }] },
    "SLSA provenance subject SHA-512 digest differs from npm dist.integrity",
  );
  const tag = packageName + "@" + version;
  const api = "https://api.github.com/repos/officedk/pptxdk";
  const encodedTag = encodeURIComponent(tag);
  const [release, tagged] = await Promise.all([
    fetch(api + "/releases/tags/" + encodedTag, {
      signal: AbortSignal.timeout(30_000),
    }),
    fetch(api + "/commits/" + encodedTag, {
      signal: AbortSignal.timeout(30_000),
    }),
  ]);
  assert(
    release.ok && tagged.ok,
    "Verify or restore the GitHub Release and tag " +
      tag +
      " at the commit recorded in npm provenance (GitHub returned " +
      release.status +
      "/" +
      tagged.status +
      ")",
  );
  assert.partialDeepStrictEqual(await release.json(), {
    tag_name: tag,
    draft: false,
  });
  const { sha: commit } = z
    .object({ sha: z.string().regex(/^[a-f0-9]{40}$/) })
    .parse(await tagged.json());
  if (tarball) {
    assert.equal(
      commit,
      execFileSync("git", ["rev-parse", "HEAD"], { encoding: "utf8" }).trim(),
    );
  }
  assert.partialDeepStrictEqual(payload, {
    predicateType: type,
    predicate: {
      buildDefinition: {
        externalParameters: {
          workflow: {
            repository: "https://github.com/officedk/pptxdk",
            ref: "refs/heads/main",
            path: ".github/workflows/release.yml",
          },
        },
        resolvedDependencies: [{ digest: { gitCommit: commit } }],
      },
    },
  });
  return integrity;
}

function checkConsumer(spec: string, registryIntegrity?: string): void {
  execFileSync(
    "pnpm",
    [
      "--filter",
      packageName,
      "exec",
      "node",
      "--conditions=source",
      "scripts/check-consumer.ts",
      spec,
      ...(registryIntegrity ? [registryIntegrity] : []),
    ],
    { stdio: "inherit" },
  );
}

type ReadmeSnippets = {
  readonly reactSource: string;
  readonly vanillaSource: string;
  readonly crossRuntimeScript: string;
  readonly workflow: string;
  readonly apiScript: string;
};

function extractReadmeSnippets(
  markdown: string,
  label: string,
): ReadmeSnippets {
  const byLang = new Map<string, string[]>();
  let currentLang: string | undefined;
  let lines: string[] = [];
  for (const line of markdown.split(/\r?\n/u)) {
    if (currentLang === undefined) {
      const open = /^```(\S+)\s*$/u.exec(line);
      if (open?.[1]) {
        currentLang = open[1];
        lines = [];
      }
    } else if (line === "```") {
      const group = byLang.get(currentLang) ?? [];
      group.push(`${lines.join("\n")}\n`);
      byLang.set(currentLang, group);
      currentLang = undefined;
    } else {
      lines.push(line);
    }
  }
  assert.equal(currentLang, undefined, `Unclosed code fence in ${label}`);
  const tsx = byLang.get("tsx") ?? [];
  const sh = byLang.get("sh") ?? [];
  const ts = byLang.get("ts") ?? [];
  const [reactSource] = tsx;
  const [workflow] = sh;
  const [vanillaSource, apiScript, crossRuntimeScript] = ts;
  assert(
    tsx.length === 1 && reactSource !== undefined,
    `Expected 1 tsx block in ${label}`,
  );
  assert(
    sh.length === 1 && workflow !== undefined,
    `Expected 1 sh block in ${label}`,
  );
  assert(
    ts.length === 3 &&
      vanillaSource !== undefined &&
      crossRuntimeScript !== undefined &&
      apiScript !== undefined,
    `Expected 3 ts blocks in ${label}`,
  );
  return {
    reactSource,
    vanillaSource,
    crossRuntimeScript,
    workflow,
    apiScript,
  };
}

// pnpm pack ignores symlinks, and package.json repository.directory resolves relative
// links under packages/pptxdk/ on npm, so the package maintains a standalone README.md
// with absolute repository URLs while keeping identical code examples across all three.
async function checkTarball(tarball: string): Promise<void> {
  const [enReadme, zhReadme] = await Promise.all([
    readFile("README.md", "utf8"),
    readFile("README_ZH_CN.md", "utf8"),
  ]);
  const packedReadme = execFileSync(
    "tar",
    ["-xOf", tarball, "package/README.md"],
    {
      encoding: "utf8",
    },
  );
  const snippets = extractReadmeSnippets(enReadme, "README.md");
  assert.deepEqual(
    extractReadmeSnippets(zhReadme, "README_ZH_CN.md"),
    snippets,
    "Code blocks in README_ZH_CN.md must match README.md",
  );
  assert.deepEqual(
    extractReadmeSnippets(packedReadme, "package/README.md"),
    snippets,
    "Code blocks in packed package/README.md must match README.md",
  );

  execFileSync(
    "pnpm",
    [
      "--filter",
      packageName,
      "exec",
      "node",
      "--conditions=source",
      "scripts/check-readme.ts",
      tarball,
    ],
    {
      input: JSON.stringify(snippets),
      stdio: ["pipe", "inherit", "inherit"],
    },
  );
  checkConsumer(tarball);
}

async function main(): Promise<void> {
  const packed = process.env.PPTXDK_RELEASE_PACK_DIR;
  const published = process.argv[2] === "--published";
  if (published && !packed) throw new Error("Missing release pack directory");
  if (packed) {
    const dir = resolve(packed);
    if (!published) {
      execFileSync("pnpm", ["exec", "changeset", "pack", "--out-dir", dir], {
        stdio: "inherit",
      });
    }
    const manifest = await readFile(join(dir, "publish-plan.json"), "utf8");
    const releases = planSchema
      .parse(JSON.parse(manifest))
      .plan.flat()
      .filter(({ kind }) => kind === "publish");
    if (releases.length) {
      assert.equal(releases.length, 1, "Expected a single public npm package");
      const [release] = releases;
      assert(release?.tarball);
      assert.equal(release.name, packageName);
      const tarball = join(dir, release.tarball.path);
      if (published) {
        const integrity = await verifyRegistry(release.version, tarball);
        checkConsumer(latest, integrity);
      } else {
        await checkTarball(tarball);
      }
      return;
    }
    if (published) {
      // A retry after npm accepted the version may still be missing the GitHub release.
      const workspace = execFileSync(
        "pnpm",
        ["--filter", packageName, "list", "--depth=-1", "--json"],
        { encoding: "utf8" },
      );
      const [sdk] = z
        .tuple([
          z.object({ name: z.literal(packageName), version: z.string() }),
        ])
        .parse(JSON.parse(workspace));
      const integrity = await verifyRegistry(sdk.version);
      checkConsumer(packageName + "@" + sdk.version, integrity);
      return;
    }
  }
  // PRs still need a consumer check when their version already exists on npm.
  const temporary = await mkdtemp(join(tmpdir(), "pptxdk-pack-"));
  try {
    const tarball = join(temporary, "sdk.tgz");
    execFileSync(
      "pnpm",
      ["--filter", packageName, "pack", "--out", tarball, "--silent"],
      { stdio: "inherit" },
    );
    await checkTarball(tarball);
  } finally {
    await rm(temporary, { recursive: true, force: true });
  }
}

if (import.meta.main) await main();
