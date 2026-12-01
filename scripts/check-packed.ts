import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { appendFile, mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";

import { z } from "zod";

import { resolveHandbookSource } from "./handbook-source.ts";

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

async function verifyRegistry(version: string, tarball?: string) {
  const metadata = execFileSync(
    "npm",
    [
      "view",
      tarball ? latest : packageName + "@" + version,
      "version",
      "dist",
      "--json",
      "--prefer-online",
      "--registry=https://registry.npmjs.org",
    ],
    { encoding: "utf8" },
  );
  const info = metadataSchema.parse(JSON.parse(metadata));
  assert.equal(info.version, version);
  const integrity = info.dist.integrity;
  assert.match(integrity, /^sha512-[A-Za-z0-9+/]+={0,2}$/u);
  const hash = Buffer.from(integrity.slice("sha512-".length), "base64");
  if (tarball) {
    assert.deepEqual(
      createHash("sha512")
        .update(await readFile(tarball))
        .digest(),
      hash,
    );
  }

  const response = await fetch(info.dist.attestations.url, {
    signal: AbortSignal.timeout(30_000),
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
          bundle: z.object({ dsseEnvelope: z.object({ payload: z.string() }) }),
        }),
      ),
    })
    .parse(await response.json());
  const type = info.dist.attestations.provenance.predicateType;
  const provenance = attestations.find(
    ({ predicateType }) => predicateType === type,
  );
  assert(provenance, "Missing SLSA provenance bundle");
  const payload: unknown = JSON.parse(
    Buffer.from(provenance.bundle.dsseEnvelope.payload, "base64").toString(
      "utf8",
    ),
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
    subject: [{ digest: { sha512: hash.toString("hex") } }],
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
  return { version, tag, commit, integrity };
}

async function writeReleaseOutputs(
  release: { version: string; tag: string; commit: string; integrity: string },
  sourceCommit = release.commit,
): Promise<void> {
  const { version, tag, commit, integrity } = release;
  process.stdout.write(
    `Verified ${tag} at ${commit}, source ${sourceCommit}\n`,
  );
  const output = process.env.GITHUB_OUTPUT;
  if (output) {
    await appendFile(
      output,
      `version=${version}\ntag=${tag}\ncommit=${commit}\nsource_commit=${sourceCommit}\nintegrity=${integrity}\n`,
    );
  }
}

async function verifyHandbookRelease(): Promise<void> {
  const [tag, expectedCommit, revision] = process.argv.slice(3);
  const version = tag?.slice(packageName.length + 1);
  assert(
    tag?.startsWith(packageName + "@") &&
      version &&
      /^\d[\w.+-]*$/u.test(version),
    `Expected an SDK release tag such as ${packageName}@1.2.3`,
  );
  assert(
    !(expectedCommit && revision),
    "Specify either a release commit or a documentation revision",
  );
  const release = await verifyRegistry(version);
  if (expectedCommit) {
    assert.equal(
      release.commit,
      expectedCommit,
      "Release tag does not match the verified SDK commit",
    );
  }
  const source = resolveHandbookSource(
    process.cwd(),
    release.commit,
    revision || undefined,
  );
  await writeReleaseOutputs(release, source);
}

function checkConsumer(spec: string, registryIntegrity?: string): void {
  execFileSync(
    "pnpm",
    [
      "--filter",
      packageName,
      "exec",
      "node",
      "scripts/check-consumer.ts",
      spec,
      ...(registryIntegrity ? [registryIntegrity] : []),
    ],
    { stdio: "inherit" },
  );
}

async function main(): Promise<void> {
  if (process.argv[2] === "--handbook") {
    await verifyHandbookRelease();
    return;
  }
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
        const verified = await verifyRegistry(release.version, tarball);
        checkConsumer(latest, verified.integrity);
        await writeReleaseOutputs(verified);
      } else {
        checkConsumer(tarball);
      }
      return;
    }
    if (published) {
      // A retry after npm accepted the version may still be missing the GitHub release.
      // An empty plan verifies the release without dispatching another handbook build.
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
      const verified = await verifyRegistry(sdk.version);
      checkConsumer(packageName + "@" + sdk.version, verified.integrity);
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
    checkConsumer(tarball);
  } finally {
    await rm(temporary, { recursive: true, force: true });
  }
}

await main();
