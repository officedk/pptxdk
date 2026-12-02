import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";

import { afterEach, expect, it, vi } from "vitest";

import { verifyRegistry } from "../scripts/check-packed.ts";

vi.mock("node:child_process", () => ({ execFileSync: vi.fn() }));

const version = "1.0.0";
const tag = "@officedk/pptxdk@" + version;
const predicateType = "https://slsa.dev/provenance/v1";
const commit = "a".repeat(40);
const tarball = import.meta.filename;
const digest = createHash("sha512")
  .update(await readFile(tarball))
  .digest();
const integrity = "sha512-" + digest.toString("base64");
const metadata = {
  version,
  dist: {
    integrity,
    attestations: {
      url: "https://example.test/attestations",
      provenance: { predicateType },
    },
  },
};

const payload = {
  predicateType,
  subject: [{ digest: { sha512: digest.toString("hex") } }],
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
};

function publishedBundle(statement: typeof payload): Response {
  return Response.json({
    attestations: [
      {
        predicateType,
        bundle: {
          dsseEnvelope: {
            payload: Buffer.from(JSON.stringify(statement)).toString("base64"),
          },
        },
      },
    ],
  });
}

afterEach(() => {
  vi.resetAllMocks();
  vi.unstubAllGlobals();
});

it("verifies latest and its provenance after both have propagated", async () => {
  vi.mocked(execFileSync)
    .mockReturnValueOnce(JSON.stringify({ version: "0.9.0" }))
    .mockReturnValueOnce(JSON.stringify(metadata))
    .mockReturnValueOnce(commit);
  const fetch = vi
    .fn<typeof globalThis.fetch>()
    .mockResolvedValueOnce(new Response(null, { status: 404 }))
    .mockResolvedValueOnce(publishedBundle(payload))
    .mockResolvedValueOnce(Response.json({ tag_name: tag, draft: false }))
    .mockResolvedValueOnce(Response.json({ sha: commit }));
  vi.stubGlobal("fetch", fetch);

  await expect(
    verifyRegistry(version, tarball, { timeoutMs: 2_000, intervalMs: 1 }),
  ).resolves.toBe(integrity);
  expect(vi.mocked(execFileSync).mock.calls[0]?.[1]).toContain(
    "@officedk/pptxdk@latest",
  );
  expect(fetch.mock.calls.slice(0, 2).map(([url]) => url)).toEqual([
    metadata.dist.attestations.url,
    metadata.dist.attestations.url,
  ]);
});

it.each(["metadata", "provenance"])(
  "fails when %s never propagates",
  async (stage) => {
    vi.mocked(execFileSync).mockReturnValue(
      JSON.stringify({
        ...metadata,
        version: stage === "metadata" ? "0.9.0" : version,
      }),
    );
    const fetch = vi
      .fn<typeof globalThis.fetch>()
      .mockImplementation(async () => Response.json({ attestations: [] }));
    vi.stubGlobal("fetch", fetch);

    await expect(
      verifyRegistry(version, undefined, { timeoutMs: 100, intervalMs: 1 }),
    ).rejects.toThrow(
      new RegExp(`Timed out waiting for npm ${stage}.*1\\.0\\.0`, "u"),
    );
    if (stage === "metadata") {
      expect(fetch).not.toHaveBeenCalled();
    } else {
      expect(fetch.mock.calls.length).toBeGreaterThan(1);
    }
  },
);

it("rejects a different release tarball digest immediately", async () => {
  vi.mocked(execFileSync).mockReturnValue(
    JSON.stringify({
      ...metadata,
      dist: {
        ...metadata.dist,
        integrity: "sha512-" + Buffer.alloc(64).toString("base64"),
      },
    }),
  );
  const fetch = vi.fn<typeof globalThis.fetch>();
  vi.stubGlobal("fetch", fetch);
  await expect(verifyRegistry(version, tarball)).rejects.toThrow(
    /tarball SHA-512 digest/u,
  );
  expect(fetch).not.toHaveBeenCalled();
});

it("rejects a different provenance subject digest immediately", async () => {
  vi.mocked(execFileSync).mockReturnValue(JSON.stringify(metadata));
  const fetch = vi.fn<typeof globalThis.fetch>().mockResolvedValueOnce(
    publishedBundle({
      ...payload,
      subject: [{ digest: { sha512: "0".repeat(128) } }],
    }),
  );
  vi.stubGlobal("fetch", fetch);
  await expect(verifyRegistry(version)).rejects.toThrow(
    /provenance subject SHA-512 digest/u,
  );
  expect(fetch).toHaveBeenCalledTimes(1);
});
