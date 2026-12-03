import assert from "node:assert/strict";
import { mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
import { request } from "node:http";
import { tmpdir } from "node:os";
import path, { join } from "node:path";

import { describe, it } from "vitest";

import {
  resolveContainedStaticPath,
  startStaticHttpServer,
} from "../scripts/static-http-server.ts";

function rawHttpGet(
  baseUrl: string,
  rawPath: string,
): Promise<{ readonly status: number; readonly body: string }> {
  return new Promise((resolvePromise, rejectPromise) => {
    const url = new URL(baseUrl);
    const req = request(
      {
        hostname: url.hostname,
        port: url.port,
        path: rawPath,
        method: "GET",
      },
      (res) => {
        const chunks: Buffer[] = [];
        res.on("data", (chunk: Buffer) => chunks.push(chunk));
        res.on("end", () => {
          resolvePromise({
            status: res.statusCode ?? 0,
            body: Buffer.concat(chunks).toString("utf8"),
          });
        });
      },
    );
    req.on("error", rejectPromise);
    req.end();
  });
}

describe("static-http-server path containment", () => {
  it("resolves contained files and rejects escapes under both POSIX and Windows path semantics", () => {
    const posixRoot = "/tmp/pptxdk-static-root";
    assert.equal(
      resolveContainedStaticPath(
        posixRoot,
        "/assets/app.js",
        undefined,
        path.posix,
      ),
      "/tmp/pptxdk-static-root/assets/app.js",
    );
    assert.equal(
      resolveContainedStaticPath(
        posixRoot,
        "/",
        { indexFile: "index.html" },
        path.posix,
      ),
      "/tmp/pptxdk-static-root/index.html",
    );
    assert.equal(
      resolveContainedStaticPath(
        posixRoot,
        "/..file.txt",
        undefined,
        path.posix,
      ),
      "/tmp/pptxdk-static-root/..file.txt",
    );
    for (const escaped of [
      "/",
      "/.",
      "/../secret.txt",
      "/%2e%2e/secret.txt",
      "/assets/../../secret.txt",
      "/%2e%2e/pptxdk-static-root-evil/secret.txt",
    ]) {
      assert.equal(
        resolveContainedStaticPath(posixRoot, escaped, undefined, path.posix),
        undefined,
        `Expected POSIX escape ${escaped} to be rejected`,
      );
    }

    const winRoot = "C:\\Users\\runner\\pptxdk-static-root";
    assert.equal(
      resolveContainedStaticPath(
        winRoot,
        "/NotoSansSC-Regular.ttf",
        undefined,
        path.win32,
      ),
      "C:\\Users\\runner\\pptxdk-static-root\\NotoSansSC-Regular.ttf",
    );
    assert.equal(
      resolveContainedStaticPath(
        winRoot,
        "/assets/main.js",
        undefined,
        path.win32,
      ),
      "C:\\Users\\runner\\pptxdk-static-root\\assets\\main.js",
    );
    assert.equal(
      resolveContainedStaticPath(
        winRoot,
        "/",
        { indexFile: "index.html" },
        path.win32,
      ),
      "C:\\Users\\runner\\pptxdk-static-root\\index.html",
    );
    for (const escaped of [
      "/",
      "/.",
      "/../secret.txt",
      "/%2e%2e/secret.txt",
      "/%2e%2e%5csecret.txt",
      "/assets%5c..%5c..%5csecret.txt",
      "/%5cWindows%5cwin.ini",
      "/D:/secret.txt",
      "/%5c%5cevil%5cshare%5csecret.txt",
      "/%2e%2e/pptxdk-static-root-evil/secret.txt",
    ]) {
      assert.equal(
        resolveContainedStaticPath(winRoot, escaped, undefined, path.win32),
        undefined,
        `Expected Windows escape ${escaped} to be rejected`,
      );
    }
  });

  it("serves valid files and rejects directory traversal with 403 over HTTP", async () => {
    const tempRoot = await mkdtemp(join(tmpdir(), "pptxdk-static-http-"));
    try {
      const publicDir = join(tempRoot, "public");
      await mkdir(join(publicDir, "fonts"), { recursive: true });
      await writeFile(join(tempRoot, "secret.txt"), "top-secret");
      await writeFile(join(publicDir, "index.html"), "<h1>ok</h1>");
      await writeFile(join(publicDir, "fonts", "test.ttf"), "font-bytes");

      const distServer = await startStaticHttpServer(publicDir, {
        indexFile: "index.html",
      });
      try {
        const indexRes = await fetch(`${distServer.url}/`);
        assert.equal(indexRes.status, 200);
        assert.equal(
          indexRes.headers.get("content-type"),
          "text/html; charset=utf-8",
        );
        assert.equal(await indexRes.text(), "<h1>ok</h1>");

        const fontRes = await fetch(`${distServer.url}/fonts/test.ttf`);
        assert.equal(fontRes.status, 200);
        assert.equal(fontRes.headers.get("content-type"), "font/ttf");
        assert.equal(await fontRes.text(), "font-bytes");

        const encodedTraversal = await rawHttpGet(
          distServer.url,
          "/%2e%2e/secret.txt",
        );
        assert.equal(encodedTraversal.status, 403);
        assert.equal(encodedTraversal.body, "Forbidden");

        const rawTraversal = await rawHttpGet(distServer.url, "/../secret.txt");
        assert.equal(rawTraversal.status, 403);
        assert.equal(rawTraversal.body, "Forbidden");

        const missing = await fetch(`${distServer.url}/missing.txt`);
        assert.equal(missing.status, 404);
      } finally {
        await distServer.close();
      }

      const fontServer = await startStaticHttpServer(join(publicDir, "fonts"));
      try {
        const rootRes = await fetch(`${fontServer.url}/`);
        assert.equal(rootRes.status, 403);
        const fontRes = await fetch(`${fontServer.url}/test.ttf`);
        assert.equal(fontRes.status, 200);
        assert.equal(await fontRes.text(), "font-bytes");
      } finally {
        await fontServer.close();
      }
    } finally {
      await rm(tempRoot, { recursive: true, force: true });
    }
  });
});
