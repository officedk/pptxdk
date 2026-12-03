import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import {
  createServer,
  type IncomingMessage,
  type ServerResponse,
} from "node:http";
import path from "node:path";

const staticMimeTypes: Readonly<Record<string, string>> = {
  ".html": "text/html; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".mjs": "application/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".svg": "image/svg+xml",
  ".ttf": "font/ttf",
  ".woff2": "font/woff2",
  ".wasm": "application/wasm",
};

export type StaticPathApi = Pick<
  path.PlatformPath,
  "isAbsolute" | "relative" | "resolve" | "sep"
>;

export type StaticHttpServerOptions = {
  /** Fallback file served for `/` when present (for example `"index.html"`). */
  readonly indexFile?: string;
};

export type StaticHttpServer = {
  readonly url: string;
  readonly close: () => Promise<void>;
};

/**
 * Resolves a request target inside `rootDir` using platform path semantics.
 * Returns `undefined` when the resolved target escapes `rootDir` or refers to `rootDir` itself.
 */
export function resolveContainedStaticPath(
  rootDir: string,
  requestUrl: string,
  options?: StaticHttpServerOptions,
  pathApi: StaticPathApi = path,
): string | undefined {
  const root = pathApi.resolve(rootDir);
  // Inspect origin-form paths before `new URL()` dot-segment normalization collapses `/../` escapes.
  const withoutOrigin = requestUrl.startsWith("/")
    ? requestUrl
    : new URL(requestUrl, "http://127.0.0.1").pathname;
  const rawPath = withoutOrigin.split(/[?#]/u, 1)[0] ?? "/";
  const relPath = decodeURIComponent(rawPath).replace(/^\/+/u, "");
  const requested =
    relPath === "" && options?.indexFile !== undefined
      ? options.indexFile
      : relPath;
  if (requested === "") {
    return undefined;
  }
  const target = pathApi.resolve(root, requested);
  const rel = pathApi.relative(root, target);
  if (
    rel === "" ||
    rel === ".." ||
    rel.startsWith(`..${pathApi.sep}`) ||
    pathApi.isAbsolute(rel)
  ) {
    return undefined;
  }
  return target;
}

/**
 * Starts a loopback static HTTP server rooted at `rootDir` on an ephemeral `127.0.0.1` port.
 * Requests outside `rootDir` return `403 Forbidden`; unreadable or missing files return `404`.
 */
export async function startStaticHttpServer(
  rootDir: string,
  options?: StaticHttpServerOptions,
): Promise<StaticHttpServer> {
  const server = createServer(
    async (req: IncomingMessage, res: ServerResponse) => {
      try {
        const target = resolveContainedStaticPath(
          rootDir,
          req.url ?? "/",
          options,
        );
        if (target === undefined) {
          res.statusCode = 403;
          res.end("Forbidden");
          return;
        }
        const bytes = await readFile(target);
        res.statusCode = 200;
        res.setHeader(
          "Content-Type",
          staticMimeTypes[path.extname(target).toLowerCase()] ??
            "application/octet-stream",
        );
        res.end(bytes);
      } catch {
        res.statusCode = 404;
        res.end("Not found");
      }
    },
  );
  await new Promise<void>((resolveListen, rejectListen) => {
    server.once("error", rejectListen);
    server.listen(0, "127.0.0.1", () => resolveListen());
  });
  const address = server.address();
  assert(
    address !== null && typeof address === "object",
    "Expected local HTTP server address",
  );
  return {
    url: `http://127.0.0.1:${String(address.port)}`,
    close: () =>
      new Promise<void>((resolveClose, rejectClose) => {
        server.close((error) => {
          if (error) rejectClose(error);
          else resolveClose();
        });
      }),
  };
}
