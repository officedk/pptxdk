import assert from "node:assert/strict";
import { execFileSync, execSync } from "node:child_process";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import {
  createServer,
  type IncomingMessage,
  type ServerResponse,
} from "node:http";
import { tmpdir } from "node:os";
import { delimiter, join, resolve } from "node:path";
import { text } from "node:stream/consumers";
import { pathToFileURL } from "node:url";

import { decodePng } from "@pptxdk/preview/png";
import { validatePptx } from "@pptxdk/validation";
import { z } from "zod";

const tarball = process.argv[2];
assert(tarball, "Expected a candidate SDK tarball");
const { reactSource, vanillaSource, crossRuntimeScript, workflow, apiScript } =
  z
    .object({
      reactSource: z.string(),
      vanillaSource: z.string(),
      crossRuntimeScript: z.string(),
      workflow: z.string(),
      apiScript: z.string(),
    })
    .parse(JSON.parse(await text(process.stdin)));

async function startFontServer(fontsDir: string): Promise<{
  readonly url: string;
  readonly close: () => Promise<void>;
}> {
  const root = resolve(fontsDir);
  const server = createServer(
    async (req: IncomingMessage, res: ServerResponse) => {
      try {
        const rawPath = new URL(req.url ?? "/", "http://127.0.0.1").pathname;
        const relPath = decodeURIComponent(rawPath).replace(/^\/+/u, "");
        const target = resolve(root, relPath);
        if (!target.startsWith(`${root}/`)) {
          res.statusCode = 403;
          res.end("Forbidden");
          return;
        }
        const bytes = await readFile(target);
        res.statusCode = 200;
        res.setHeader("Content-Type", "font/ttf");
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
  assert(address !== null && typeof address === "object");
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

const consumer = await mkdtemp(join(tmpdir(), "pptxdk-readme-"));
try {
  await writeFile(
    join(consumer, "package.json"),
    '{"private":true,"type":"module"}\n',
  );
  execFileSync("npm", ["install", "--no-audit", "--no-fund", tarball], {
    cwd: consumer,
    stdio: "inherit",
  });
  const env = {
    ...process.env,
    PATH: [join(consumer, "node_modules/.bin"), process.env.PATH]
      .filter(Boolean)
      .join(delimiter),
  };

  const cliReact = join(consumer, "cli-react");
  await mkdir(cliReact);
  await writeFile(join(cliReact, "deck.tsx"), reactSource);
  for (const command of workflow.trim().split(/\r?\n/u)) {
    console.log(command);
    execSync(command, { cwd: cliReact, env, stdio: "inherit" });
  }

  const cliVanilla = join(consumer, "cli-vanilla");
  await mkdir(cliVanilla);
  await writeFile(join(cliVanilla, "deck.ts"), vanillaSource);
  execFileSync("npx", ["pptxdk", "build", "deck.ts", "-o", "briefing.pptx"], {
    cwd: cliVanilla,
    env,
    stdio: "inherit",
  });

  const nodeApi = join(consumer, "node-api");
  await mkdir(nodeApi);
  await writeFile(join(nodeApi, "deck.tsx"), reactSource);
  await writeFile(join(nodeApi, "run.ts"), apiScript);
  execFileSync(process.execPath, ["run.ts"], {
    cwd: nodeApi,
    stdio: "inherit",
  });

  // Verify the cross-runtime snippet under strict zero-@types/node tsc and execute it over HTTP fetch.
  const webApi = join(consumer, "web-api");
  await mkdir(webApi);
  await writeFile(join(webApi, "deck.ts"), vanillaSource);
  await writeFile(join(webApi, "run.ts"), crossRuntimeScript);
  await writeFile(
    join(webApi, "tsconfig.json"),
    JSON.stringify({
      compilerOptions: {
        target: "es2024",
        lib: ["es2024", "dom", "dom.iterable"],
        types: [],
        module: "esnext",
        moduleResolution: "bundler",
        allowImportingTsExtensions: true,
        strict: true,
        noEmit: true,
        skipLibCheck: false,
      },
      include: ["deck.ts", "run.ts"],
    }),
  );
  execFileSync(
    join(import.meta.dirname, "../node_modules/.bin/tsc"),
    ["-p", "tsconfig.json", "--pretty", "false"],
    { cwd: webApi, stdio: "inherit" },
  );

  const fontServer = await startFontServer(
    join(consumer, "node_modules/@officedk/pptxdk/fonts"),
  );
  try {
    const webMod = (await import(
      pathToFileURL(join(webApi, "run.ts")).href
    )) as {
      readonly runBriefing: (fontBaseUrl: string) => Promise<{
        readonly pptx: Uint8Array;
        readonly svg: string;
        readonly entry: string;
        readonly files: Readonly<Record<string, string | Uint8Array>>;
      }>;
    };
    const webResult = await webMod.runBriefing(fontServer.url);
    assert(webResult.svg.includes("<svg"));
    assert(webResult.svg.includes("<path"));
    assert.equal(webResult.entry, "deck.tsx");
    assert.equal(typeof webResult.files[webResult.entry], "string");
    await writeFile(join(webApi, "briefing.pptx"), webResult.pptx);
  } finally {
    await fontServer.close();
  }

  for (const pngPath of [
    "cli-react/preview/page-01.png",
    "node-api/page-01.png",
  ]) {
    const page = decodePng(await readFile(join(consumer, pngPath)));
    assert.deepEqual([page.width, page.height], [960, 540]);
    console.log(`Decoded ${pngPath} (${page.width} × ${page.height})`);
  }

  for (const pptxPath of [
    "cli-react/briefing.pptx",
    "cli-react/rebuilt.pptx",
    "cli-vanilla/briefing.pptx",
    "node-api/briefing.pptx",
    "node-api/rebuilt.pptx",
    "web-api/briefing.pptx",
  ]) {
    const result = await validatePptx(await readFile(join(consumer, pptxPath)));
    assert.deepEqual(result.errors, []);
    assert.equal(result.slides.length, 1);
    const objects = result.slides[0]?.objects.map(({ kind, text }) => [
      kind,
      text?.text,
    ]);
    assert.deepEqual(objects, [
      ["shape", "项目简报"],
      ["shape", "Project briefing"],
    ]);
    console.log(pptxPath, objects);
  }
} finally {
  await rm(consumer, { recursive: true, force: true });
}
