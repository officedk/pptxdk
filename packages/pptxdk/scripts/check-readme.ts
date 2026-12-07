import assert from "node:assert/strict";
import { execFileSync, execSync, spawn } from "node:child_process";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { delimiter, join } from "node:path";
import { text } from "node:stream/consumers";

import { z } from "zod";

import { startStaticHttpServer } from "./static-http-server.ts";

/** Runs a child while keeping the parent event loop free for the temporary font server. */
function runAsyncProcess(
  command: string,
  args: readonly string[],
  options: { readonly cwd: string },
): Promise<void> {
  return new Promise((resolve, reject) => {
    const child = spawn(command, [...args], {
      cwd: options.cwd,
      stdio: "inherit",
    });
    child.once("error", reject);
    child.once("close", (code) => {
      if (code === 0) resolve();
      else reject(new Error(`${command} exited with code ${String(code)}`));
    });
  });
}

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
        exactOptionalPropertyTypes: true,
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

  const fontServer = await startStaticHttpServer(
    join(consumer, "node_modules/@officedk/pptxdk/fonts"),
  );
  try {
    // The Web snippet fetches `/fonts/...`; run it in its own process with only the fetch
    // destination rewritten, exactly like the adjacent Node snippet above.
    const fetchShim = [
      "const originalFetch = globalThis.fetch;",
      "globalThis.fetch = (input, init) => {",
      '  if (typeof input === "string" && input.startsWith("/fonts/")) {',
      `    return originalFetch(${JSON.stringify(fontServer.url)} + input.slice("/fonts".length), init);`,
      "  }",
      "  return originalFetch(input, init);",
      "};",
    ].join("\n");
    const runEntry = join(webApi, "run-web.ts");
    await writeFile(
      runEntry,
      [
        fetchShim,
        crossRuntimeScript,
        'import { writeFile } from "node:fs/promises";',
        'await writeFile("briefing.pptx", pptx);',
        'await writeFile("preview.svg", svg);',
        'await writeFile("generated-deck.tsx", files["deck.tsx"]);',
      ].join("\n"),
    );
    await runAsyncProcess(process.execPath, [runEntry], { cwd: webApi });

    const webPptx = await readFile(join(webApi, "briefing.pptx"));
    assert(webPptx.byteLength > 0, "Expected non-empty web PPTX");
    const webSvg = await readFile(join(webApi, "preview.svg"), "utf8");
    assert(webSvg.trim().length > 0, "Expected non-empty web SVG");
    const generated = await readFile(
      join(webApi, "generated-deck.tsx"),
      "utf8",
    );
    assert(
      generated.trim().length > 0,
      "Expected non-empty generated deck source",
    );
  } finally {
    await fontServer.close();
  }

  for (const outputPath of [
    "cli-react/preview/page-01.png",
    "cli-react/briefing.pptx",
    "cli-react/rebuilt.pptx",
    "cli-vanilla/briefing.pptx",
    "node-api/page-01.png",
    "node-api/briefing.pptx",
    "node-api/rebuilt.pptx",
    "web-api/briefing.pptx",
  ]) {
    const bytes = await readFile(join(consumer, outputPath));
    assert(bytes.byteLength > 0, `${outputPath} must be non-empty`);
    console.log(`Wrote ${outputPath} (${bytes.byteLength} bytes)`);
  }
} finally {
  await rm(consumer, { recursive: true, force: true });
}
