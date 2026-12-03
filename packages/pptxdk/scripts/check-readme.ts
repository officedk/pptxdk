import assert from "node:assert/strict";
import { execFileSync, execSync } from "node:child_process";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { delimiter, join } from "node:path";
import { text } from "node:stream/consumers";

import { decodePng } from "@pptxdk/preview/png";
import { validatePptx } from "@pptxdk/validation";
import { z } from "zod";

const tarball = process.argv[2];
assert(tarball, "Expected a candidate SDK tarball");
const { reactSource, vanillaSource, workflow, apiScript } = z
  .object({
    reactSource: z.string(),
    vanillaSource: z.string(),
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
