import assert from "node:assert/strict";
import { execFileSync, execSync } from "node:child_process";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { text } from "node:stream/consumers";

import { validatePptx } from "@pptxdk/validation";
import { PNG } from "pngjs";
import { z } from "zod";

const tarball = process.argv[2];
assert(tarball, "Expected a candidate SDK tarball");
const { source, workflow } = z
  .object({
    source: z.string(),
    workflow: z.string(),
  })
  .parse(JSON.parse(await text(process.stdin)));

const consumer = await mkdtemp(join(tmpdir(), "pptxdk-readme-"));
try {
  await writeFile(join(consumer, "package.json"), '{"private":true}\n');
  execFileSync("npm", ["install", "--no-audit", "--no-fund", tarball], {
    cwd: consumer,
    stdio: "inherit",
  });
  await writeFile(join(consumer, "deck.tsx"), source);
  for (const command of workflow.trim().split(/\r?\n/u)) {
    console.log(command);
    execSync(command, { cwd: consumer, stdio: "inherit" });
  }

  const page = PNG.sync.read(
    await readFile(join(consumer, "preview/page-01.png")),
  );
  assert.deepEqual([page.width, page.height], [960, 540]);
  console.log(`Decoded README preview (${page.width} × ${page.height})`);
  for (const filename of ["briefing.pptx", "rebuilt.pptx"]) {
    const result = await validatePptx(await readFile(join(consumer, filename)));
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
    console.log(filename, objects);
  }
} finally {
  await rm(consumer, { recursive: true, force: true });
}
