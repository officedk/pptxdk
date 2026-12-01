import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { PNG } from "pngjs";

const rows = [
  { example: "@pptxdk/aether-link", pages: [1, 5, 8] },
  { example: "@pptxdk/deepseek-systems", pages: [1, 6, 10] },
];
const slideWidth = 1280;
const slideHeight = 720;
const gutter = 16;
const montage = new PNG({
  width: 3 * slideWidth + 2 * gutter,
  height: 2 * slideHeight + gutter,
});
montage.data.fill(255);

const temporary = await mkdtemp(join(tmpdir(), "pptxdk-montage-"));
try {
  for (const [row, { example, pages }] of rows.entries()) {
    const output = join(temporary, String(row));
    execFileSync(
      "pnpm",
      [
        "--filter",
        example,
        "exec",
        "pptxdk",
        "preview",
        "scripts/readme-deck.ts",
        "--pages",
        pages.join(","),
        "--out-dir",
        output,
      ],
      { stdio: "inherit" },
    );
    for (const [column, page] of pages.entries()) {
      const tile = PNG.sync.read(
        await readFile(
          join(output, "page-" + String(page).padStart(2, "0") + ".png"),
        ),
      );
      assert.deepEqual([tile.width, tile.height], [slideWidth, slideHeight]);
      PNG.bitblt(
        tile,
        montage,
        0,
        0,
        tile.width,
        tile.height,
        column * (slideWidth + gutter),
        row * (slideHeight + gutter),
      );
    }
  }
  await writeFile("resources/example-slides.png", PNG.sync.write(montage));
  console.log(
    `Wrote resources/example-slides.png (${montage.width} × ${montage.height})`,
  );
} finally {
  await rm(temporary, { recursive: true, force: true });
}
