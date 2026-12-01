import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { describe, expect, it } from "vitest";

import {
  prepareHandbook,
  renderLlmsTxt,
  type CompatibilityFactRow,
  type HandbookSourceEntry,
} from "../scripts/prepare-handbook.ts";

describe("handbook assembly", () => {
  it("maps colocated mechanism sources and secondary locales to stable routes", async () => {
    const buildPagesDir = await mkdtemp(join(tmpdir(), "pptxdk-handbook-"));
    try {
      const prepared = await prepareHandbook({
        buildPagesDir,
        extraSources: [
          {
            slug: "mechanisms/transitions",
            locale: "en",
            filePath:
              "/virtual/core/src/capabilities/transition/transitions.en.md",
            content: "# Transitions\n\n## Morph\n",
          },
          {
            slug: "story",
            locale: "zh-CN",
            filePath: "/virtual/pages/story.zh-CN.md",
            content: "# 为什么做 pptxdk\n",
          },
        ],
      });

      expect(
        prepared.pages.find((page) => page.slug === "mechanisms/transitions"),
      ).toMatchObject({
        route: "/mechanisms/transitions",
        outputRelativePath: "mechanisms/transitions.md",
      });
      expect(
        prepared.pages.find(
          (page) => page.locale === "zh-CN" && page.slug === "story",
        ),
      ).toMatchObject({
        route: "/zh/story",
        outputRelativePath: "zh/story.md",
      });
    } finally {
      await rm(buildPagesDir, { recursive: true, force: true });
    }
  });

  it("rejects invalid handbook routes, slots, references, and source filenames", async () => {
    const workspaceRoot = await mkdtemp(join(tmpdir(), "pptxdk-handbook-"));
    const buildPagesDir = join(workspaceRoot, "assembled");
    try {
      await expect(
        prepareHandbook({
          buildPagesDir,
          extraSources: [
            {
              slug: "story",
              locale: "en",
              filePath: "/virtual/duplicate/story.en.md",
              content: "# Duplicate Story\n",
            },
          ],
        }),
      ).rejects.toThrow(
        /Duplicate handbook route \(en, "story"\).*story\.en\.md.*\/virtual\/duplicate\/story\.en\.md/u,
      );

      await expect(
        prepareHandbook({
          buildPagesDir,
          extraSources: [
            {
              slug: "mechanisms/bad-slot",
              locale: "en",
              filePath: "/virtual/bad-slot.en.md",
              content:
                "# Bad Slot\n\n```md\n<!-- @ignored-in-fence -->\n```\n\n<!-- @unknown-slot -->\n",
            },
          ],
        }),
      ).rejects.toThrow(
        /Unknown handbook slot "@unknown-slot" in \/virtual\/bad-slot\.en\.md:7/u,
      );

      await expect(
        prepareHandbook({
          buildPagesDir,
          extraSources: [
            {
              slug: "landing",
              locale: "en",
              filePath: "/virtual/landing.en.md",
              content:
                "---\nlayout: home\nhero:\n  actions:\n    - link: /guide/missing\n---\n",
            },
          ],
        }),
      ).rejects.toThrow(/Handbook link "\/guide\/missing".*landing\.en\.md/u);

      const fact: CompatibilityFactRow = {
        key: "transition-morph",
        role: "show",
        publicSymbols: ["transitions.morph"],
        formatBaseline: "ECMA-376 Transitional",
        extensions: ["p159"],
        roundTripVerified: true,
        codegenTargets: ["vanilla", "react"],
      };

      await expect(
        prepareHandbook({
          buildPagesDir,
          compatibilityRows: [
            { ...fact, testPath: "test/does-not-exist.test.ts" },
          ],
        }),
      ).rejects.toThrow(
        /transition-morph.*missing testPath "test\/does-not-exist\.test\.ts"/u,
      );

      await expect(
        prepareHandbook({
          buildPagesDir,
          compatibilityRows: [
            { ...fact, noteRoute: "/story#non-existent-anchor" },
          ],
        }),
      ).rejects.toThrow(
        /transition-morph.*missing anchor "#non-existent-anchor"/u,
      );

      await writeFile(
        join(workspaceRoot, "missing-locale.md"),
        "# Missing Locale Suffix\n",
        "utf8",
      );
      await expect(
        prepareHandbook({ pagesDir: workspaceRoot, buildPagesDir }),
      ).rejects.toThrow(
        /missing-locale\.md.*must end with a registered locale suffix/u,
      );
    } finally {
      await rm(workspaceRoot, { recursive: true, force: true });
    }
  });

  it("updates compatibility Markdown from mechanism facts and indexes the linked mechanism", async () => {
    const buildPagesDir = await mkdtemp(join(tmpdir(), "pptxdk-handbook-"));
    try {
      const mechanism: HandbookSourceEntry = {
        slug: "mechanisms/transitions",
        locale: "en",
        filePath: "/virtual/core/src/capabilities/transition/transitions.en.md",
        content:
          "---\ntitle: Slide Transitions\nsection: mechanisms\n---\n\n# Slide Transitions\n\n## Morph Transition\n",
      };
      const options = { buildPagesDir, extraSources: [mechanism] };
      const fact: CompatibilityFactRow = {
        key: "transition-morph",
        role: "show",
        publicSymbols: ["transitions.morph"],
        formatBaseline: "ECMA-376 Transitional",
        extensions: ["p159"],
        roundTripVerified: true,
        codegenTargets: ["vanilla", "react"],
        noteRoute: "/mechanisms/transitions#morph-transition",
      };

      const initial = await prepareHandbook({
        ...options,
        compatibilityRows: [fact],
      });
      expect(
        initial.pages.find((page) => page.slug === "reference/compatibility")
          ?.publicMarkdown,
      ).toContain("| `ECMA-376 Transitional` + `p159` |");

      const updated = await prepareHandbook({
        ...options,
        compatibilityRows: [{ ...fact, extensions: ["p159", "p14"] }],
      });
      expect(
        updated.pages.find((page) => page.slug === "reference/compatibility")
          ?.publicMarkdown,
      ).toContain("| `ECMA-376 Transitional` + `p159` + `p14` |");

      expect(renderLlmsTxt(updated)).toContain(
        "[Slide Transitions](/pptxdk/mechanisms/transitions.md)",
      );
    } finally {
      await rm(buildPagesDir, { recursive: true, force: true });
    }
  });
});
