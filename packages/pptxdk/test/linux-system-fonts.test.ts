import assert from "node:assert/strict";
import { execFileSync, spawnSync } from "node:child_process";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { BuildError, emit, font } from "@officedk/pptxdk";
import { paintPng, resolve } from "@officedk/pptxdk/node";
import { paint } from "@officedk/pptxdk/preview";
import { deck, slide, text } from "@officedk/pptxdk/vanilla";
import { unzipSync } from "fflate";
import { it, vi } from "vitest";

import {
  buildTestTtc,
  stripVariableFontTables,
} from "./acceptance/sfnt-test-helpers.ts";

const fontconfigTest = it.skipIf(
  process.platform !== "linux" ||
    spawnSync("fc-list", ["--version"]).status !== 0,
);

fontconfigTest(
  "resolves an intermediate weight from a Fontconfig named instance in TTC member one",
  async () => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk-fontconfig-"));
    try {
      const regular = await readFile(
        new URL("./assets/fonts/Jost-400-Book.ttf", import.meta.url),
      );
      const variable = await readFile(
        new URL("./assets/fonts/NotoSansHebrew.ttf", import.meta.url),
      );
      const fonts = join(directory, "fonts");
      await mkdir(fonts);
      await writeFile(
        join(fonts, "installed.ttc"),
        buildTestTtc([regular, variable]),
      );
      const config = join(directory, "fonts.conf");
      // This Fontconfig directory exposes only the named Regular instance of TTC member 1.
      await writeFile(
        config,
        `<fontconfig><dir prefix="relative">fonts</dir><cachedir>${join(directory, "cache")}</cachedir>
    <match target="scan"><test name="index"><int>1</int></test><edit name="index" mode="assign"><int>262145</int></edit></match></fontconfig>`,
      );
      vi.stubEnv("FONTCONFIG_FILE", config);
      const family = "Noto Sans Hebrew Thin";
      const indexes = execFileSync(
        "fc-list",
        ["--format", "%{index}\\n", "--", family],
        { encoding: "utf8" },
      )
        .trim()
        .split("\n")
        .map(Number);
      assert.ok(indexes.includes(262145));
      assert.ok(
        indexes.every((index) => index > 65535 && (index & 0xffff) === 1),
      );
      const sample = (ref: string | ReturnType<typeof font>) =>
        deck().append(
          slide({ id: "sample" }).append(
            text("שלום", {
              id: "text",
              style: { fontFamily: ref, fontWeight: 537, width: 180 },
            }),
          ),
        );
      const installed = await resolve(sample(family), { useSystemFonts: true });
      const declared = await resolve(
        sample(font(family, [{ data: variable }])),
      );
      const metrics = installed.slide("sample").get("text").textMetrics;
      assert.equal(metrics?.status, "measured");
      assert.deepEqual(
        metrics,
        declared.slide("sample").get("text").textMetrics,
      );
      const svgPage = (await paint(installed)).pages[0]!;
      assert.deepEqual(svgPage.errors, []);
      assert.ok(svgPage.svg?.includes("<svg"));
      assert.equal(svgPage.svg, (await paint(declared)).pages[0]!.svg);
      const page = (await paintPng(installed)).pages[0]!;
      assert.deepEqual(page.errors, []);
      assert.ok(page.png?.length);
      assert.deepEqual(page.png, (await paintPng(declared)).pages[0]!.png);
      const part = "ppt/fonts/font1.fntdata";
      const output = unzipSync(
        (await emit(installed, { embedFonts: "full" })).pptx,
      )[part];
      assert.ok(output?.length);
      assert.deepEqual(
        output,
        unzipSync((await emit(declared, { embedFonts: "full" })).pptx)[part],
      );
    } finally {
      vi.unstubAllEnvs();
      await rm(directory, { recursive: true, force: true });
    }
  },
);

fontconfigTest.each(["static", "conflicting statics", "conflicting variables"])(
  "selects the installed face with %s at the highest available priority",
  async (scenario) => {
    const directory = await mkdtemp(join(tmpdir(), "pptxdk-fontconfig-"));
    try {
      const fonts = join(directory, "fonts");
      await mkdir(fonts);
      const variable = await readFile(
        new URL("./assets/fonts/AxisSample-ital.ttf", import.meta.url),
      );
      const slant = await readFile(
        new URL("./assets/fonts/AxisSample-slnt.ttf", import.meta.url),
      );
      await writeFile(join(fonts, "italic-axis.ttf"), variable);
      await writeFile(join(fonts, "slant-axis.ttf"), slant);
      const regular = stripVariableFontTables(variable);
      if (scenario !== "conflicting variables") {
        await writeFile(join(fonts, "regular.ttf"), regular);
        await writeFile(
          join(fonts, "another-regular.ttf"),
          scenario === "static"
            ? regular
            : Buffer.concat([regular, Buffer.alloc(4)]),
        );
      }
      const config = join(directory, "fonts.conf");
      await writeFile(
        config,
        `<fontconfig><dir prefix="relative">fonts</dir><cachedir>${join(directory, "cache")}</cachedir></fontconfig>`,
      );
      vi.stubEnv("FONTCONFIG_FILE", config);
      const sample = (ref: string | ReturnType<typeof font>) =>
        deck().append(
          slide({ id: "sample" }).append(
            text("AB", { style: { fontFamily: ref, width: 180 } }),
          ),
        );
      const installed = resolve(sample("Axis Sample"), {
        useSystemFonts: true,
      });
      if (scenario === "static") {
        const part = "ppt/fonts/font1.fntdata";
        const selected = unzipSync(
          (await emit(await installed, { embedFonts: "full" })).pptx,
        )[part];
        const declared = await resolve(
          sample(font("Axis Sample", [{ data: regular }])),
        );
        assert.ok(selected?.length);
        assert.deepEqual(
          selected,
          unzipSync((await emit(declared, { embedFonts: "full" })).pptx)[part],
        );
      } else {
        await assert.rejects(
          installed,
          (error: unknown) =>
            error instanceof BuildError &&
            error.diagnostics.some((d) => d.code === "font-resource-conflict"),
        );
      }
    } finally {
      vi.unstubAllEnvs();
      await rm(directory, { recursive: true, force: true });
    }
  },
);
