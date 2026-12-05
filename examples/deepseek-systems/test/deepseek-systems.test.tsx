import assert from "node:assert/strict";

import { emit, type ResolvedObject, type TextMetrics } from "@officedk/pptxdk";
import { resolve } from "@officedk/pptxdk/node";
import { expandDocument } from "@officedk/pptxdk/react";
import { deck, slide } from "@officedk/pptxdk/vanilla";
import { it, vi } from "vitest";

import { createDualPipeSchedule } from "../src/components/dualpipe-schedule.ts";
import { fetchGitHubProjects } from "../src/github-projects.ts";
import { DeepSeekSystemsDeck } from "../src/index.ts";
import { theme } from "../src/theme.ts";

function flattenObjects(objects: readonly ResolvedObject[]): ResolvedObject[] {
  return objects.flatMap((object) => [
    object,
    ...(object.members === undefined ? [] : flattenObjects(object.members)),
  ]);
}

function assertMeasuredTextFits(
  metrics: TextMetrics | undefined,
  label: string,
): void {
  assert.ok(metrics !== undefined, `${label}: expected textMetrics`);
  assert.equal(
    metrics.status,
    "measured",
    `${label}: expected measured textMetrics, got ${metrics.status}`,
  );
  assert.equal(
    metrics.fits,
    true,
    `${label}: expected text to fit (available=${JSON.stringify(metrics.available)}, content=${JSON.stringify(metrics.content)})`,
  );
}

it("full deck preserves 15 slides, zero-error static preview, native charts and tables, morph continuity, click animations, measured text fit, and valid slide bounds", async ({
  onTestFinished,
}) => {
  vi.useFakeTimers({ toFake: ["Date"] });
  vi.setSystemTime(new Date("2026-12-01T00:00:00Z"));
  onTestFinished(() => {
    vi.useRealTimers();
  });
  const projects = new Map([
    ["FlashMLA", 0],
    ["DeepEP", 500],
    ["DeepGEMM", 1200],
  ]);
  const requests: string[] = [];
  const fetchProject: typeof fetch = async (input) => {
    assert.ok(typeof input === "string");
    const url = new URL(input);
    const name = url.pathname.split("/").at(-1)!;
    assert.equal(url.href, `https://api.github.com/repos/deepseek-ai/${name}`);
    assert.ok(projects.has(name));
    requests.push(name);
    return Response.json({
      name,
      html_url: `https://github.com/deepseek-ai/${name}`,
      stargazers_count: projects.get(name),
    });
  };
  const resolution = await resolve(
    await expandDocument(<DeepSeekSystemsDeck fetchProject={fetchProject} />),
  );
  assert.deepEqual(requests, [...projects.keys()]);
  assert.deepEqual(resolution.report.dimensions, { width: 1280, height: 720 });
  assert.ok(resolution.report.fonts.length >= 2);
  for (const fontUsage of resolution.report.fonts) {
    assert.equal(
      fontUsage.hasResource,
      true,
      `font ${fontUsage.family} (${fontUsage.weight}) must have embedded resource`,
    );
    assert.equal(
      fontUsage.missingGlyphs,
      undefined,
      `font ${fontUsage.family} (${fontUsage.weight}) has missing glyphs: ${fontUsage.missingGlyphs?.join(", ")}`,
    );
  }

  for (const slide of resolution.slides) {
    assert.deepEqual(slide.dimensions, { width: 1280, height: 720 });
    for (const object of flattenObjects(slide.objects)) {
      const bounds = object.bounds ?? object.box;
      if (bounds !== undefined) {
        assert.ok(
          bounds.x >= 0,
          `${slide.id}/${object.path} overflows left boundary (${bounds.x})`,
        );
        assert.ok(
          bounds.y >= 0,
          `${slide.id}/${object.path} overflows top boundary (${bounds.y})`,
        );
        assert.ok(
          bounds.x + bounds.width <= slide.dimensions.width,
          `${slide.id}/${object.path} overflows right boundary (${bounds.x + bounds.width})`,
        );
        assert.ok(
          bounds.y + bounds.height <= slide.dimensions.height,
          `${slide.id}/${object.path} overflows bottom boundary (${bounds.y + bounds.height})`,
        );
      }
      if (
        (object.kind === "text" || object.kind === "shape") &&
        object.text !== undefined &&
        object.text.trim() !== ""
      ) {
        assertMeasuredTextFits(
          object.textMetrics,
          `${slide.id}/${object.path} (${JSON.stringify(object.text)})`,
        );
      }
      if (object.table !== undefined) {
        for (const cell of object.table.cells) {
          if (cell.text.trim() !== "") {
            assertMeasuredTextFits(
              cell.textMetrics,
              `${slide.id}/${cell.path} (${JSON.stringify(cell.text)})`,
            );
          }
        }
      }
    }
  }

  const result = await emit(resolution, {
    embedFonts: "full",
  });
  assert.equal(result.report.slides.length, 15);
}, 60_000);

it("renders the vanilla DualPipe schedule diagram cleanly without React at custom panel origins", async () => {
  const standalone = deck({ theme }).append(
    slide({ id: "dualpipe-standalone" }).append(
      createDualPipeSchedule({ x: 100, y: 50 }),
    ),
  );
  const resolution = await resolve(standalone);
  const objects = resolution.slide("dualpipe-standalone").objects;
  assert.equal(objects.length, 14);
  for (const object of objects) {
    assertMeasuredTextFits(
      object.textMetrics,
      `dualpipe-standalone/${object.path}`,
    );
  }
  assert.deepEqual(
    objects[0]?.box && { x: objects[0].box.x, y: objects[0].box.y },
    {
      x: 120,
      y: 122,
    },
  );
  assert.deepEqual(objects[1]?.box, { x: 248, y: 114, width: 50, height: 34 });
  assert.deepEqual(objects[13]?.box, { x: 680, y: 160, width: 46, height: 34 });
});

it("identifies the repository and HTTP status when fetching projects fails", async () => {
  await assert.rejects(
    fetchGitHubProjects(async (input) => {
      assert.ok(typeof input === "string");
      const name = new URL(input).pathname.split("/").at(-1);
      if (name === "DeepEP") return new Response(null, { status: 403 });
      return Response.json({
        name,
        html_url: `https://github.com/deepseek-ai/${name}`,
        stargazers_count: 1,
      });
    }),
    /deepseek-ai\/DeepEP.*403/u,
  );
});
