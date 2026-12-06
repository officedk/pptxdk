import assert from "node:assert/strict";

import {
  BuildError,
  resolve,
  type ThemeInput,
  type ThemeOverride,
} from "@officedk/pptxdk";
import { deck, shape, slide } from "@officedk/pptxdk/vanilla";
import { describe, it } from "vitest";

const stops = [
  { position: 0, color: { color: "phClr" } },
  { position: 1, color: { color: "#FFFFFF" } },
] as const;

const linearGradient = {
  kind: "gradient",
  stops,
  linear: { angle: 45, scaled: true },
} as const;

const radialGradient = {
  kind: "gradient",
  stops,
  path: {
    shape: "circle",
    fillToRect: { l: 0.5, t: 0.5, r: 0.5, b: 0.5 },
  },
} as const;

const mixedGradient = {
  kind: "gradient",
  stops,
  linear: { angle: 90 },
  path: { shape: "rect" },
} as const;

const solidFill = { kind: "solid", color: { color: "phClr" } } as const;

function gradientDeck(
  theme: ThemeInput | undefined,
  themeOverride?: ThemeOverride,
) {
  return deck({
    width: 320,
    height: 180,
    ...(theme === undefined ? {} : { theme }),
  }).append(
    slide({
      id: "s1",
      ...(themeOverride === undefined ? {} : { themeOverride }),
    }).append(
      shape({
        id: "fill-shape",
        style: {
          position: "absolute",
          left: 20,
          top: 20,
          width: 120,
          height: 80,
          background: "accent1",
        },
      }),
    ),
  );
}

describe("theme format fill gradients", () => {
  it("resolves linear and radial format fill shadings in themes and overrides", async () => {
    const theme = {
      formatScheme: {
        fillStyles: [linearGradient, radialGradient, solidFill],
        bgFillStyles: [radialGradient, linearGradient, solidFill],
      },
    };
    const themeOverride = {
      formatScheme: {
        fillStyles: [radialGradient, linearGradient, solidFill],
      },
    };
    const resolution = await resolve(gradientDeck(theme, themeOverride));
    assert.equal(resolution.report.slides.length, 1);
  });

  it("rejects a themeOverride gradient that combines linear and path shadings", async () => {
    await assert.rejects(
      () =>
        resolve(
          gradientDeck(undefined, {
            formatScheme: {
              fillStyles: [mixedGradient],
            },
          }),
        ),
      (error: unknown) => {
        assert(error instanceof BuildError);
        const diagnostic = error.diagnostics[0];
        assert.ok(diagnostic !== undefined);
        assert.match(diagnostic.message, /linear/iu);
        assert.match(diagnostic.message, /path/iu);
        return true;
      },
    );
  });

  it("rejects a deck theme gradient that combines linear and path shadings", async () => {
    await assert.rejects(
      () =>
        resolve(
          gradientDeck({
            formatScheme: {
              fillStyles: [mixedGradient],
            },
          }),
        ),
      (error: unknown) => {
        assert(error instanceof BuildError);
        const diagnostic = error.diagnostics[0];
        assert.ok(diagnostic !== undefined);
        assert.match(diagnostic.message, /linear/iu);
        assert.match(diagnostic.message, /path/iu);
        return true;
      },
    );
  });
});
