import assert from "node:assert/strict";

import { documentCapabilities } from "@pptxdk/core";
import { createPlaceholderNode } from "@pptxdk/core/capabilities/placeholder";
import {
  deck,
  defineSlideLayout,
  slide,
  slideLayout,
  slideMaster,
} from "@pptxdk/core/document";
import { BuildError } from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { createElement } from "react";
import { describe, it } from "vitest";

import { runCapabilityScenario } from "../../../acceptance-runner.ts";
import {
  Deck,
  Slide,
  SlideLayout,
  SlideMaster,
  expandDocument,
} from "../../../adapters.ts";
import { placeholderAuthorValueScenario } from "./author-value-scenario.ts";
import { contentPlaceholderRoundtripScenario } from "./mechanisms.ts";

const resolveDocument = createResolver(documentCapabilities);

describe("Placeholder capability acceptance & isolation", () => {
  it("runs unpopulated content placeholder dual-author scenarios through shared runner", async () => {
    for (const scenario of [
      contentPlaceholderRoundtripScenario,
      placeholderAuthorValueScenario,
    ]) {
      const execution = await runCapabilityScenario(scenario);
      assert.equal(execution.runs.length, 2);
      assert.deepEqual(
        execution.runs.map((run) => run.author),
        ["jsx", "document"],
      );
      assert.deepEqual(execution.roundtrip.importReport.diagnostics, []);
    }
  });

  it("rejects invalid placeholder declarations at resolve time", async () => {
    const validLayout = defineSlideLayout({
      id: "reject-layout",
      name: "Reject Layout",
      type: "obj",
      placeholders: {
        content: {
          type: "obj",
          idx: 1,
          style: {
            position: "absolute",
            left: 40,
            top: 80,
            width: 240,
            height: 180,
          },
        },
      },
    });

    await assert.rejects(
      async () =>
        resolveDocument(
          deck().append(
            slide({ id: "missing-binding" }).append(createPlaceholderNode({})),
          ),
        ),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some((diag) => diag.code === "broken-reference"),
    );

    await assert.rejects(
      async () =>
        resolveDocument(
          deck().append(
            slideMaster({ id: "m-rej" }).append(slideLayout(validLayout)),
            slide({ id: "unknown-prop", layout: validLayout }).append(
              createPlaceholderNode({
                placeholder: "content",
                bogus: 1,
              } as never),
            ),
          ),
        ),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some((diag) => diag.code === "unknown-prop"),
    );

    const badChildDoc = await expandDocument(
      createElement(
        Deck,
        null,
        createElement(
          SlideMaster,
          { id: "m-rej" },
          createElement(SlideLayout, { layout: validLayout }),
        ),
        createElement(
          Slide,
          { id: "with-child", layout: validLayout },
          createElement(
            "placeholder" as never,
            { placeholder: "content" },
            createElement("shape" as never, {
              style: {
                position: "absolute",
                left: 0,
                top: 0,
                width: 20,
                height: 20,
              },
            }),
          ),
        ),
      ),
    );
    await assert.rejects(
      async () => resolveDocument(badChildDoc),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics.some((diag) => diag.code === "invalid-structure"),
    );
  });
});
