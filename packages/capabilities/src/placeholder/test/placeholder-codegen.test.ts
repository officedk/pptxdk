import assert from "node:assert/strict";

import { documentCapabilities } from "@pptxdk/capabilities/all";
import {
  deck,
  defineSlideLayout,
  placeholder,
  slide,
  slideLayout,
  slideMaster,
} from "@pptxdk/capabilities/document";
import { Placeholder } from "@pptxdk/capabilities/placeholder-elements";
import { CodegenError, createCodegen } from "@pptxdk/codegen";
import { CommonContainer, CommonNode } from "@pptxdk/core/document";
import {
  Deck,
  Slide,
  SlideLayout,
  SlideMaster,
  expandDocument,
} from "@pptxdk/react";
import { createElement } from "react";
import { describe, it } from "vitest";

describe("placeholder capability codegen", () => {
  it("generates vanilla and react source for unpopulated slots bound by name", async () => {
    const contentLayout = defineSlideLayout({
      id: "content-layout",
      name: "Title and Content",
      type: "obj",
      placeholders: {
        content: {
          type: "content",
          idx: 1,
          hasCustomPrompt: true,
          style: {
            position: "absolute",
            left: 60,
            top: 120,
            width: 600,
            height: 300,
          },
        },
      },
    });
    const slotProps = {
      id: "ph-content",
      name: "Content Placeholder 1",
      placeholder: "content",
    };

    const vanillaDoc = deck({ width: 960, height: 540 }).append(
      slideMaster({ id: "m1" }).append(slideLayout(contentLayout)),
      slide({ id: "s1", layout: contentLayout }).append(placeholder(slotProps)),
    );
    const reactDoc = await expandDocument(
      createElement(
        Deck,
        { width: 960, height: 540 },
        createElement(
          SlideMaster,
          { id: "m1" },
          createElement(SlideLayout, { layout: contentLayout }),
        ),
        createElement(
          Slide,
          { id: "s1", layout: contentLayout },
          createElement(Placeholder, slotProps),
        ),
      ),
    );

    const generate = createCodegen(documentCapabilities);
    for (const doc of [vanillaDoc, reactDoc]) {
      const vanilla = generate(doc, { target: "vanilla" });
      const react = generate(doc, { target: "react" });
      const vanillaSource = vanilla.files[vanilla.entry] as string;
      const reactSource = react.files[react.entry] as string;
      assert.match(
        vanillaSource,
        /placeholder\(\s*\{\s*id:\s*"ph-content",\s*name:\s*"Content Placeholder 1",\s*placeholder:\s*"content",?\s*\},?\s*\)/u,
      );
      assert.match(
        reactSource,
        /<Placeholder\s+id="ph-content"\s+name="Content Placeholder 1"\s+placeholder="content"\s*\/>/u,
      );
      for (const source of [vanillaSource, reactSource]) {
        assert.match(source, /type:\s*"content"/u);
        assert.match(source, /hasCustomPrompt:\s*true/u);
        assert.doesNotMatch(source, /nativePlaceholder/u);
      }
    }
  });

  it("throws CodegenError with node path when placeholder has unsupported children", () => {
    const badPlaceholder = new CommonContainer("placeholder", "placeholder", {
      id: "bad-ph",
      placeholder: "content",
    });
    badPlaceholder.append(new CommonNode("text", "text", { id: "inner" }));
    const doc = deck({ width: 960, height: 540 }).append(
      slide({ id: "s1" }).append(badPlaceholder),
    );

    const generate = createCodegen(documentCapabilities);
    assert.throws(
      () => generate(doc, { target: "vanilla" }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "unexpressible-value" &&
        error.diagnostics[0]?.path === "deck/slide[s1]/placeholder[bad-ph]",
    );
  });
});
