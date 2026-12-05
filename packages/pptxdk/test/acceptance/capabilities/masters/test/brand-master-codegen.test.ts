import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import { documentCapabilities } from "@pptxdk/core";
import {
  deck,
  defineSlideLayout,
  font,
  image,
  slide,
  slideLayout,
  slideMaster,
  text,
} from "@pptxdk/core/document";
import { defineTheme } from "@pptxdk/core/kernel";
import { createCodegen } from "@pptxdk/core/stages";
import { encodePng } from "@pptxdk/preview/png";
import { createElement } from "react";
import { describe, it } from "vitest";

import {
  Deck,
  Slide,
  SlideLayout,
  SlideMaster,
  expandDocument,
} from "../../../adapters.ts";
import { Image } from "../../../adapters.ts";
import { Text } from "../../../adapters.ts";

const generateSource = createCodegen(documentCapabilities);

function readEntrySource(
  files: Readonly<Record<string, string | Uint8Array>>,
  entry: string,
): string {
  const value = files[entry];
  if (typeof value !== "string") {
    throw new Error(`Expected string entry file ${entry}`);
  }
  return value;
}

const jostRegularBytes = new Uint8Array(
  readFileSync(
    new URL("../../../../assets/fonts/Jost-400-Book.ttf", import.meta.url),
  ),
);

function createBrandBadgePng(): Uint8Array {
  const png = { width: 32, height: 16, data: new Uint8Array(32 * 16 * 4) };
  for (let y = 0; y < png.height; y += 1) {
    for (let x = 0; x < png.width; x += 1) {
      png.data.set(
        x < 16 ? [29, 78, 216, 255] : [15, 23, 42, 255],
        (y * png.width + x) * 4,
      );
    }
  }
  return encodePng(png);
}

describe("brand master capability codegen", () => {
  it("generates vanilla & react sources for direct dual-author brand masters with embedded image & font assets, background, footer, shared objects, and idle layout", async () => {
    const logoPng = createBrandBadgePng();
    const jostFont = font("Jost*", [{ weight: 400, data: jostRegularBytes }]);
    const brandTheme = defineTheme({
      name: "Apex Brand",
      colors: {
        accent1: "#1D4ED8",
      },
      fonts: { major: jostFont, minor: jostFont },
    });

    const heroLayout = defineSlideLayout({
      id: "hero",
      name: "Hero",
      type: "title",
      preserve: true,
      headerFooter: { dateTime: false, footer: true, slideNumber: true },
      footerPlaceholders: {
        footer: { text: "Apex Internal", style: { fontSize: "10pt" } },
      },
      placeholders: {
        title: {
          type: "ctrTitle",
          style: {
            position: "absolute",
            left: 64,
            top: 88,
            width: 832,
            height: 80,
            fontSize: "32pt",
            color: "#0F172A",
          },
        },
        subtitle: {
          type: "subTitle",
          idx: 1,
          style: {
            position: "absolute",
            left: 64,
            top: 192,
            width: 832,
            height: 120,
          },
        },
      },
    });

    const idleAgendaLayout = defineSlideLayout({
      id: "agenda-idle",
      name: "Agenda Idle",
      type: "obj",
      preserve: true,
      placeholders: {
        title: {
          type: "title",
          style: {
            position: "absolute",
            left: 64,
            top: 56,
            width: 832,
            height: 64,
            fontSize: "24pt",
            color: "#1D4ED8",
          },
        },
        body: {
          type: "body",
          idx: 1,
          style: {
            position: "absolute",
            left: 64,
            top: 144,
            width: 832,
            height: 280,
          },
        },
      },
    });

    const vanillaDoc = deck({
      width: 960,
      height: 540,
      theme: brandTheme,
    }).append(
      slideMaster({
        id: "apex-master",
        name: "Apex Master",
        theme: brandTheme,
        style: { background: "#F8FAFC" },
        headerFooter: { dateTime: false, footer: true, slideNumber: true },
        footerPlaceholders: {
          footer: { text: "Apex Internal" },
          slideNumber: { idx: 4 },
        },
      }).append(
        image({
          src: logoPng,
          id: "brand-logo",
          name: "Brand Logo",
          style: {
            position: "absolute",
            left: 24,
            top: 16,
            width: 64,
            height: 32,
          },
        }),
        text("APEX", {
          id: "brand-wordmark",
          name: "Brand Wordmark",
          style: {
            position: "absolute",
            left: 96,
            top: 16,
            width: 140,
            height: 32,
            fontSize: "14pt",
            color: "#1D4ED8",
          },
        }),
        slideLayout(heroLayout),
        slideLayout(idleAgendaLayout),
      ),
      slide({
        id: "s-inherited",
        layout: heroLayout,
        footer: "Apex Internal",
        slideNumber: true,
      }).append(
        text("Inherited Headline", { placeholder: "title" }),
        text("Layout-driven size", { placeholder: "subtitle" }),
      ),
      slide({
        id: "s-explicit",
        layout: heroLayout,
        footer: "Apex Internal",
        slideNumber: true,
      }).append(
        text("Locked Headline", {
          placeholder: "title",
          style: { fontSize: "32pt" },
        }),
        text("Equal explicit size", { placeholder: "subtitle" }),
      ),
    );

    const reactDoc = await expandDocument(
      createElement(
        Deck,
        { width: 960, height: 540, theme: brandTheme },
        createElement(
          SlideMaster,
          {
            id: "apex-master",
            name: "Apex Master",
            theme: brandTheme,
            style: { background: "#F8FAFC" },
            headerFooter: { dateTime: false, footer: true, slideNumber: true },
            footerPlaceholders: {
              footer: { text: "Apex Internal" },
              slideNumber: { idx: 4 },
            },
          },
          createElement(Image, {
            id: "brand-logo",
            name: "Brand Logo",
            src: logoPng,
            style: {
              position: "absolute",
              left: 24,
              top: 16,
              width: 64,
              height: 32,
            },
          }),
          createElement(
            Text,
            {
              id: "brand-wordmark",
              name: "Brand Wordmark",
              style: {
                position: "absolute",
                left: 96,
                top: 16,
                width: 140,
                height: 32,
                fontSize: "14pt",
                color: "#1D4ED8",
              },
            },
            "APEX",
          ),
          createElement(SlideLayout, { layout: heroLayout }),
          createElement(SlideLayout, { layout: idleAgendaLayout }),
        ),
        createElement(
          Slide,
          {
            id: "s-inherited",
            layout: heroLayout,
            footer: "Apex Internal",
            slideNumber: true,
          },
          createElement(Text, { placeholder: "title" }, "Inherited Headline"),
          createElement(
            Text,
            { placeholder: "subtitle" },
            "Layout-driven size",
          ),
        ),
        createElement(
          Slide,
          {
            id: "s-explicit",
            layout: heroLayout,
            footer: "Apex Internal",
            slideNumber: true,
          },
          createElement(
            Text,
            { placeholder: "title", style: { fontSize: "32pt" } },
            "Locked Headline",
          ),
          createElement(
            Text,
            { placeholder: "subtitle" },
            "Equal explicit size",
          ),
        ),
      ),
    );

    for (const [label, doc] of [
      ["vanilla-author", vanillaDoc],
      ["react-author", reactDoc],
    ] as const) {
      const van = generateSource(doc, { target: "vanilla" });
      const react = generateSource(doc, { target: "react" });
      for (const res of [van, react]) {
        const assetPaths = Object.keys(res.files).filter((k) =>
          k.startsWith("assets/"),
        );
        assert.equal(
          assetPaths.some((p) => p.endsWith(".png")),
          true,
          `${label} -> ${res.target} must emit embedded PNG asset`,
        );
        assert.equal(
          assetPaths.some((p) => p.endsWith(".ttf")),
          true,
          `${label} -> ${res.target} must emit embedded TTF font asset`,
        );
        const src = readEntrySource(res.files, res.entry);
        assert.match(src, /background[:=]/u);
        assert.match(src, /Brand Logo/u);
        assert.match(src, /Brand Wordmark/u);
        assert.match(src, /Agenda Idle/u);
        assert.match(src, /Locked Headline/u);
        assert.match(src, /fontSize:\s*"32pt"/u);
      }
    }
  });
});
