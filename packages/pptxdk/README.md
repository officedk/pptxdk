<p align="center">
  <img src="https://raw.githubusercontent.com/officedk/pptxdk/main/resources/logo.svg" alt="pptxdk" width="160">
</p>

<p align="center"><strong>pptxdk</strong> · A <code>code-first</code> native PPTX toolkit for Agents and developers</p>

<p align="center">
  <a href="https://www.npmjs.com/package/@officedk/pptxdk"><img src="https://img.shields.io/npm/v/%40officedk%2Fpptxdk" alt="npm version"></a>
  <a href="https://www.npmjs.com/package/@officedk/pptxdk"><img src="https://img.shields.io/npm/dm/%40officedk%2Fpptxdk" alt="npm downloads"></a>
  <a href="https://github.com/officedk/pptxdk/actions/workflows/check.yml"><img src="https://img.shields.io/github/actions/workflow/status/officedk/pptxdk/check.yml?branch=main&label=CI" alt="CI status"></a>
  <a href="https://www.npmjs.com/package/@officedk/pptxdk"><img src="https://img.shields.io/node/v/%40officedk%2Fpptxdk" alt="Node.js version"></a>
  <a href="https://github.com/officedk/pptxdk/blob/main/LICENSE"><img src="https://img.shields.io/github/license/officedk/pptxdk" alt="License"></a>
</p>

<p align="center">English | <a href="https://github.com/officedk/pptxdk/blob/main/README_ZH_CN.md">简体中文</a></p>

<p align="center">
  <img src="https://raw.githubusercontent.com/officedk/pptxdk/main/resources/example-slides.png" alt="Headless preview montage of the aether-link and deepseek-systems example decks and native 2D charts">
</p>

## Background

`Code-first` PPTX workflows—exemplified by Claude's [pptx skill](https://github.com/anthropics/skills/blob/main/skills/pptx/SKILL.md) and PPT Master—are becoming the norm as writing code gets cheaper by the day. Both Agents and human developers can already author and export editable `.pptx` files in TypeScript / JavaScript through intermediate APIs like [PptxGenJS](https://github.com/gitbrent/PptxGenJS).

## What pptxdk Solves

Against that backdrop, `pptxdk` introduces:

- Native `pptx <-> code` round-trip conversion
- Native headless rendering
- An optional CSS-like layout engine
- React / Vanilla TS APIs

to address concrete friction across AI PPT workflows and the broader PPTX ecosystem:

- Claude's `pptx skill` relies on a `LibreOffice -> PDF -> PNG` pipeline to close the Agent visual feedback loop—heavyweight and slow to iterate
- PPT Master uses SVG as its IR, trading for visual freedom at the cost of locking consumption to Agents; in practice, freeform geometry is only needed occasionally for bespoke visual flair, whereas most slides benefit from automatic layout that spares the reasoning cost of repeatedly tweaking absolute coordinates
- Humans still routinely tweak or overhaul Agent-generated slides in PowerPoint—how do you hand an edited `.pptx` back to an Agent for the next iteration? And if I want to migrate my existing hand-crafted `.pptx` decks into code, am I supposed to have an Agent reconstruct them slide by slide with PptxGenJS? `pptxdk` removes that friction with native `PPTX -> code` generation
- Native PPTX reuse stops at slide masters and layouts, which are tedious to author; a `code-first` workflow in `pptxdk` brings Web-style component reuse so teams producing decks at scale can maintain shared component libraries for cross-deck consistency
- Native PPTX offers almost no dynamic primitives for data-driven slide generation, whereas authoring in `pptxdk` is just TypeScript and React—[pulling live data into slides](https://github.com/officedk/pptxdk/blob/main/examples/deepseek-systems/src/pages/github-projects.tsx) comes naturally with full programmability
- If you are a programmer who simply dislikes dragging text boxes around a GUI, `pptxdk` lets you build and maintain slides with a familiar React API

## Quick Start

Runs in modern browsers or Node.js `>= 24.11.0` (the CLI and `@officedk/pptxdk/node` use the bundled `Noto Sans SC` font by default for out-of-the-box layout and PNG rendering).

```bash
npm install @officedk/pptxdk
```

Author `deck.tsx` with the React API:

```tsx
import { Box, Deck, Slide, Text } from "@officedk/pptxdk/react";

export default (
  <Deck width={960} height={540}>
    <Slide id="briefing" style={{ display: "flex", padding: 64 }}>
      <Box style={{ display: "flex", flexDirection: "column", gap: 12 }}>
        <Text style={{ fontSize: 36, fontWeight: 700 }}>项目简报</Text>
        <Text style={{ fontSize: 18, color: "#475569" }}>Project briefing</Text>
      </Box>
    </Slide>
  </Deck>
);
```

Or author an equivalent `deck.ts` without JSX using the Vanilla TS API:

```ts
import { box, deck, slide, text } from "@officedk/pptxdk/vanilla";

export default deck({ width: 960, height: 540 }).append(
  slide({ id: "briefing", style: { display: "flex", padding: 64 } }).append(
    box({
      style: { display: "flex", flexDirection: "column", gap: 12 },
    }).append(
      text("项目简报", { style: { fontSize: 36, fontWeight: 700 } }),
      text("Project briefing", { style: { fontSize: 18, color: "#475569" } }),
    ),
  ),
);
```

Run the `source -> PPTX / PNG -> source -> PPTX` loop via the CLI (`codegen --target` accepts `react` or `vanilla`; `--runtime` accepts `node` or `web`):

```sh
npx pptxdk build deck.tsx -o briefing.pptx
npx pptxdk preview deck.tsx -o preview
npx pptxdk codegen briefing.pptx --target react --out-dir briefing-source
npx pptxdk build briefing-source/deck.tsx -o rebuilt.pptx
```

Equivalent Node.js programmatic API calls:

```ts
import { mkdir, writeFile } from "node:fs/promises";

import { codegen } from "@officedk/pptxdk";
import {
  buildFromSource,
  importPptxFile,
  previewFromSource,
} from "@officedk/pptxdk/node";

const { pptx } = await buildFromSource("deck.tsx");
await writeFile("briefing.pptx", pptx);

const { pages } = await previewFromSource("deck.tsx");
await writeFile("page-01.png", pages[0]!.png!);

const { document } = await importPptxFile("briefing.pptx");
const { entry, files } = codegen(document, { target: "react" });
await mkdir("briefing-source", { recursive: true });
await writeFile(`briefing-source/${entry}`, files[entry]!);

const rebuilt = await buildFromSource(`briefing-source/${entry}`);
await writeFile("rebuilt.pptx", rebuilt.pptx);
```

In browsers or Web Workers, call the Node-free core entrypoints directly:

```ts
import {
  build,
  codegen,
  importPptx,
  type FontProvider,
} from "@officedk/pptxdk";
import { preview } from "@officedk/pptxdk/preview";

import briefing from "./deck.ts";

const fonts: FontProvider[] = [
  async ({ family, weight }, signal) => {
    if (family !== "Noto Sans SC") return undefined;
    const file =
      weight >= 700 ? "NotoSansSC-Bold.ttf" : "NotoSansSC-Regular.ttf";
    const res = await fetch(`/fonts/${file}`, signal ? { signal } : undefined);
    return res.ok ? new Uint8Array(await res.arrayBuffer()) : undefined;
  },
];

const { pptx } = await build(briefing, { fonts });
const { pages } = await preview(briefing, { fonts });
const svg = pages[0]!.svg!;

const { document } = await importPptx(pptx);
const { files } = codegen(document, { target: "react", runtime: "web" });
```

## Boundaries

- **Headless preview vs. target app rendering**: OOXML does not specify pixel-exact rasterization; glyph spacing and line breaks can vary slightly across PowerPoint, Keynote, and WPS on different OSes and font setups. Built-in `preview` gives fast layout feedback during development and Agent loops rather than a pixel-identical replica of every host—open the `.pptx` in your target presentation app before final delivery.
- **Auto-layout is build-time only**: OOXML has no Flex or Grid container concept. Block, Flex, and Grid styles compute final coordinates at build time and write absolute positions into `.pptx`; running `codegen` on a `.pptx` therefore produces absolute-positioned nodes rather than reconstructing the original flex or grid containers.

## More Examples

For more usage examples, check out the example packages under [`examples`](https://github.com/officedk/pptxdk/tree/main/examples).

## Links

- [pptxbench](https://github.com/officedk/pptxbench)
- [PptxGenJS](https://github.com/gitbrent/PptxGenJS)
- [Anthropic PPTX Skill](https://github.com/anthropics/skills/tree/main/skills/pptx)
- [PPT Master](https://github.com/hugohe3/ppt-master)
- [LINUX DO](https://linux.do/t/topic/3320739)
