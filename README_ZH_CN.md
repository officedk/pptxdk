<p align="center">
  <img src="resources/logo.svg" alt="pptxdk" width="160">
</p>

<p align="center"><strong>pptxdk</strong> · 面向 Agent 与开发者的 <code>code-first</code> 原生 PPTX 工具包</p>

<p align="center">
  <a href="https://www.npmjs.com/package/@officedk/pptxdk"><img src="https://img.shields.io/npm/v/%40officedk%2Fpptxdk" alt="npm 版本"></a>
  <a href="https://www.npmjs.com/package/@officedk/pptxdk"><img src="https://img.shields.io/npm/dm/%40officedk%2Fpptxdk" alt="npm 月下载量"></a>
  <a href="https://github.com/officedk/pptxdk/actions/workflows/check.yml"><img src="https://img.shields.io/github/actions/workflow/status/officedk/pptxdk/check.yml?branch=main&label=CI" alt="CI 状态"></a>
  <a href="https://www.npmjs.com/package/@officedk/pptxdk"><img src="https://img.shields.io/node/v/%40officedk%2Fpptxdk" alt="Node.js 版本"></a>
  <a href="LICENSE"><img src="https://img.shields.io/github/license/officedk/pptxdk" alt="开源协议"></a>
</p>

<p align="center"><a href="README.md">English</a> | 简体中文</p>

<p align="center">
  <img src="resources/example-slides.png" alt="aether-link、deepseek-systems 示例文稿与原生二维图表的无头渲染拼图">
</p>

## pptxdk 出现的背景

以 Claude [pptx skill](https://github.com/anthropics/skills/blob/main/skills/pptx/SKILL.md) 和 PPT Master 为代表的 `code-first` PPTX 制作流程，在代码愈发“不值钱”的当下逐渐成为主流。Agent 和人类开发者都可以经由 [PptxGenJS](https://github.com/gitbrent/PptxGenJS) 这类中间 API，用自己熟悉的 TS / JS 语言直接编写并导出原生可编辑的 `.pptx` 文件。

## pptxdk 解决的问题

在上述大背景下，`pptxdk` 通过引入：

- 原生 `pptx <-> 代码` 双向转换
- 原生无头渲染
- 类似 CSS 的可选布局引擎
- React / Vanilla TS API

来解决如今 AI PPT 乃至整个 PPTX 用户生态中存在的以下问题：

- Claude `pptx skill` 依赖 `LibreOffice -> PDF -> PNG` 实现 Agent 的 PPTX 开发闭环，笨重且反馈循环太慢
- PPT Master 选择用 SVG 承担 IR 的职责，虽可以提高保真度和自由度，但锁定了 Agent 作为消费者，且现实更多是：只有少数时候我们需要用自由几何布局来体现“设计感”，而大部分时候我们需要元素自行布局来省去反复调整绝对坐标带来的推理成本
- 人类很多时候还是要微调或大修 Agent 做好的 PPT，这之后如何将修改过的 PPT 重新还给 Agent 来修改？我想将我目前的所有手写 PPT 文件都转换为代码来维护，难道要让 Agent 一个个用 PptxGenJS 还原吗？`pptxdk` 通过支持 `PPTX -> 代码` 的转换来消除这类摩擦
- PPTX 的复用机制只支持到母版级别，且使用起来相对复杂；相比之下 `code-first` 的 `pptxdk` 可以实现与 Web 技术栈相同的组件级别复用，因此需要制作大量 PPT 的用户可以维护自己的组件库确保跨文稿的风格一致性
- PPTX 的动态特性很少，很难实现“通过动态数据生成 PPT”这样的需求，而通过 `pptxdk` 编写和维护 PPT 则可以[轻易满足此需求](examples/deepseek-systems/src/pages/github-projects.tsx)并自带最高的自由度
- 作为程序员我就是不喜欢用一个拖动式的 UI 来做 PPT，觉得它费时费力怎么办？`pptxdk` 让我用更熟悉的 React API 维护 PPT，十分省心

## 快速上手

核心跨端入口（`@officedk/pptxdk`、`@officedk/pptxdk/react`、`@officedk/pptxdk/vanilla`、`@officedk/pptxdk/preview`）是纯内存、符合标准 Web API 的模块，可在**现代浏览器（主线程与 Web Worker）和 Node.js `>= 24.11.0`** 中运行，不依赖任何 Node 内置模块，也不随附字体文件：

- 图片、音频、视频和字体二进制均接收 `Uint8Array`（外链媒体使用 `{ externalUrl }`）；`options.fonts` 可传入显式 `Font` 值，或传入按需拉取字体字节的异步 `FontProvider`。
- `preview` 与 `paint` 输出字形已转为 `<path>`、位图已内联的自包含矢量 `svg`（`pages[i].svg`）。
- `codegen(document, { target, runtime })` 支持 `runtime: "node"`（默认）和 `runtime: "web"`；文稿包含内嵌二进制资产时，`"web"` 模式生成平台中立的 `deck.ts` / `deck.tsx` 与通过标准 `fetch(new URL(..., import.meta.url))` 加载资产的 `assets.ts`。

`@officedk/pptxdk/node` 与 `pptxdk` CLI 作为 **Node.js `>= 24.11.0` 宿主便利层**：

- 自带离线 `Noto Sans SC` Regular / Bold（`bundledFonts`，在 Node 便利函数与 CLI 中默认挂载），并支持通过 `systemFonts`（`useSystemFonts: true` / `--use-system-fonts`）按需查询操作系统字体。
- 将自包含 SVG 预览光栅化为 PNG（`previewPng`、`paintPng`、`previewFromSource`），并提供本地源码加载（`resolveFromSource`、`buildFromSource`、`previewFromSource`）、`importPptxFile` 与 CLI（`build`、`preview`、`codegen --runtime node|web`）。

```bash
npm install @officedk/pptxdk
```

用 React API 编写 `deck.tsx`：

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

如果不使用 JSX，也可以用等价的 Vanilla TS API 编写 `deck.ts`：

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

在现代浏览器（主线程或 Web Worker）或 Node.js 中，搭配按需 `fetch` 字体字节的 `FontProvider` 运行纯内存 `build -> SVG 预览 -> importPptx -> codegen` 闭环：

```ts
import {
  build,
  codegen,
  importPptx,
  type FontProvider,
} from "@officedk/pptxdk";
import { preview } from "@officedk/pptxdk/preview";

import briefing from "./deck.ts";

export function createHttpFontProvider(baseUrl: string): FontProvider {
  return async ({ family, weight }, signal) => {
    if (family !== "Noto Sans SC") return undefined;
    const file =
      weight >= 700 ? "NotoSansSC-Bold.ttf" : "NotoSansSC-Regular.ttf";
    const response = await fetch(
      `${baseUrl}/${file}`,
      signal ? { signal } : undefined,
    );
    return response.ok
      ? new Uint8Array(await response.arrayBuffer())
      : undefined;
  };
}

export async function runBriefing(fontBaseUrl: string) {
  const fonts = [createHttpFontProvider(fontBaseUrl)];
  const { pptx } = await build(briefing, { fonts });
  const { pages } = await preview(briefing, { fonts });
  const svg = pages[0]!.svg!;

  const { document } = await importPptx(pptx);
  const { entry, files } = codegen(document, {
    target: "react",
    runtime: "web",
  });
  return { pptx, svg, entry, files };
}
```

也可以在 Node.js 中通过 CLI 跑通 `源码 -> PPTX / PNG -> 源码 -> PPTX` 闭环（`codegen --target` 支持 `react` 或 `vanilla`，`--runtime` 支持 `node` 或 `web`）：

```sh
npx pptxdk build deck.tsx -o briefing.pptx
npx pptxdk preview deck.tsx -o preview
npx pptxdk codegen briefing.pptx --target react --out-dir briefing-source
npx pptxdk build briefing-source/deck.tsx -o rebuilt.pptx
```

等价的 `@officedk/pptxdk/node` API 调用：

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

## 边界说明

- **无头预览与实机效果**：OOXML 标准没有规定像素级的渲染结果，PowerPoint、Keynote、WPS 在不同系统与字体环境下的字距和断行会有细微差异。内置 `preview` 用于开发期和 Agent 闭环的高速版面反馈，并非演示软件的像素级复刻；正式交付前建议在目标软件中打开确认。
- **自动布局只作用于构建期**：OOXML 本身没有 Flex / Grid 容器概念。源码里的 Block / Flex / Grid 会在构建时算出最终坐标，直接以绝对定位写入 `.pptx`；因此把 `.pptx` 经 `codegen` 转回代码时，得到的是绝对坐标节点，不会保留原有的弹性容器结构。

## 更多示例

想要更多示例用法，可以查看 [`examples`](examples) 目录下的示例包。
