<p align="center">
  <img src="resources/logo.svg" alt="pptxdk" width="160">
</p>

<p align="center"><strong>pptxdk</strong> · 用 TypeScript 和 React 制作可编辑的 PowerPoint 文稿，也能把改过的 PPTX 转回源码。</p>

<p align="center">
  <img src="resources/example-slides.png" alt="Aether-Link 与 DeepSeek Systems 示例选页，包括封面、多栏排版、图表、表格与技术架构图。">
</p>

## 为什么用代码做 PPT

有了 PptxGenJS 等工具，开发者和 Agent 可以直接用 JavaScript 生成可编辑的 PPTX。pptxdk 关心的是接下来的几轮修改。写代码的人要检查排版，做汇报的人要在 PowerPoint 里改稿，下一次更新时两边的工作都得接得上。

- **看一眼刚改的页面。** 以 Claude 的 PPTX Skill 为例，检查页面要通过 LibreOffice 导出 PDF，再转成 PNG。pptxdk 可以从源码直接绘制指定页面，在命令行即可生成预览图。
- **增删内容后重新排版。** PPT Master 用 SVG 作中间稿，方便 Agent 自由绘图。如果一页只是两栏文字，逐个指定坐标就很费心，改一行字还可能要挪动后面的对象。用 Flex 排列标题与正文，用 Grid 对齐多栏，需要精确定位的元素仍可单独指定坐标。
- **接着同事改过的 PPTX 往下写。** 同事在演示应用里改完，可以把文件交回来生成 TSX。以前手工制作的文稿也可以这样转成源码，省去逐页照着重做的工夫。
- **在多份文稿里复用一小块内容。** 母版适合统一整页版式。经常用到的图表卡片、指标栏或页脚还可以写成 React 组件，几份文稿共用同一份定义。
- **让数据更新带动页面更新。** 组件可以读取数据，再把它填进图表和表格。DeepSeek Systems 示例会读取 GitHub 项目数据，重新构建就能更新对应页面。[示例源码](examples/deepseek-systems/src/pages/github-projects.tsx)
- **用熟悉的编辑器做 PPT。** 如果拖动、对齐文本框总要花上不少时间，可以用 TSX 写文稿，像维护其他 React 代码一样查看差异、审阅改动。

### 开发时看预览，交付前看放映效果

静态预览适合核对内容、换行和间距。OOXML 没有规定每个像素该如何绘制，不同演示应用和字体环境下，同一行文字也可能换行。交付前请在实际放映的应用里打开 PPTX。需要留存审阅画面时，用该应用导出 PDF 或 PNG。

Flex 和 Grid 在构建时算出每个对象的位置和尺寸，写入 PPTX 的是演示应用能编辑的原生坐标。拖动文本框后再导入，生成的源码会保留文件中的位置。想让后续增删内容仍能自动排列，可以保留原来的布局组件，或在恢复的源码里重新组织布局。

## 做一页文稿，再把修改带回代码

准备 Node.js 24.11.0 或更高版本。在空目录执行 `npm init -y` 和 `npm install @officedk/pptxdk`，把下面的代码保存为 `deck.tsx`。例子使用 SDK 随附的中英文字体，标题和副标题各占一个可编辑的文本框。

```tsx
import { Deck, Slide, Text } from "@officedk/pptxdk/react";

export default function Briefing() {
  return (
    <Deck width={960} height={540}>
      <Slide
        id="briefing"
        background="#F2F5FA"
        style={{
          display: "flex",
          flexDirection: "column",
          justifyContent: "center",
          padding: 64,
          gap: 16,
        }}
      >
        <Text style={{ fontSize: 48, color: "#172B4D" }}>项目简报</Text>
        <Text style={{ fontSize: 28, color: "#315D83" }}>Project briefing</Text>
      </Slide>
    </Deck>
  );
}
```

逐行运行下面的命令。第一步生成 `briefing.pptx`，第二步把预览写入 `preview/page-01.png`。此时可以用 PowerPoint 打开 `briefing.pptx`，例如把标题改成“项目进展”，保存后再运行第三步。生成的源码入口是 `recovered/deck.tsx`，打开 `rebuilt.pptx` 就能继续编辑改过的标题。

```sh
npx pptxdk build deck.tsx --out briefing.pptx
npx pptxdk preview deck.tsx --out-dir preview
npx pptxdk codegen briefing.pptx --target react --out-dir recovered && npx pptxdk build recovered/deck.tsx --out rebuilt.pptx
```

### 在 Node.js 程序中做同样的事

构建和预览都接受同一份源码。把下面的代码保存为 `render.mjs`，在项目目录运行 `node render.mjs`。

```js
import { mkdir, writeFile } from "node:fs/promises";

import { buildFromSource, previewFromSource } from "@officedk/pptxdk/node";

const built = await buildFromSource("./deck.tsx");
await writeFile("briefing.pptx", built.pptx);
const { pages } = await previewFromSource("./deck.tsx");
const page = pages[0];
if (!page?.png) throw new Error("Preview failed", { cause: page?.errors });
await mkdir("preview", { recursive: true });
await writeFile("preview/page-01.png", page.png);
```

在演示应用里保存改动后，将下面的代码保存为 `recover.mjs` 并运行 `node recover.mjs`。导入报告会列出未能完整恢复的内容。生成源码时要把资源一起写出，保留相对路径。

```js
import { mkdir, writeFile } from "node:fs/promises";
import { dirname, join } from "node:path";

import { codegen } from "@officedk/pptxdk";
import { buildFromSource, importPptxFile } from "@officedk/pptxdk/node";

const { document, report } = await importPptxFile("./briefing.pptx");
console.log(report.diagnostics);
const { files, entry } = codegen(document, { target: "react" });
for (const [name, contents] of Object.entries(files)) {
  const path = join("recovered", name);
  await mkdir(dirname(path), { recursive: true });
  await writeFile(path, contents);
}
const rebuilt = await buildFromSource(join("recovered", entry));
await writeFile("rebuilt.pptx", rebuilt.pptx);
```

## 继续探索

- 看多页工程如何组合主题、版式、图表与表格，可以从深空光通信评审文稿读起。[Aether-Link](examples/aether-link/src/deck.tsx)
- 看技术架构图和数据驱动的页面如何共用组件，可以浏览另一套完整文稿。[DeepSeek Systems](examples/deepseek-systems/src/deck.tsx)

各入口均附 TypeScript 类型与接口注释。在编辑器中悬停查看参数，或跳转到相应声明。

| 公开入口                                                               | 用途                                               |
| ---------------------------------------------------------------------- | -------------------------------------------------- |
| [`@officedk/pptxdk`](packages/pptxdk/src/index.ts)                     | 构建内存中的文稿、从 PPTX 字节导入文稿、生成源码。 |
| [`@officedk/pptxdk/react`](packages/pptxdk/src/react.ts)               | 用 JSX 组件声明页面、文本、图表和表格。            |
| [`@officedk/pptxdk/vanilla`](packages/pptxdk/src/vanilla.ts)           | 用命令式 API 创建、查询和修改文稿。                |
| [`@officedk/pptxdk/node`](packages/pptxdk/src/node.ts)                 | 从本地源码构建或预览，读取本地 PPTX。              |
| [`@officedk/pptxdk/preview`](packages/pptxdk/src/preview.ts)           | 绘制静态预览，读取页面画面、对象几何和绘制错误。   |
| [`@officedk/pptxdk/capabilities`](packages/pptxdk/src/capabilities.ts) | 按需选择能力，组装求解、导入和源码生成接口。       |

`npx pptxdk --help` 列出所有命令。要看单个命令的参数，可运行 `npx pptxdk preview --help`。接入自动化工具时，用 `npx pptxdk --schema` 读取命令目录，用 `npx pptxdk preview --schema` 查看预览命令的机器可读契约。
