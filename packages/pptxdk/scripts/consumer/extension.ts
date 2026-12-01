import assert from "node:assert/strict";

import { CommonNode, emit } from "@officedk/pptxdk";
import {
  createCodegen,
  createImporter,
  createResolver,
  selectCapabilities,
  type CapabilityModule,
} from "@officedk/pptxdk/capabilities";
import { deck, slide, text } from "@officedk/pptxdk/vanilla";

// A consumer-owned horizontal rule maps to a native connector when written to PowerPoint.
const rule = () => new CommonNode("rule", "rule");
const lineMechanism = {
  key: "rule",
  role: "canvas",
  emit: (id: number) => ({
    xml: `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="Rule"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>`,
  }),
  paint: () => ({ svg: '<path d="M0 0h100" stroke="black"/>' }),
  import: {
    target: "shape-tree",
    localName: "cxnSp",
    read: () => ({ node: rule() }),
  },
} as const;
const ruleModule: CapabilityModule = {
  declaration: "rule",
  bind: () => ({
    contract: { nativeKind: "cxnSp", layoutStyle: { width: 100, height: 1 } },
    resolve: ({ id }) => ({
      observation: { id, kind: "rule", name: "Rule" },
      extensions: [],
      emit: () => lineMechanism.emit(id),
      paint: lineMechanism.paint,
    }),
  }),
  mechanisms: [lineMechanism],
  codegen: {
    declarations: {
      rule: {
        emitVanilla: (
          _node: CommonNode,
          ctx: { useImport(symbol: string): string },
        ) => `${ctx.useImport("line")}({ name: "Rule" })`,
        emitReact: (
          _node: CommonNode,
          ctx: { useImport(symbol: string): string },
        ) => `<${ctx.useImport("Line")} name="Rule" />`,
      },
    },
  },
};

const modules = [...(await selectCapabilities(["text"])), ruleModule];
const resolve = createResolver(modules);
const read = createImporter(modules);
const generate = createCodegen(modules);

for (const title of ["January", "February"]) {
  const document = deck().append(
    slide({ id: title }).append(
      text(title, { style: { width: 100, height: 40 } }),
      rule(),
    ),
  );
  const resolution = await resolve(document);
  assert.deepEqual(
    resolution.report.slides[0]?.objects.map(({ kind }) => kind),
    ["text", "rule"],
  );
  const imported = await read((await emit(resolution)).pptx);
  const page = imported.document.children.find((node) => node.type === "slide");
  assert(page instanceof CommonNode);
  assert.deepEqual(
    page.children.map((node) => node.type),
    ["text", "rule"],
  );
  const generated = generate(imported.document, { target: "vanilla" });
  const source = generated.files[generated.entry];
  assert(typeof source === "string");
  assert.match(source, new RegExp(title, "u"));
  assert.match(source, /line\(\{ name: "Rule" \}\)/u);
}
