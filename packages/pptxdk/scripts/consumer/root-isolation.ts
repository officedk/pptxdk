import assert from "node:assert/strict";
import { registerHooks } from "node:module";

// Authoring factories, schemas and read-only queries can be used before selecting a stage.
const authorFile =
  /^(?:[^/]+-declaration|notes-schemas|placeholder-schemas|print-header-footer-schema|motion-query|transition-api)\.[jt]s$/u;
const loaded = new Set<string>();
const hook = registerHooks({
  load(url, context, nextLoad) {
    const path = /\/capabilities\/([^/]+)\/(.+)$/u.exec(url);
    if (
      path?.[1] &&
      path[2] &&
      path[1] !== "shared" &&
      !authorFile.test(path[2])
    ) {
      loaded.add(path[1]);
    }
    return nextLoad(url, context);
  },
});
try {
  const root = await import("@officedk/pptxdk");
  const scenario = process.argv[2];
  assert.deepEqual([...loaded], []);
  assert(root.buildOptionsSchema.safeParse({ capabilities: [] }).success);
  if (scenario !== "import") {
    const { deck, slide, text } = await import("@officedk/pptxdk/vanilla");
    const page = slide({ id: "page" });
    const doc = deck({ width: 320, height: 180 }).append(page);
    if (scenario === "empty") {
      assert((await root.build(doc, { capabilities: [] })).pptx.length > 0);
      assert.deepEqual([...loaded], []);
    } else {
      assert.equal(scenario, "text");
      page.append(
        text("Selected", { id: "title", style: { width: 200, height: 50 } }),
      );
      const options = { capabilities: ["text", "text"] } as const;
      assert((await root.build(doc, options)).pptx.length > 0);
      const resolution = await root.resolve(doc, options);
      await root.emit(resolution);
      await (await import("@officedk/pptxdk/preview")).paint(resolution);
      assert.deepEqual([...loaded], ["text"]);
      const { officialCapabilityNames } =
        await import("@officedk/pptxdk/capabilities");
      await root.build(doc);
      assert.deepEqual([...loaded].sort(), [...officialCapabilityNames].sort());
    }
  }
} finally {
  hook.deregister();
}
