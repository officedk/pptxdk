import assert from "node:assert/strict";

import {
  BuildError,
  build,
  fade,
  motionSchedule,
  type CommonNode,
} from "@officedk/pptxdk";
import {
  Box,
  Cell,
  Chart,
  Deck,
  P,
  Row,
  Slide,
  Shape,
  SlideNumber,
  Span,
  Table,
  Text,
  expandDocument,
} from "@officedk/pptxdk/react";
import {
  box,
  deck,
  paragraph,
  shape,
  slide,
  slideNumber,
  span,
  text,
  type TextNode,
} from "@officedk/pptxdk/vanilla";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, unzipSync } from "fflate";
import { describe, it } from "vitest";

function slideXml(result: { readonly pptx: Uint8Array }, index = 1): string {
  return strFromU8(unzipSync(result.pptx)[`ppt/slides/slide${index}.xml`]!);
}

function textContent(node: CommonNode): string {
  return node.children
    .map((child) => ("text" in child ? child.text : ""))
    .join("");
}

function isText(node: CommonNode): node is TextNode {
  return node.kind === "text";
}

function authorId(document: CommonNode, id: string) {
  return document.query.get(id);
}

describe("scoped author ids", () => {
  it("looks up editable nodes through anonymous layers and edits them before the formal build", async () => {
    const titleNode = text("Draft heading", {
      id: "title",
      style: { position: "absolute", left: 0, top: 0, width: 600, height: 40 },
    });
    const document = deck({ width: 960, height: 540 }).append(
      slide({ id: "cover" }).append(
        box({ style: { display: "block", width: 800 } }).append(titleNode),
      ),
    );

    const slideQuery = authorId(document, "cover");
    const titleQuery = slideQuery.get("title");
    assert.equal(titleQuery.node, titleNode);
    assert.equal(slideQuery.getNode("title"), titleNode);
    assert.match(
      titleQuery.path,
      /^deck\/slide\[cover\]\/box\/text\[title\]$/u,
    );

    const title = slideQuery.getAs("title", isText);
    assert.equal(title, titleNode);
    title.content("Edited through the scoped query");

    const result = await build(document);
    assert.deepEqual((await validatePptx(result.pptx)).errors, []);
    assert.equal(result.report.slides[0]?.id, "cover");
    assert.equal(result.report.slides[0]?.authorId, "cover");
    const builtTitle = result.slide("cover").get("title");
    assert.equal(builtTitle.id, "title");
    assert.equal(builtTitle.text, "Edited through the scoped query");
    assert.match(slideXml(result), /Edited through the scoped query/u);
  });

  it("keeps anonymous layers transparent and stops at the next named scope", () => {
    const document = deck({ width: 960, height: 540 }).append(
      slide({ id: "scope" }).append(
        box().append(
          text("Anonymous title", {
            id: "title",
            style: {
              position: "absolute",
              left: 0,
              top: 0,
              width: 300,
              height: 30,
            },
          }),
        ),
        box({ id: "sidebar" }).append(
          text("Sidebar title", {
            id: "title",
            style: {
              position: "absolute",
              left: 0,
              top: 40,
              width: 300,
              height: 30,
            },
          }),
        ),
      ),
    );
    const slideQuery = authorId(document, "scope");
    assert.equal(
      textContent(slideQuery.getAs("title", isText)),
      "Anonymous title",
    );
    assert.equal(
      textContent(slideQuery.get("sidebar").getAs("title", isText)),
      "Sidebar title",
    );
    assert.throws(
      () => slideQuery.get("sidebar").get("missing"),
      (error: unknown) => {
        assert.equal((error as { code?: string }).code, "missing-id");
        return true;
      },
    );
    assert.throws(
      () =>
        slideQuery
          .get("sidebar")
          .getAs(
            "title",
            (node): node is CommonNode<"image"> => node.kind === "image",
          ),
      (error: unknown) => {
        assert.equal((error as { code?: string }).code, "type-mismatch");
        return true;
      },
    );
  });

  it("builds P, Span, and SlideNumber author ids through the shared rich text parser", async () => {
    const document = deck({ width: 480, height: 270 }).append(
      slide({ id: "rich" }).append(
        text(
          paragraph("Body", {
            id: "body",
            style: { align: "center", fontSize: 18 },
          }),
          paragraph(
            [
              span("Bold", {
                id: "emphasis",
                style: { fontWeight: "bold", color: "#C00000" },
              }),
              slideNumber({ id: "page-number" }),
            ],
            { id: "footer", style: { spacingAfter: 6 } },
          ),
        )
          .set({ id: "copy" })
          .style({
            position: "absolute",
            left: 10,
            top: 10,
            width: 300,
            height: 80,
          }),
      ),
    );

    const copy = document.query.get("rich").get("copy");
    assert.equal(copy.get("body").node.kind, "paragraph");
    assert.equal(copy.get("footer").get("emphasis").node.kind, "span");
    assert.equal(
      copy.get("footer").get("page-number").node.kind,
      "slide-number",
    );

    const result = await build(document);
    const validation = await validatePptx(result.pptx);
    assert.deepEqual(validation.errors, []);
    const richText = validation.slides[0]?.objects.find(
      ({ text: value }) => value !== undefined,
    )?.text;
    assert.equal(richText?.text, "Body\nBold1");
    assert.equal(richText?.paragraphs[0]?.alignment, "ctr");
    assert.equal(richText?.paragraphs[0]?.runs[0]?.fontSizePt, 13.5);
    assert.equal(richText?.paragraphs[1]?.runs[0]?.bold, true);
    assert.equal(richText?.paragraphs[1]?.runs[0]?.color, "#C00000");
    assert.equal(richText?.paragraphs[1]?.spacingAfterPoints, 4.5);
    assert.equal(richText?.paragraphs[1]?.runs[1]?.field, "slidenum");
    assert.equal(richText?.paragraphs[1]?.runs[1]?.text, "1");
    assert.equal(result.slide("rich").get("copy").text, "Body\nBold1");
  });

  it("expands JSX rich text author ids into the same formal build", async () => {
    const expanded = await expandDocument(
      <Deck width={480} height={270}>
        <Slide id="jsx-rich">
          <Text
            id="copy"
            style={{
              position: "absolute",
              left: 10,
              top: 10,
              width: 300,
              height: 80,
            }}
          >
            <P id="body" style={{ align: "center", fontSize: 18 }}>
              Body
            </P>
            <P id="footer">
              <Span id="emphasis" style={{ fontWeight: "bold" }}>
                Bold
              </Span>
              <SlideNumber id="page-number" />
            </P>
          </Text>
        </Slide>
      </Deck>,
    );
    const copy = expanded.query.get("jsx-rich").get("copy");
    assert.equal(copy.get("body").node.kind, "paragraph");
    assert.equal(copy.get("footer").get("emphasis").node.kind, "span");
    assert.equal(
      copy.get("footer").get("page-number").node.kind,
      "slide-number",
    );

    const result = await build(expanded);
    const validation = await validatePptx(result.pptx);
    assert.deepEqual(validation.errors, []);
    const richText = validation.slides[0]?.objects.find(
      ({ text: value }) => value !== undefined,
    )?.text;
    assert.equal(richText?.text, "Body\nBold1");
    assert.equal(richText?.paragraphs[0]?.alignment, "ctr");
    assert.equal(richText?.paragraphs[1]?.runs[0]?.bold, true);
    assert.equal(richText?.paragraphs[1]?.runs[1]?.field, "slidenum");
    assert.equal(result.slide("jsx-rich").get("copy").text, "Body\nBold1");
    assert.match(slideXml(result), /type="slidenum"/u);
  });

  it("validates rich text author ids in their named scopes", async () => {
    const duplicatedParagraph = deck({ width: 480, height: 270 }).append(
      slide({ id: "duplicate-paragraph" }).append(
        text(
          paragraph("First", { id: "same" }),
          paragraph("Second", { id: "same" }),
        ).style({
          position: "absolute",
          left: 0,
          top: 0,
          width: 240,
          height: 60,
        }),
      ),
    );
    await assert.rejects(build(duplicatedParagraph), (error: unknown) => {
      assert.ok(error instanceof BuildError);
      assert.ok(error.diagnostics.some(({ code }) => code === "duplicate-id"));
      return true;
    });

    const duplicatedSpan = deck({ width: 480, height: 270 }).append(
      slide({ id: "duplicate-span" }).append(
        text(
          paragraph([
            span("First", { id: "same" }),
            span("Second", { id: "same" }),
          ]),
        ).style({
          position: "absolute",
          left: 0,
          top: 0,
          width: 240,
          height: 30,
        }),
      ),
    );
    await assert.rejects(build(duplicatedSpan), (error: unknown) => {
      assert.ok(error instanceof BuildError);
      assert.ok(error.diagnostics.some(({ code }) => code === "duplicate-id"));
      return true;
    });

    const scoped = deck({ width: 480, height: 270 }).append(
      slide({ id: "scoped-rich" }).append(
        text(
          paragraph(["Left", span("L", { id: "part" })], { id: "left" }),
          paragraph(["Right", span("R", { id: "part" })], { id: "right" }),
          paragraph("Anonymous"),
        )
          .set({ id: "copy" })
          .style({
            position: "absolute",
            left: 0,
            top: 0,
            width: 240,
            height: 90,
          }),
      ),
    );
    const result = await build(scoped);
    assert.deepEqual((await validatePptx(result.pptx)).errors, []);
    assert.equal(
      result.slide("scoped-rich").get("copy").text,
      "LeftL\nRightR\nAnonymous",
    );
  });

  it("keeps unknown rich text parameter diagnostics", async () => {
    for (const [label, node] of [
      ["paragraph", paragraph("Body").set({ mystery: true } as never)],
      ["span", span("Body").set({ mystery: true } as never)],
    ] as const) {
      const document = deck({ width: 320, height: 180 }).append(
        slide({ id: "unknown-rich" }).append(
          text(node).style({
            position: "absolute",
            left: 0,
            top: 0,
            width: 240,
            height: 40,
          }),
        ),
      );
      await assert.rejects(build(document), (error: unknown) => {
        assert.ok(error instanceof BuildError);
        const diag = error.diagnostics.find(
          ({ code }) => code === "unknown-prop",
        );
        assert.equal(diag?.field, "mystery", label);
        assert.equal(
          diag?.path,
          `deck/slide[unknown-rich]/text[1]/${label}[1]`,
          label,
        );
        return true;
      });
    }
  });

  it("rejects duplicate ids in one scope while allowing reuse across named scopes", async () => {
    const duplicated = deck({ width: 960, height: 540 }).append(
      slide({ id: "duplicates" }).append(
        text("First", {
          id: "same",
          style: {
            position: "absolute",
            left: 0,
            top: 0,
            width: 100,
            height: 20,
          },
        }),
        text("Second", {
          id: "same",
          style: {
            position: "absolute",
            left: 0,
            top: 30,
            width: 100,
            height: 20,
          },
        }),
      ),
    );
    assert.throws(
      () => authorId(duplicated, "duplicates").get("same"),
      (error: unknown) => {
        assert.equal((error as { code?: string }).code, "ambiguous-id");
        return true;
      },
    );
    await assert.rejects(build(duplicated), (error: unknown) => {
      assert.ok(error instanceof BuildError);
      assert.ok(error.diagnostics.some(({ code }) => code === "duplicate-id"));
      return true;
    });

    const independent = deck({ width: 960, height: 540 }).append(
      slide({ id: "independent" }).append(
        box({ id: "left" }).append(
          text("Left", {
            id: "title",
            style: {
              position: "absolute",
              left: 0,
              top: 0,
              width: 100,
              height: 20,
            },
          }),
        ),
        box({ id: "right" }).append(
          text("Right", {
            id: "title",
            style: {
              position: "absolute",
              left: 0,
              top: 30,
              width: 100,
              height: 20,
            },
          }),
        ),
      ),
    );
    const result = await build(independent);
    assert.deepEqual((await validatePptx(result.pptx)).errors, []);
    assert.equal(
      result.slide("independent").get("left").get("title").text,
      "Left",
    );
    assert.equal(
      result.slide("independent").get("right").get("title").text,
      "Right",
    );
  });

  it("expands real React components and reuses internal names across instances", async () => {
    function Card({ caption }: { readonly caption: string }) {
      return (
        <Text
          id="title"
          style={{
            position: "absolute",
            left: 0,
            top: 0,
            width: 180,
            height: 30,
            fontSize: 16,
          }}
        >
          {caption}
        </Text>
      );
    }

    const expanded = await expandDocument(
      <Deck width={960} height={540}>
        <Slide id="instances">
          <Box id="left">
            <Card caption="Left card" />
          </Box>
          <Box id="right">
            <Card caption="Right card" />
          </Box>
        </Slide>
      </Deck>,
    );
    const slideQuery = expanded.query.get("instances");
    const leftTitle = slideQuery.get("left").getAs("title", isText);
    const rightTitle = slideQuery.get("right").getAs("title", isText);
    assert.equal(textContent(leftTitle), "Left card");
    assert.equal(textContent(rightTitle), "Right card");
    assert.notEqual(leftTitle, rightTitle);
    leftTitle.content("Edited left card");

    const result = await build(expanded);
    assert.deepEqual((await validatePptx(result.pptx)).errors, []);
    assert.deepEqual(
      result.report.slides[0]?.objects.map(({ text: value }) => value),
      ["Edited left card", "Right card"],
    );
    assert.equal(result.report.slides[0]?.objects[0]?.authorId, "title");
    assert.match(slideXml(result), /Edited left card/u);
  });

  it("keeps node identity while a move changes the query path, and freezes build observations", async () => {
    const moved = text("Before move", {
      id: "moved",
      style: { position: "absolute", left: 0, top: 0, width: 160, height: 30 },
    });
    const source = box({ id: "source" }).append(moved);
    const target = box({ id: "target" });
    const document = deck({ width: 960, height: 540 }).append(
      slide({ id: "first" }).append(source),
      slide({ id: "second" }).append(target),
    );
    const first = await build(document);
    const firstLocator = first.slide("first").get("source").get("moved");
    const firstText = firstLocator.text;
    const firstId = firstLocator.id;
    const beforePath = authorId(document, "first")
      .get("source")
      .get("moved").path;

    moved.moveTo(target);
    assert.equal(
      authorId(document, "second").get("target").get("moved").node,
      moved,
    );
    const afterPath = authorId(document, "second")
      .get("target")
      .get("moved").path;
    assert.notEqual(afterPath, beforePath);
    assert.throws(
      () => authorId(document, "first").get("source").get("moved"),
      (error: unknown) => {
        assert.equal((error as { code?: string }).code, "missing-id");
        return true;
      },
    );

    moved.content("After move");
    const second = await build(document);
    assert.equal(
      second.slide("second").get("target").get("moved").text,
      "After move",
    );
    assert.equal(firstText, "Before move");
    assert.equal(firstId, "moved");
    assert.equal(
      first.slide("first").get("source").get("moved").text,
      "Before move",
    );
    assert.ok(
      first.report.slides[0]?.objects.some(
        ({ authorId: value }) => value === "moved",
      ),
    );
    assert.ok(
      first.report.slides[1]?.objects.every(
        ({ authorId: value }) => value !== "moved",
      ),
    );

    moved.remove();
    assert.throws(
      () => authorId(document, "second").get("target").get("moved"),
      (error: unknown) => {
        assert.equal((error as { code?: string }).code, "missing-id");
        return true;
      },
    );
    const third = await build(document);
    assert.ok(
      third.report.slides.every(({ objects }) =>
        objects.every(({ authorId: value }) => value !== "moved"),
      ),
    );
  });

  it("does not derive Morph or React key behavior from equal author ids", async () => {
    function RepeatedLabels() {
      return (
        <>
          {["first", "second"].map((label) => (
            <Box id={`box-${label}`} key={label}>
              <Shape
                id="shared"
                style={{
                  position: "absolute",
                  left: 0,
                  top: 0,
                  width: 80,
                  height: 30,
                }}
              >
                {label}
              </Shape>
            </Box>
          ))}
        </>
      );
    }

    const expanded = await expandDocument(
      <Deck width={960} height={540}>
        <Slide id="keys">
          <RepeatedLabels />
        </Slide>
      </Deck>,
    );
    const slideQuery = expanded.query.get("keys");
    assert.equal(
      textContent(slideQuery.get("box-first").get("shared").node),
      "first",
    );
    assert.equal(
      textContent(slideQuery.get("box-second").get("shared").node),
      "second",
    );

    const result = await build(expanded);
    assert.deepEqual((await validatePptx(result.pptx)).errors, []);
    const shared = result.report.slides[0]?.objects.filter(
      ({ authorId }) => authorId === "shared",
    );
    assert.equal(shared?.length, 2);
    assert.equal(new Set(shared?.map(({ id }) => id)).size, 2);
    assert.ok(shared?.every(({ name }) => !name.startsWith("!!morph-")));
    assert.equal(result.report.slides[0]?.capabilities?.transition, undefined);
    assert.throws(
      () => result.slide("missing"),
      (error: unknown) => {
        assert.equal((error as { code?: string }).code, "missing-slide");
        return true;
      },
    );
  });

  it("carries author ids through chart objects and table parts", async () => {
    const result = await build(
      <Deck width={480} height={270}>
        <Slide id="parts">
          <Chart
            id="sales"
            style={{
              position: "absolute",
              left: 10,
              top: 10,
              width: 200,
              height: 120,
            }}
            groups={[
              {
                kind: "column",
                data: { kind: "shared-categories", categories: ["Q1"] },
                series: [{ name: "Bookings", values: [4] }],
              },
            ]}
          />
          <Table
            id="grid"
            columns={[120]}
            style={{
              position: "absolute",
              left: 10,
              top: 140,
              fontSize: 12,
            }}
          >
            <Row id="row" style={{ height: 24 }}>
              <Cell id="cell">Booked</Cell>
            </Row>
          </Table>
        </Slide>
      </Deck>,
    );
    const slide = result.slide("parts");
    assert.equal(slide.get("sales").id, "sales");
    const row = slide.get("grid").get("row");
    assert.equal(row.id, "row");
    assert.equal(row.get("cell").id, "cell");
    assert.equal(row.get("cell").text, "Booked");
    assert.ok(
      result.report.slides[0]?.objects.some(
        ({ authorId }) => authorId === "sales",
      ),
    );
  });

  it("carries scoped author ids into formal motion observations", async () => {
    const result = await build(
      <Deck width={320} height={180}>
        <Slide id="motion-ids">
          <Shape
            id="entrance"
            style={{
              position: "absolute",
              left: 0,
              top: 0,
              width: 20,
              height: 20,
            }}
            enter={fade({ duration: 100 })}
          />
        </Slide>
      </Deck>,
    );
    const motion = motionSchedule(result.slide("motion-ids"));
    const effect = motion?.steps[0]?.effects[0];
    assert.equal(effect?.target.authorId, "entrance");
    assert.equal(effect?.target.id, result.report.slides[0]?.objects[0]?.id);
  });

  it("matches React expansion and command authoring through the same formal build", async () => {
    const commandDocument = deck({ width: 320, height: 180 }).append(
      slide({ id: "same-intent" }).append(
        shape("Same intent", {
          id: "badge",
          style: {
            position: "absolute",
            left: 10,
            top: 10,
            width: 120,
            height: 40,
          },
        }),
      ),
    );
    const commandResult = await build(commandDocument);

    const reactResult = await build(
      <Deck width={320} height={180}>
        <Slide id="same-intent">
          <Shape
            id="badge"
            style={{
              position: "absolute",
              left: 10,
              top: 10,
              width: 120,
              height: 40,
            }}
          >
            Same intent
          </Shape>
        </Slide>
      </Deck>,
    );
    const reactObject = reactResult.report.slides[0]?.objects[0];
    const commandObject = commandResult.report.slides[0]?.objects[0];
    assert.equal(reactObject?.authorId, "badge");
    assert.equal(commandObject?.authorId, "badge");
    assert.equal(reactObject?.text, commandObject?.text);
    assert.deepEqual(reactObject?.box, commandObject?.box);
    assert.deepEqual(
      commandResult.slide("same-intent").get("badge").box,
      reactResult.slide("same-intent").get("badge").box,
    );
    assert.deepEqual((await validatePptx(reactResult.pptx)).errors, []);
    assert.deepEqual((await validatePptx(commandResult.pptx)).errors, []);
  });
});
