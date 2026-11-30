import assert from "node:assert/strict";

import {
  BuildError,
  build,
  codegen,
  importPptx,
  resolve,
} from "@officedk/pptxdk";
import { build as buildTrimmed } from "@officedk/pptxdk/build";
import { paint } from "@officedk/pptxdk/preview";
import {
  Box,
  Comment,
  Deck,
  Group,
  MotionScope,
  Notes,
  Slide,
  SlideLayout,
  SlideMaster,
  Span,
  Step,
  useMotionScope,
} from "@officedk/pptxdk/react";
import { comment, deck, slide } from "@officedk/pptxdk/vanilla";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { it } from "vitest";

it("builds page-affiliated comments through both public authoring entries", async () => {
  const props = {
    id: "review",
    author: "Ada Lovelace",
    position: { x: 24, y: 48 },
  };
  const text = "One & two\n\nThree";
  const jsx = (
    <Deck>
      <Slide id="overview">
        <Comment {...props}>{text}</Comment>
      </Slide>
    </Deck>
  );
  const doc = deck().append(
    slide({ id: "overview" }).append(comment(props, text)),
  );
  for (const input of [jsx, doc]) {
    const result = await build(input);
    assert.deepEqual(
      result.report.slides[0]?.comments?.map(
        ({ author, initials, position, text }) => ({
          author,
          initials,
          position,
          text,
        }),
      ),
      [
        {
          author: "Ada Lovelace",
          initials: "AL",
          position: { x: 24, y: 48 },
          text,
        },
      ],
    );
    assert.equal(result.slide("overview").get("review").kind, "comment");
    const parts = unzipSync(result.pptx);
    assert.match(
      strFromU8(parts["ppt/comments/comment1.xml"]!),
      /<p:pos x="144" y="288"\/>/u,
    );
    assert.doesNotMatch(
      strFromU8(parts["ppt/comments/comment1.xml"]!),
      /\bdt=/u,
    );
    assert.match(
      strFromU8(parts["ppt/commentAuthors.xml"]!),
      /name="Ada Lovelace" initials="AL"/u,
    );
    assert.doesNotMatch(strFromU8(parts["ppt/presentation.xml"]!), /cmAuthor/u);
  }
});

it("rejects non-string content, invalid author props, and nesting outside the slide", async () => {
  const element = <Comment author="Ada">Review</Comment>;
  function WrappedInMotionScope() {
    const scope = useMotionScope();
    return <MotionScope scope={scope}>{element}</MotionScope>;
  }
  const badPlacements = [
    <Deck>
      <Slide id="review-slide">
        <Box style={{ display: "none" }}>{element}</Box>
      </Slide>
    </Deck>,
    <Deck>
      <Slide id="review-slide">
        <Group>{element}</Group>
      </Slide>
    </Deck>,
    <Deck>
      <Slide id="review-slide">
        <Step>{element}</Step>
      </Slide>
    </Deck>,
    <Deck>
      <Slide id="review-slide">
        <WrappedInMotionScope />
      </Slide>
    </Deck>,
    <Deck>
      <SlideMaster id="master">{element}</SlideMaster>
    </Deck>,
    <Deck>
      <SlideMaster id="master">
        <SlideLayout id="layout">{element}</SlideLayout>
      </SlideMaster>
    </Deck>,
    <Deck>
      <Slide id="review-slide">
        <Group>
          <Notes>Speaker cue</Notes>
        </Group>
      </Slide>
    </Deck>,
    <Deck>
      <SlideMaster id="master">
        <Notes>Speaker cue</Notes>
      </SlideMaster>
    </Deck>,
  ];
  for (const input of badPlacements) {
    await assert.rejects(
      () => build(input),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "invalid-structure",
    );
  }
  const badProps = [
    [
      // @ts-expect-error -- JavaScript callers can pass a rich-text element.
      <Comment author="Ada">
        <Span>Rich</Span>
      </Comment>,
      "text",
    ],
    // @ts-expect-error -- React would otherwise coerce a number to host text.
    [<Comment author="Ada">{42}</Comment>, "text"],
    [
      // @ts-expect-error -- A comment position must be atomic.
      <Comment author="Ada" position={{ x: 24 }}>
        Missing y
      </Comment>,
      "position.y",
    ],
    [<Comment author=" ">Missing author</Comment>, "author"],
    [
      <Comment author="Ada" createdAt="yesterday">
        Invalid date
      </Comment>,
      "createdAt",
    ],
  ] as const;
  for (const [invalid, field] of badProps) {
    await assert.rejects(
      () =>
        build(
          <Deck>
            <Slide id="review-slide">{invalid}</Slide>
          </Deck>,
        ),
      (error: unknown) =>
        error instanceof BuildError &&
        error.diagnostics[0]?.code === "invalid-prop" &&
        error.diagnostics[0].path === "deck/slide[review-slide]/comment[1]" &&
        error.diagnostics[0].field === field,
    );
  }
  await assert.rejects(
    () =>
      build(
        <Deck>
          <Slide id="review-slide">
            <Box id="review" />
            <Comment author="Ada" id="review">
              Duplicate
            </Comment>
          </Slide>
        </Deck>,
      ),
    (error: unknown) =>
      error instanceof BuildError &&
      error.diagnostics[0]?.code === "duplicate-id",
  );
});

it("loads the comment capability independently and leaves static paint unchanged", async () => {
  const input = (
    <Deck>
      <Slide id="review-slide">
        <Comment author="Ada">Review-only</Comment>
      </Slide>
    </Deck>
  );
  await assert.rejects(
    () => buildTrimmed(input, { capabilities: [] }),
    (error: unknown) =>
      error instanceof BuildError &&
      error.diagnostics[0]?.code === "missing-capability",
  );
  const result = await buildTrimmed(input, { capabilities: ["comment"] });
  assert.equal(result.report.slides[0]?.comments?.[0]?.text, "Review-only");
  const withComment = await paint(await resolve(input));
  const empty = await paint(
    await resolve(
      <Deck>
        <Slide id="review-slide" />
      </Deck>,
    ),
  );
  assert.deepEqual(withComment.pages[0]?.svg, empty.pages[0]?.svg);
  assert.deepEqual(withComment.pages[0]?.png, empty.pages[0]?.png);
});

it("imports legacy comments and reports private modern threads on the same slide", async () => {
  const result = await build(
    deck().append(
      slide({ id: "review-slide" }).append(
        comment(
          {
            author: "Ada Lovelace",
            initials: "A&L",
            createdAt: "2016-10-15T13:41:14.253",
            position: { x: 2683 / 6, y: 955 / 6 },
          },
          " Review & check\r\n\n<Done> ",
        ),
      ),
    ),
  );
  const parts = unzipSync(result.pptx);
  const slidePart = "ppt/slides/slide1.xml";
  const relsPart = "ppt/slides/_rels/slide1.xml.rels";
  const modernNamespace =
    "http://schemas.microsoft.com/office/powerpoint/2018/8/main";
  parts[slidePart] = strToU8(
    strFromU8(parts[slidePart]!).replace(
      "</p:sld>",
      `<p:extLst><p:ext uri="{6950BFC3-D8DA-4A85-94F7-54DA5524770B}"><p188:commentRel xmlns:p188="${modernNamespace}" r:id="rId99"/></p:ext></p:extLst></p:sld>`,
    ),
  );
  parts[relsPart] = strToU8(
    strFromU8(parts[relsPart]!).replace(
      "</Relationships>",
      '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2018/10/relationships/comments" Target="../comments/modern.xml"/></Relationships>',
    ),
  );
  parts["ppt/comments/modern.xml"] = strToU8(
    `<p188:cmLst xmlns:p188="${modernNamespace}"/>`,
  );
  const bytes = zipSync(parts);
  const pending = importPptx(bytes);
  bytes.fill(0);
  const imported = await pending;
  assert.equal(
    imported.report.diagnostics.filter(
      (diagnostic) =>
        diagnostic.code === "unsupported-mechanism" &&
        diagnostic.mechanismHint === "modern-threaded-comments",
    ).length,
    1,
  );
  for (const target of ["vanilla", "react"] as const) {
    const source = codegen(imported.document, { target });
    const entry = source.files[source.entry];
    assert.ok(typeof entry === "string");
    assert.match(entry, /A&L/u);
  }
  const rebuilt = await build(imported.document);
  const { path: _path, ...actual } = rebuilt.report.slides[0]!.comments![0]!;
  assert.deepEqual(actual, {
    author: "Ada Lovelace",
    initials: "A&L",
    createdAt: "2016-10-15T13:41:14.253",
    position: { x: 2683 / 6, y: 955 / 6 },
    text: " Review & check\r\n\n<Done> ",
  });
});

it("validates the traditional comment package's relationships and content types", async () => {
  const { pptx } = await build(
    deck().append(
      slide({ id: "review-slide" }).append(
        comment({ author: "Ada" }, "Review"),
      ),
    ),
  );
  const clean = await validatePptx(pptx);
  assert.deepEqual(clean.errors, []);
  const parts = unzipSync(pptx);
  parts["[Content_Types].xml"] = strToU8(
    strFromU8(parts["[Content_Types].xml"]!).replace(
      "application/vnd.openxmlformats-officedocument.presentationml.comments+xml",
      "application/xml",
    ),
  );
  const relsPart = "ppt/_rels/presentation.xml.rels";
  parts[relsPart] = strToU8(
    strFromU8(parts[relsPart]!).replace(
      /<Relationship [^>]*relationships\/commentAuthors[^>]*\/>/u,
      "",
    ),
  );
  const invalid = await validatePptx(zipSync(parts));
  assert.ok(
    invalid.errors.some(({ code }) => code === "invalid-comment-content-type"),
  );
  assert.ok(invalid.errors.some(({ code }) => code === "orphan-comment-part"));
});
