import assert from "node:assert/strict";

import { strFromU8, unzipSync } from "fflate";
import { describe, it } from "vitest";

import { commentDeclarationPropsSchema } from "#/capabilities/comment/comment-declaration.ts";
import { CodegenError, createCodegen } from "#/codegen/index.ts";
import { documentCapabilities } from "#/document/all.ts";
import {
  comment,
  deck,
  paragraph,
  slide,
  slideMaster,
} from "#/document/document.ts";
import { createResolver, emit } from "#/document/stages.ts";
import { CommonContainer } from "#/kernel/document.ts";
import { BuildError } from "#/kernel/index.ts";

describe("comment capability schema, unit resolution, and codegen", () => {
  it("validates commentDeclarationPropsSchema and rejects blank authors, overflow coordinates, and unknown keys", () => {
    const parsed = commentDeclarationPropsSchema.parse({
      id: "c1",
      author: "Ada Lovelace",
      position: { x: 100, y: 50 },
      createdAt: new Date("2026-04-01T12:00:00Z"),
      text: "Check figure alignment",
    });
    assert.equal(parsed.createdAt, "2026-04-01T12:00:00.000Z");

    assert.equal(
      commentDeclarationPropsSchema.safeParse({
        author: "   ",
        text: "Blank author",
      }).success,
      false,
    );
    assert.equal(
      commentDeclarationPropsSchema.safeParse({
        author: "Reviewer",
        position: { x: 1e9, y: 0 },
        text: "Out of bounds",
      }).success,
      false,
    );
    assert.equal(
      commentDeclarationPropsSchema.safeParse({
        author: "Reviewer",
        text: "Unknown key",
        extra: true,
      }).success,
      false,
    );
  });

  it("derives Unicode initials, staggered default positions, and 1px=6 OOXML comment coordinates in memory", async () => {
    const resolve = createResolver(documentCapabilities);
    const resolution = await resolve(
      deck({ width: 960, height: 540 }).append(
        slide({ id: "s1" }).append(
          comment({ id: "c1", author: "李 明" }, "第一条批注"),
          comment(
            { id: "c2", author: "Ada Lovelace", position: { x: 10.5, y: 20 } },
            "Second comment",
          ),
        ),
      ),
    );
    const comments = resolution.report.slides[0]?.comments ?? [];
    assert.equal(comments.length, 2);
    assert.equal(comments[0]?.initials, "李明");
    assert.deepEqual(comments[0]?.position, { x: 24, y: 24 });
    assert.equal(comments[1]?.initials, "AL");
    assert.deepEqual(comments[1]?.position, { x: 10.5, y: 20 });

    const { pptx } = await emit(resolution);
    const archive = unzipSync(pptx);
    const commentXml = strFromU8(archive["ppt/comments/comment1.xml"]!);
    assert.match(commentXml, /<p:pos x="144" y="144"\/>/u);
    assert.match(commentXml, /<p:pos x="63" y="120"\/>/u);
    const authorsXml = strFromU8(archive["ppt/commentAuthors.xml"]!);
    assert.match(authorsXml, /initials="李明" lastIdx="1"/u);
    assert.match(authorsXml, /initials="AL" lastIdx="1"/u);

    await assert.rejects(
      async () =>
        resolve(
          deck().append(
            slide({ id: "s1" }).append(comment({ author: "   " }, "Invalid")),
          ),
        ),
      (error: unknown) => error instanceof BuildError,
    );
  });

  it("emits vanilla and react comment source, avoids Comment shadowing, and rejects invalid comment nodes", () => {
    const generate = createCodegen(documentCapabilities);
    const validDoc = deck().append(
      slideMaster({ id: "Comment", name: "Comment" }),
      slide({ id: "s1" }).append(
        comment(
          {
            id: "c1",
            author: "Reviewer",
            position: { x: 30, y: 40 },
            createdAt: "2026-04-01T08:30:00Z",
          },
          "Needs citation",
        ),
      ),
    );

    const vanilla = generate(validDoc, { target: "vanilla" });
    const vanillaSource = vanilla.files[vanilla.entry] as string;
    assert.doesNotMatch(vanillaSource, /const comment\s*=/u);
    assert.match(vanillaSource, /comment\(\s*\{/u);
    assert.match(vanillaSource, /"Needs citation"/u);

    const react = generate(validDoc, { target: "react" });
    const reactSource = react.files[react.entry] as string;
    assert.doesNotMatch(reactSource, /function Comment\s*\(/u);
    assert.match(reactSource, /function Comment2\s*\(/u);
    assert.match(
      reactSource,
      /<Comment[\s\S]*?>\s*\{"Needs citation"\}\s*<\/Comment>/u,
    );

    const badWithChild = new CommonContainer("comment", "comment", {
      author: "Reviewer",
      text: "Hello",
      // @ts-expect-error Exercise invalid placement supplied at runtime.
    }).append(paragraph("illegal"));
    assert.throws(
      () =>
        generate(deck().append(slide({ id: "s1" }).append(badWithChild)), {
          target: "vanilla",
        }),
      (error: unknown) =>
        error instanceof CodegenError &&
        error.diagnostics[0]?.code === "invalid-document",
    );
  });
});
