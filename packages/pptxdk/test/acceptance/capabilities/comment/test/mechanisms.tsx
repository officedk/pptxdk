import assert from "node:assert/strict";

import { Comment, Deck, Slide } from "@officedk/pptxdk/react";
import { comment, deck, slide } from "@officedk/pptxdk/vanilla";
import type { legacyCommentsMechanism } from "@pptxdk/core/capabilities/comment";
import type { ValidationResult } from "@pptxdk/validation";
import { strFromU8, unzipSync } from "fflate";

import type {
  CapabilityScenario,
  NativeRoundtripAssertContext,
} from "../../../acceptance-runner.ts";
import type { ExhaustiveMechanismVerificationMap } from "../../../mechanism-verification.ts";

const reviewedAt = "2016-10-15T13:41:14.253";
const followedUpAt = new Date("2024-02-03T04:05:06Z");
const firstReview = "Confirm & revise\n\nSecond paragraph <here>.";
const secondReview = "Follow up";

function assertCommentObservations(validation: ValidationResult): void {
  assert.deepEqual(validation.errors, []);
  assert.deepEqual(
    validation.slides.map(({ comments }) => comments),
    [
      [
        {
          authorId: 0,
          index: 1,
          author: "Ada Lovelace",
          initials: "AL",
          position: { x: 144, y: 288 },
          createdAt: reviewedAt,
          text: firstReview,
        },
        {
          authorId: 1,
          index: 1,
          author: "Émile Zola",
          initials: "ÉZ",
          position: { x: 288, y: 288 },
          createdAt: "2024-02-03T04:05:06.000Z",
          text: secondReview,
        },
      ],
      undefined,
      [
        {
          authorId: 0,
          index: 2,
          author: "Ada Lovelace",
          initials: "AL",
          position: { x: 144, y: 144 },
          text: "Approved",
        },
        {
          authorId: 2,
          index: 1,
          author: "Ada Lovelace",
          initials: "A",
          position: { x: 288, y: 288 },
          text: "Alternate initials",
        },
      ],
    ],
  );
}

function assertCommentParts({
  pptx,
  validation,
}: NativeRoundtripAssertContext): void {
  assertCommentObservations(validation);
  const parts = unzipSync(pptx);
  assert.match(
    strFromU8(parts["ppt/commentAuthors.xml"]!),
    /<p:cmAuthor id="0" name="Ada Lovelace" initials="AL" lastIdx="2" clrIdx="0"\/>/u,
  );
  assert.ok(parts["ppt/comments/comment1.xml"]);
  assert.equal(parts["ppt/comments/comment2.xml"], undefined);
  assert.ok(parts["ppt/comments/comment3.xml"]);
  assert.doesNotMatch(strFromU8(parts["ppt/presentation.xml"]!), /cmAuthor/u);
}

export const commentRoundtripScenario: CapabilityScenario = {
  id: "mechanism-legacy-comments-roundtrip",
  capability: "comment",
  description:
    "Traditional review comments with shared authors, local dates, and absolute slide anchors.",
  visualCheckpoints: ["Comments leave the slide canvas clean."],
  nativeCheckpoints: [
    "Both desktop engines can display, append, and save traditional review comments.",
  ],
  jsx: () => (
    <Deck width={640} height={360}>
      <Slide id="first">
        <Comment
          id="review"
          author="Ada Lovelace"
          position={{ x: 24, y: 48 }}
          createdAt={reviewedAt}
        >
          {firstReview}
        </Comment>
        <Comment author="Émile Zola" createdAt={followedUpAt}>
          {secondReview}
        </Comment>
      </Slide>
      <Slide id="empty" />
      <Slide id="last">
        <Comment author="Ada Lovelace" initials="AL">
          Approved
        </Comment>
        <Comment author="Ada Lovelace" initials="A">
          Alternate initials
        </Comment>
      </Slide>
    </Deck>
  ),
  document: () =>
    deck({ width: 640, height: 360 }).append(
      slide({ id: "first" }).append(
        comment(
          {
            id: "review",
            author: "Ada Lovelace",
            position: { x: 24, y: 48 },
            createdAt: reviewedAt,
          },
          firstReview,
        ),
        comment(
          { author: "Émile Zola", createdAt: followedUpAt },
          secondReview,
        ),
      ),
      slide({ id: "empty" }),
      slide({ id: "last" }).append(
        comment({ author: "Ada Lovelace", initials: "AL" }, "Approved"),
        comment(
          { author: "Ada Lovelace", initials: "A" },
          "Alternate initials",
        ),
      ),
    ),
  assert({ resolution, preview }) {
    const [first, empty, last] = preview.pages;
    assert.deepEqual(first?.nodes, []);
    assert.deepEqual(first?.png, empty?.png);
    assert.deepEqual(last?.png, empty?.png);
    assert.equal(resolution.slide("first").get("review").text, firstReview);
    assert.deepEqual(resolution.report.slides[0]?.comments?.[1]?.position, {
      x: 48,
      y: 48,
    });
  },
  assertRelocatedRebuild: assertCommentObservations,
};

export const commentMechanismVerifications = {
  "legacy-comments": {
    scenario: commentRoundtripScenario,
    assertNative: assertCommentParts,
  },
} satisfies ExhaustiveMechanismVerificationMap<typeof legacyCommentsMechanism>;
