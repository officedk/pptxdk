import {
  CapabilityError,
  zodIssueField,
  type BoundSlideCapability,
  type ResolvedComment,
  type ResolvedSlide,
  type SealedShowMechanism,
  type SlideCapabilityModule,
  type SlideEmitContext,
  type SlideEmitOutput,
} from "#/kernel/capability.ts";
import { defineShowMechanism, P_NS, R_NS } from "#/kernel/pptx-read/index.ts";
import { xmlDocument, xmlEscape } from "#/kernel/pptx-write/xml.ts";

import { commentCodegen } from "./comment-codegen.ts";
import {
  commentDeclarationPropsSchema,
  commentUnitsPerPx,
} from "./comment-declaration.ts";
import { legacyCommentsImportHandler } from "./comment-import.ts";

type CommentAuthor = {
  readonly id: number;
  readonly author: string;
  readonly initials: string;
  lastIndex: number;
};

type BoundComment = Omit<ResolvedComment, "path" | "position"> & {
  readonly position: ResolvedComment["position"] | undefined;
};

type CommentIdentity = { readonly authorId: number; readonly index: number };

const authorTables = new WeakMap<
  readonly ResolvedSlide[],
  {
    readonly xml: string;
    readonly identityByComment: ReadonlyMap<ResolvedComment, CommentIdentity>;
  }
>();

function authorKey(author: string, initials: string): string {
  return JSON.stringify([author, initials]);
}

function commentAuthorTable(slides: readonly ResolvedSlide[]) {
  const existing = authorTables.get(slides);
  if (existing !== undefined) return existing;
  // PowerPoint uses the highest idx for each author to allocate that author's next comment.
  const authors = new Map<string, CommentAuthor>();
  const identityByComment = new Map<ResolvedComment, CommentIdentity>();
  for (const slide of slides) {
    for (const comment of slide.comments ?? []) {
      const key = authorKey(comment.author, comment.initials);
      let author = authors.get(key);
      if (author === undefined) {
        author = {
          id: authors.size,
          author: comment.author,
          initials: comment.initials,
          lastIndex: 0,
        };
        authors.set(key, author);
      }
      identityByComment.set(comment, {
        authorId: author.id,
        index: ++author.lastIndex,
      });
    }
  }
  const entries = [...authors.values()].map(
    ({ id, author, initials, lastIndex }) =>
      `<p:cmAuthor id="${id}" name="${xmlEscape(author)}" initials="${xmlEscape(initials)}" lastIdx="${lastIndex}" clrIdx="${id}"/>`,
  );
  const result = {
    xml: xmlDocument(
      `<p:cmAuthorLst xmlns:p="${P_NS}">${entries.join("")}</p:cmAuthorLst>`,
    ),
    identityByComment,
  };
  authorTables.set(slides, result);
  return result;
}

function emitLegacyComments(
  comments: readonly ResolvedComment[],
  context: SlideEmitContext,
): SlideEmitOutput {
  if (comments.length === 0) return { xml: "" };
  if (context.slides === undefined) {
    throw new CapabilityError(
      "invalid-structure",
      "Comment emission requires the resolved slide list",
    );
  }
  const authors = commentAuthorTable(context.slides);
  context.registerSharedPart("comment-authors", {
    part: {
      pathTemplate: "ppt/commentAuthors.xml",
      contentType:
        "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml",
    },
    presentationRelationshipType: `${R_NS}/commentAuthors`,
    content: () => authors.xml,
  });
  context.registerPackagePart({
    part: {
      pathTemplate: `ppt/comments/comment${context.slideNumber}.xml`,
      contentType:
        "application/vnd.openxmlformats-officedocument.presentationml.comments+xml",
    },
    slideRelationshipType: `${R_NS}/comments`,
    content() {
      const entries = comments.map((comment) => {
        const identity = authors.identityByComment.get(comment)!;
        const { position, createdAt, text } = comment;
        const dt =
          createdAt === undefined ? "" : ` dt="${xmlEscape(createdAt)}"`;
        return `<p:cm authorId="${identity.authorId}"${dt} idx="${identity.index}"><p:pos x="${Math.round(position.x * commentUnitsPerPx)}" y="${Math.round(position.y * commentUnitsPerPx)}"/><p:text>${xmlEscape(text)}</p:text></p:cm>`;
      });
      return xmlDocument(
        `<p:cmLst xmlns:p="${P_NS}">${entries.join("")}</p:cmLst>`,
      );
    },
  });
  return { xml: "" };
}

function initialsFromAuthor(author: string): string {
  return author
    .trim()
    .split(/\s+/u)
    .map((word) => Array.from(word)[0]!.toUpperCase())
    .join("");
}

export const legacyCommentsMechanism = defineShowMechanism({
  key: "legacy-comments",
  role: "show",
  emit: emitLegacyComments,
  import: legacyCommentsImportHandler,
});

/** Page-affiliated plain-text review comments with no layout or paint participation. */
export const commentCapability: SlideCapabilityModule<
  BoundSlideCapability,
  readonly [SealedShowMechanism<"legacy-comments">]
> = Object.freeze({
  declaration: "comment",
  slot: "timing",
  always: true,
  codegen: commentCodegen,
  mechanisms: [legacyCommentsMechanism] as const,
  transparentDeclarations: [
    {
      declaration: "comment",
      children: "owned" as const,
      compileDeclaration(input) {
        const parsed = commentDeclarationPropsSchema.safeParse(input.props);
        if (!parsed.success) {
          const issue = parsed.error.issues[0]!;
          if (issue.code === "unrecognized_keys") {
            throw new CapabilityError(
              "unknown-parameter",
              `Comment contains unsupported parameter ${issue.keys[0]}`,
              undefined,
              { prop: issue.keys[0], field: zodIssueField(issue) },
            );
          }
          throw new CapabilityError(
            "invalid-prop",
            `Invalid Comment.${issue.path.join(".")}: ${issue.message}`,
            undefined,
            { field: zodIssueField(issue) },
          );
        }
        if (input.children.length !== 0) {
          throw new CapabilityError(
            "invalid-structure",
            "Comment accepts only a plain text string",
          );
        }
        const {
          id,
          author,
          initials = initialsFromAuthor(author),
          position,
          createdAt,
          text,
        } = parsed.data;
        return [
          {
            capability: "comment",
            value: {
              ...(id === undefined ? {} : { id }),
              author,
              initials,
              position,
              text,
              ...(createdAt === undefined ? {} : { createdAt }),
            } satisfies BoundComment,
          },
        ];
      },
    },
  ],
  bindSlide(_input, context) {
    const comments = Object.freeze(
      context.contributions
        .filter(({ capability }) => capability === "comment")
        .map(({ path, value }, index): ResolvedComment => {
          const { position, ...fields } = value as BoundComment;
          const offset = 24 + index * 24;
          return Object.freeze({
            ...fields,
            path,
            position: Object.freeze(position ?? { x: offset, y: offset }),
          });
        }),
    );
    return {
      resolveSlide() {
        return {
          extensions: [],
          ...(comments.length === 0 ? {} : { comments }),
          emit: (emitContext) =>
            legacyCommentsMechanism.emit(comments, emitContext),
        };
      },
    };
  },
} satisfies SlideCapabilityModule);
