import { XMLSerializer } from "@xmldom/xmldom";

import { CommonContainer } from "#/kernel/document.ts";
import {
  P_NS,
  R_NS,
  XmlElementCursor,
  appendUnconsumedDiagnostics,
  parseXmlPart,
  resolvePartPath,
  type ImportDiagnostic,
  type PptxPackage,
  type SlideImportHandler,
} from "#/kernel/pptx-read/index.ts";

import {
  comment,
  commentDeclarationPropsSchema,
  commentUnitsPerPx,
  type CommentAuthorProps,
} from "./comment-declaration.ts";

const modernCommentsNamespace =
  "http://schemas.microsoft.com/office/powerpoint/2018/8/main";
const modernCommentsRelationship =
  "http://schemas.microsoft.com/office/2018/10/relationships/comments";

function readRelatedRoot(
  pkg: PptxPackage,
  source: string,
  relationship: PptxPackage["presentationRels"][number],
  expectedRoot: string,
  slideIndex: number,
  diagnostics: ImportDiagnostic[],
): XmlElementCursor | undefined {
  const target =
    relationship.TargetMode === "External"
      ? undefined
      : resolvePartPath(source, relationship.Target);
  const location = { part: source, xpath: relationship.xpath, slideIndex };
  if (target === undefined) {
    diagnostics.push({
      code: "broken-relationship",
      category: "corrupt-input",
      disposition: "omitted",
      location,
      relationshipId: relationship.Id,
    });
    return undefined;
  }
  const text = pkg.readTextPart(target);
  if (text === undefined) {
    diagnostics.push({
      code: "missing-target-part",
      category: "corrupt-input",
      disposition: "omitted",
      location,
      relationshipId: relationship.Id,
      targetPart: target,
    });
    return undefined;
  }
  try {
    const root = parseXmlPart(target, text);
    if (root.namespaceURI === P_NS && root.localName === expectedRoot) {
      return XmlElementCursor.createRoot(root, target, `/p:${expectedRoot}`);
    }
  } catch {
    // The optional part must not prevent the rest of the deck from opening.
  }
  diagnostics.push({
    code: "corrupt-part",
    category: "corrupt-input",
    disposition: "omitted",
    location: { part: target, slideIndex },
  });
  return undefined;
}

function reportModernComments(
  slideCursor: XmlElementCursor,
  relationships: readonly PptxPackage["presentationRels"][number][],
  slideIndex: number,
  diagnostics: ImportDiagnostic[],
): void {
  const related = new Map(
    relationships
      .filter(({ Type }) => Type === modernCommentsRelationship)
      .map((entry) => [entry.Id, entry]),
  );
  function report(xpath: string, relationshipId?: string) {
    diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      location: { part: slideCursor.part, xpath, slideIndex },
      namespaceUri: modernCommentsNamespace,
      localName: "commentRel",
      mechanismHint: "modern-threaded-comments",
      ...(relationshipId === undefined ? {} : { relationshipId }),
    });
  }
  function hasModernReference(
    element: XmlElementCursor["element"],
    localName: string,
  ) {
    return (
      element.namespaceURI === P_NS &&
      element.localName === localName &&
      element.getElementsByTagNameNS(modernCommentsNamespace, "commentRel")
        .length > 0
    );
  }
  for (const extList of slideCursor.matchingChildren((element) =>
    hasModernReference(element, "extLst"),
  )) {
    for (const ext of extList.matchingChildren((element) =>
      hasModernReference(element, "ext"),
    )) {
      const references = ext.children(modernCommentsNamespace, "commentRel");
      if (references.length > 0) ext.consumeAttr("uri");
      for (const reference of references) {
        const id = reference.attr("id", R_NS);
        if (id !== undefined) related.delete(id);
        report(reference.xpath, id);
        reference.suppressUnconsumed();
      }
    }
  }
  for (const entry of related.values()) report(entry.xpath, entry.Id);
}

function reportInvalidComment(
  cursor: XmlElementCursor,
  slideIndex: number,
  diagnostics: ImportDiagnostic[],
): void {
  diagnostics.push({
    code: "invalid-xml-value",
    category: "corrupt-input",
    disposition: "omitted",
    location: { part: cursor.part, xpath: cursor.xpath, slideIndex },
    attributeOrElement: `p:${cursor.localName}`,
    rawValue: new XMLSerializer().serializeToString(cursor.element),
  });
  cursor.suppressUnconsumed();
}

function readCommentAuthorTable(
  pkg: PptxPackage,
  slideIndex: number,
  diagnostics: ImportDiagnostic[],
): ReadonlyMap<number, Pick<CommentAuthorProps, "author" | "initials">> {
  const authors = new Map<
    number,
    Pick<CommentAuthorProps, "author" | "initials">
  >();
  const relationship = pkg.presentationRels.find(
    ({ Type }) => Type === `${R_NS}/commentAuthors`,
  );
  if (relationship === undefined) return authors;
  const root = readRelatedRoot(
    pkg,
    pkg.presentationPath,
    relationship,
    "cmAuthorLst",
    slideIndex,
    diagnostics,
  );
  if (root === undefined) return authors;
  for (const entry of root.children(P_NS, "cmAuthor")) {
    const id = entry.attr("id");
    const author = entry.attr("name");
    const initials = entry.attr("initials");
    entry.consumeAttr("lastIdx");
    entry.consumeAttr("clrIdx");
    entry.child(P_NS, "extLst")?.suppressUnconsumed();
    if (
      id === undefined ||
      !/^\d+$/u.test(id) ||
      author === undefined ||
      author.trim() === "" ||
      initials === undefined ||
      authors.has(Number(id))
    ) {
      reportInvalidComment(entry, slideIndex, diagnostics);
      continue;
    }
    authors.set(Number(id), { author, initials });
  }
  root.child(P_NS, "extLst")?.suppressUnconsumed();
  appendUnconsumedDiagnostics(root, slideIndex, diagnostics);
  return authors;
}

function coordinate(raw: string | undefined): number {
  return raw !== undefined && /^[+-]?\d+$/u.test(raw)
    ? Number(raw) / commentUnitsPerPx
    : Number.NaN;
}

export const legacyCommentsImportHandler: SlideImportHandler = {
  target: "slide",
  slot: "comments",
  read({ slideCursor, slideNode, part, slideIndex, package: pkg }) {
    if (slideIndex === undefined || !(slideNode instanceof CommonContainer))
      return {};
    const diagnostics: ImportDiagnostic[] = [];
    const { entries } = pkg.readRelationships(part);
    reportModernComments(slideCursor, entries, slideIndex, diagnostics);
    const relationship = entries.find(
      ({ Type }) => Type === `${R_NS}/comments`,
    );
    if (relationship === undefined) return { diagnostics };
    const root = readRelatedRoot(
      pkg,
      part,
      relationship,
      "cmLst",
      slideIndex,
      diagnostics,
    );
    if (root === undefined) return { diagnostics };
    const authors = readCommentAuthorTable(pkg, slideIndex, diagnostics);
    for (const entry of root.children(P_NS, "cm")) {
      const authorId = entry.attr("authorId");
      const author =
        authorId === undefined || !/^\d+$/u.test(authorId)
          ? undefined
          : authors.get(Number(authorId));
      const createdAt = entry.attr("dt");
      entry.consumeAttr("idx");
      const pos = entry.child(P_NS, "pos");
      const text = entry.child(P_NS, "text");
      entry.child(P_NS, "extLst")?.suppressUnconsumed();
      const candidate = {
        ...author,
        position: {
          x: coordinate(pos?.attr("x")),
          y: coordinate(pos?.attr("y")),
        },
        createdAt,
        text: text?.element.textContent,
      };
      const parsed = commentDeclarationPropsSchema.safeParse(candidate);
      if (
        !parsed.success ||
        text === undefined ||
        text.allElementChildren().length !== 0
      ) {
        reportInvalidComment(entry, slideIndex, diagnostics);
        continue;
      }
      const { text: body, ...props } = parsed.data;
      slideNode.append(comment(props, body));
      text.suppressUnconsumed();
    }
    root.child(P_NS, "extLst")?.suppressUnconsumed();
    appendUnconsumedDiagnostics(root, slideIndex, diagnostics);
    return { diagnostics };
  },
};
