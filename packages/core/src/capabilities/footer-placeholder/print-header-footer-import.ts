import type { DeckCoreProps } from "#/kernel/author-schemas.ts";
import { dateTimeFormatSchema } from "#/kernel/date-time-format.ts";
import type { DeckContainer } from "#/kernel/document.ts";
import {
  A_NS,
  P_NS,
  REL_NOTES_SLIDE,
  REL_SLIDE,
  R_NS,
  XmlElementCursor,
  parseXmlPart,
  peekShapeTreeObjectIdentity,
  resolvePartPath,
  type DeckImportHandler,
  type ImportDiagnostic,
  type PrintMasterReader,
} from "#/kernel/pptx-read/index.ts";

import type {
  PrintDateTimeValue,
  PrintHeaderFooter,
} from "./print-header-footer.ts";

const slotTypes = {
  hdr: "header",
  dt: "dateTime",
  ftr: "footer",
  sldNum: "pageNumber",
} as const;

function readCornerText(corner: XmlElementCursor | undefined) {
  const body = corner?.child(P_NS, "txBody");
  if (body === undefined) return {};
  const paragraphs = body.children(A_NS, "p");
  const contents = paragraphs.map((p) =>
    p.matchingChildren(
      (element) =>
        element.namespaceURI === A_NS &&
        (element.localName === "r" ||
          element.localName === "fld" ||
          element.localName === "br"),
    ),
  );
  const field = contents.flat().find((item) => item.localName === "fld");
  const type = field?.attr("type");
  const lang = field?.child(A_NS, "rPr")?.attr("lang");
  const text = contents.some((paragraph) => paragraph.length > 0)
    ? contents
        .map((paragraph) =>
          paragraph
            .map((item) =>
              item.localName === "br"
                ? "\n"
                : (item.child(A_NS, "t")?.textContent ?? ""),
            )
            .join(""),
        )
        .join("\n")
    : undefined;
  return { text, type, lang };
}

function readConfiguration({
  headerFooter,
  placeholders,
}: Parameters<PrintMasterReader>[0]): PrintHeaderFooter {
  const entries = Object.entries(slotTypes).flatMap<
    readonly [keyof PrintHeaderFooter, PrintDateTimeValue]
  >(([type, slot]) => {
    const corner = placeholders.get(type);
    const flag = headerFooter?.attr(type);
    const enabled =
      flag === undefined
        ? headerFooter !== undefined || corner !== undefined
        : flag === "1" || flag === "true";
    if (!enabled) return corner === undefined ? [] : [[slot, false]];
    if (type === "sldNum") return [[slot, true]];
    const { text, type: fieldType, lang } = readCornerText(corner);
    if (type === "dt") {
      const format = dateTimeFormatSchema.safeParse(fieldType);
      if (format.success) {
        return [
          [
            slot,
            { format: format.data, ...(lang === undefined ? {} : { lang }) },
          ],
        ];
      }
    }
    return [[slot, text ?? true]];
  });
  return Object.fromEntries(entries);
}

function matchesMasterText(
  expected: PrintHeaderFooter[keyof PrintHeaderFooter],
  actual: ReturnType<typeof readCornerText>,
): boolean {
  if (actual.type === undefined && actual.text === undefined) return true;
  if (typeof expected === "object") {
    // The cached text of a date field may differ when the desktop application refreshes fields.
    return (
      expected.format === actual.type &&
      (expected.lang ?? "en-US") === (actual.lang ?? "en-US")
    );
  }
  if (typeof expected === "boolean") {
    return expected && (actual.type === "slidenum" || actual.text === "");
  }
  return expected === actual.text && actual.type === undefined;
}

function reportNotesOverrides(
  context: Parameters<DeckImportHandler["read"]>[0],
  master: PrintHeaderFooter,
  diagnostics: ImportDiagnostic[],
): boolean {
  const { package: pkg, presentationCursor, relById } = context;
  let hasNotesSlides = false;
  const slides =
    presentationCursor.child(P_NS, "sldIdLst")?.children(P_NS, "sldId") ?? [];
  for (const [index, slide] of slides.entries()) {
    const slideRel = relById?.get(slide.attr("id", R_NS) ?? "");
    if (slideRel?.Type !== REL_SLIDE || slideRel.TargetMode === "External")
      continue;
    const slidePath = resolvePartPath(pkg.presentationPath, slideRel.Target);
    if (slidePath === undefined) continue;
    const notesRel = pkg
      .readRelationships(slidePath)
      .entries.find(
        (rel) => rel.Type === REL_NOTES_SLIDE && rel.TargetMode !== "External",
      );
    if (notesRel === undefined) continue;
    const notesPath = resolvePartPath(slidePath, notesRel.Target);
    if (notesPath === undefined) continue;
    const source = pkg.readTextPart(notesPath);
    if (source === undefined) continue;
    hasNotesSlides = true;

    // The Notes importer handles broken part diagnostics and the separate speaker-notes body.
    let root: XmlElementCursor;
    try {
      root = XmlElementCursor.createRoot(
        parseXmlPart(notesPath, source),
        notesPath,
      );
    } catch {
      continue;
    }
    if (root.namespaceUri !== P_NS || root.localName !== "notes") continue;
    const corners =
      root.child(P_NS, "cSld")?.child(P_NS, "spTree")?.children(P_NS, "sp") ??
      [];
    for (const corner of corners) {
      const type = corner
        .child(P_NS, "nvSpPr")
        ?.child(P_NS, "nvPr")
        ?.child(P_NS, "ph")
        ?.attr("type");
      if (type === undefined || !Object.hasOwn(slotTypes, type)) continue;
      const slot = slotTypes[type as keyof typeof slotTypes];
      const text = readCornerText(corner);
      if (matchesMasterText(master[slot], text)) continue;
      diagnostics.push({
        code: "compatibility-fallback",
        category: "unsupported",
        disposition: "fallback",
        location: {
          part: notesPath,
          xpath: corner.xpath,
          slideIndex: index,
          ...peekShapeTreeObjectIdentity(corner.element),
        },
        preferredMechanism: "notes-page-header-footer-override",
        selectedFallback: "notes-master-header-footer",
        loss: {
          lost: "native-mechanism",
          retainedAs: "notes-master-header-footer",
        },
      });
    }
  }
  return hasNotesSlides;
}

export const printHeaderFooterImportHandler: DeckImportHandler = {
  target: "deck",
  stage: "post-slides",
  read(context) {
    const deckNode: DeckContainer<
      DeckCoreProps & {
        readonly notesHeaderFooter?: PrintHeaderFooter;
        readonly handoutHeaderFooter?: PrintHeaderFooter;
      }
    > = context.deckNode;
    const diagnostics: ImportDiagnostic[] = [];
    let notesHeaderFooter: PrintHeaderFooter | undefined;
    const result = context.readPrintMasters?.((part) => {
      const configuration = readConfiguration(part);
      if (part.kind === "notesMaster") {
        notesHeaderFooter ??= configuration;
      } else {
        deckNode.set({ handoutHeaderFooter: configuration });
      }
    });
    diagnostics.push(...(result?.diagnostics ?? []));
    if (notesHeaderFooter !== undefined) {
      const hasNotesSlides = reportNotesOverrides(
        context,
        notesHeaderFooter,
        diagnostics,
      );
      if (!hasNotesSlides || Object.keys(notesHeaderFooter).length > 0) {
        deckNode.set({ notesHeaderFooter });
      }
    }
    return { diagnostics };
  },
};
