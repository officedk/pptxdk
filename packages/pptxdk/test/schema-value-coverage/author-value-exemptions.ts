import type { AuthorValueExemption } from "./author-value-coverage.ts";

/**
 * Author schema fields that never reach written output. Every entry must explain why the field is
 * invisible in the PPTX; entries whose path disappears from the author schemas fail the check.
 */
export const authorValueExemptions: readonly AuthorValueExemption[] = [
  {
    path: "enter.count",
    reason:
      "The motion resolver rejects repeated entrance declarations; only continuous emphasis cycles can repeat, so an entrance repeat count never reaches written output.",
  },
  {
    path: "enter.type",
    reason:
      "The motion resolver rejects repeated entrance declarations; only stepped entrance effects are writable, and those are exercised by the shared motion vocabulary page.",
  },
  {
    path: "exit.type",
    reason:
      "The motion resolver rejects repeated exit declarations; only stepped exit effects are writable, and those are exercised by the shared motion vocabulary page.",
  },
  {
    path: "morphKey",
    reason:
      "Morph continuity handles are opaque z.custom identities resolved to selection-pane names; their interior string is not an enumerable author value.",
  },
  {
    path: "src",
    reason:
      "ResourceSource is an opaque z.custom union of embedded media bytes and external URLs validated at runtime; its payload is not an enumerable author value.",
  },
  {
    path: "background.image",
    reason:
      "The image source of an image background is an opaque z.custom ResourceSource of bytes or a URL; its payload is not an enumerable author value.",
  },
  {
    path: "style.background.image",
    reason:
      "The image source of an image background is an opaque z.custom ResourceSource of bytes or a URL; its payload is not an enumerable author value.",
  },
  {
    path: "style.fontFamily",
    reason:
      "Font references are opaque z.custom Font objects carrying font faces and metric data; only the faces[].style enum is enumerable.",
  },
  {
    path: "style.fontFamily.faces[].data",
    reason:
      "Font face data is an opaque z.custom byte payload used for measurement and embedding; it is not an author-facing enum.",
  },
];
