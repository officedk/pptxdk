import {
  A_NS,
  P14_NS,
  P_NS,
  REL_MEDIA,
  R_NS,
} from "#/kernel/pptx-read/namespaces.ts";
import {
  resolvePartPath,
  type ParsedRelationshipEntry,
  type PptxPackage,
} from "#/kernel/pptx-read/opc.ts";
import type { XmlElementCursor } from "#/kernel/pptx-read/xml-reader.ts";

export type MediaKind = "audio" | "video";

type XmlElement = XmlElementCursor["element"];

/** Identifies a native media picture without claiming any XML on the import cursor. */
export function mediaPictureKind(
  element: XmlElement,
): MediaKind | "media" | undefined {
  if (element.namespaceURI !== P_NS || element.localName !== "pic")
    return undefined;
  if (element.getElementsByTagNameNS(A_NS, "videoFile").length > 0)
    return "video";
  if (element.getElementsByTagNameNS(A_NS, "audioFile").length > 0)
    return "audio";
  if (element.getElementsByTagNameNS(P14_NS, "media").length > 0)
    return "media";
  return undefined;
}

/** Determines the media kind when PowerPoint's legacy audioFile or videoFile marker is absent. */
export function inferModernMediaKind(
  element: XmlElement,
  pkg: PptxPackage,
  part: string,
  relationships: ReadonlyMap<string, ParsedRelationshipEntry>,
  timingKind: MediaKind | undefined,
): MediaKind | undefined {
  const media = element.getElementsByTagNameNS(P14_NS, "media")[0];
  const id =
    media?.getAttributeNS(R_NS, "embed") || media?.getAttributeNS(R_NS, "link");
  const relationship = id ? relationships.get(id) : undefined;
  if (relationship?.Type !== REL_MEDIA) return timingKind;
  const internalPart =
    relationship.TargetMode === "Internal"
      ? resolvePartPath(part, relationship.Target)
      : undefined;
  const contentType =
    internalPart === undefined ? undefined : pkg.readContentType(internalPart);
  if (contentType?.startsWith("audio/")) return "audio";
  if (contentType?.startsWith("video/")) return "video";
  if (timingKind !== undefined) return timingKind;
  const path = relationship.Target.split(/[?#]/u, 1)[0] ?? "";
  if (/\.(wav|mp3|m4a)$/iu.test(path)) return "audio";
  if (/\.mp4$/iu.test(path)) return "video";
  return undefined;
}

export type ImportedMediaTiming = {
  readonly kind: MediaKind;
  readonly autoPlay: boolean;
  readonly loop: boolean;
  readonly duration?: { readonly milliseconds: number; readonly xpath: string };
  readonly volume?: number;
  readonly muted?: boolean;
  readonly showWhenStopped?: boolean;
};
