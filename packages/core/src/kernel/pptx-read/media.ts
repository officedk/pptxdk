import { A_NS, P14_NS, P_NS } from "#/kernel/pptx-read/namespaces.ts";
import type { XmlElementCursor } from "#/kernel/pptx-read/xml-reader.ts";

type XmlElement = XmlElementCursor["element"];

/** Identifies a native media picture without claiming any XML on the import cursor. */
export function mediaPictureKind(
  element: XmlElement,
): "video" | "audio" | "media" | undefined {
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

export type ImportedMediaTiming = {
  readonly kind: "audio" | "video";
  readonly autoPlay: boolean;
  readonly loop: boolean;
  readonly duration?: number;
  readonly volume?: number;
  readonly muted?: boolean;
  readonly showWhenStopped?: boolean;
};
