import type { ImportDiagnostic } from "#/kernel/pptx-read/diagnostics.ts";
import {
  mediaPictureKind,
  type ImportedMediaTiming,
} from "#/kernel/pptx-read/media.ts";
import { P_NS } from "#/kernel/pptx-read/namespaces.ts";
import { peekShapeTreeObjectIdentity } from "#/kernel/pptx-read/resources.ts";
import type { XmlElementCursor } from "#/kernel/pptx-read/xml-reader.ts";

type XmlElement = XmlElementCursor["element"];

function descendants(element: XmlElement, name: string): XmlElement[] {
  return Array.from(element.getElementsByTagNameNS(P_NS, name));
}

function targetIds(element: XmlElement): readonly number[] {
  return [
    ...new Set(
      descendants(element, "spTgt").map((target) =>
        Number(target.getAttribute("spid")),
      ),
    ),
  ];
}

function isMediaNode(element: XmlElement): boolean {
  return (
    element.namespaceURI === P_NS &&
    (element.localName === "video" || element.localName === "audio")
  );
}

function readBool(raw: string | null): boolean | undefined {
  if (raw === "1" || raw === "true") return true;
  if (raw === "0" || raw === "false") return false;
  return undefined;
}

const graphicBehaviors = new Set([
  "anim",
  "animClr",
  "animEffect",
  "animMotion",
  "animRot",
  "animScale",
  "set",
]);

type MediaTimingImport = {
  readonly bySpid: ReadonlyMap<number, ImportedMediaTiming>;
  readonly mediaSpids: ReadonlySet<number>;
  readonly rootBranches: ReadonlySet<XmlElement>;
};

export function readMediaTiming(
  slide: XmlElementCursor,
  slideIndex: number,
  diagnostics: ImportDiagnostic[],
  hasGraphicTimingReader: boolean,
): MediaTimingImport {
  const mediaPictures = new Map<
    number,
    ReturnType<typeof peekShapeTreeObjectIdentity>
  >();
  for (const picture of descendants(slide.element, "pic")) {
    if (mediaPictureKind(picture) === undefined) continue;
    const identity = peekShapeTreeObjectIdentity(picture);
    if (identity.objectId !== undefined)
      mediaPictures.set(identity.objectId, identity);
  }
  const bySpid = new Map<number, ImportedMediaTiming>();
  const rootBranches = new Set<XmlElement>();
  const result = {
    bySpid,
    mediaSpids: new Set(mediaPictures.keys()),
    rootBranches,
  };
  const timingElement = descendants(slide.element, "timing").find(
    (element) => element.parentNode === slide.element,
  );
  if (timingElement === undefined) return result;

  const nativeMedia = descendants(timingElement, "*").filter(isMediaNode);
  if (mediaPictures.size === 0 && nativeMedia.length === 0) return result;

  const timing = slide.child(P_NS, "timing")!;
  const root = timing
    .child(P_NS, "tnLst")
    ?.child(P_NS, "par")
    ?.child(P_NS, "cTn");
  const rootChildren = root?.child(P_NS, "childTnLst");
  if (rootChildren === undefined) return result;

  const report = (
    element: XmlElement,
    mechanismHint: string,
    spid?: number,
  ): void => {
    const identity = spid === undefined ? undefined : mediaPictures.get(spid);
    diagnostics.push({
      code: "unsupported-mechanism",
      category: "unsupported",
      disposition: "omitted",
      location: {
        part: slide.part,
        slideIndex,
        xpath: `${timing.xpath}//p:${element.localName}`,
        ...(spid === undefined ? {} : { objectId: spid }),
        ...(identity?.objectName === undefined
          ? {}
          : { objectName: identity.objectName }),
      },
      namespaceUri: P_NS,
      localName: element.localName ?? element.tagName,
      mechanismHint,
    });
  };

  const clickTargets = new Set<number>();
  const directBranches = rootChildren.matchingChildren((element) => {
    if (element.namespaceURI !== P_NS) return false;
    if (isMediaNode(element)) return true;
    const timeNode = descendants(element, "cTn")[0];
    const nodeType = timeNode?.getAttribute("nodeType");
    const branches = descendants(element, "*");
    if (
      nodeType === "mainSeq" ||
      branches.some((node) => graphicBehaviors.has(node.localName ?? ""))
    )
      return false;
    if (nodeType === "interactiveSeq") {
      const ids = targetIds(element);
      const spid = ids[0];
      const clickedObject = descendants(timeNode!, "cond").some(
        (condition) =>
          condition.getAttribute("evt") === "onClick" &&
          targetIds(condition).includes(spid!),
      );
      if (
        ids.length !== 1 ||
        spid === undefined ||
        !mediaPictures.has(spid) ||
        !clickedObject ||
        !branches.some(
          (branch) => isMediaNode(branch) || branch.localName === "cmd",
        )
      )
        return false;
      clickTargets.add(spid);
      return true;
    }
    return branches.some(isMediaNode);
  });
  const acceptedMedia = new Set<XmlElement>();
  for (const branch of directBranches) {
    rootBranches.add(branch.element);
    branch.suppressUnconsumed();
    for (const media of isMediaNode(branch.element)
      ? [branch.element]
      : descendants(branch.element, "*").filter(isMediaNode)) {
      acceptedMedia.add(media);
    }
  }

  for (const media of nativeMedia) {
    const mediaNode = descendants(media, "cMediaNode")[0];
    const spid = targetIds(media)[0];
    if (
      !acceptedMedia.has(media) ||
      mediaNode === undefined ||
      spid === undefined ||
      !mediaPictures.has(spid)
    ) {
      report(
        media,
        acceptedMedia.has(media)
          ? "invalid-media-timing-target"
          : "unsupported-media-timing-placement",
        spid,
      );
      continue;
    }
    const selected = bySpid.get(spid);
    if (selected !== undefined) {
      report(media, "duplicate-media-timing", spid);
      continue;
    }
    const timeNode = descendants(mediaNode, "cTn")[0];
    const rawVolume = mediaNode.getAttribute("vol");
    const volume =
      rawVolume === null || rawVolume === ""
        ? undefined
        : Number(rawVolume) / 100_000;
    const muted = readBool(mediaNode.getAttribute("mute"));
    const showWhenStopped = readBool(mediaNode.getAttribute("showWhenStopped"));
    const starts =
      timeNode === undefined
        ? []
        : descendants(timeNode, "stCondLst").flatMap((list) =>
            descendants(list, "cond"),
          );
    bySpid.set(spid, {
      kind: media.localName === "video" ? "video" : "audio",
      autoPlay:
        !clickTargets.has(spid) &&
        (starts.length === 0 ||
          starts.some((cond) => cond.getAttribute("delay") === "0")),
      loop: timeNode?.getAttribute("repeatCount") === "indefinite",
      ...(volume !== undefined &&
      Number.isFinite(volume) &&
      volume >= 0 &&
      volume <= 1
        ? { volume }
        : {}),
      ...(muted === undefined ? {} : { muted }),
      ...(showWhenStopped === undefined ? {} : { showWhenStopped }),
    });
  }

  const graphicTargetsHandledByMotion = new Set<XmlElement>();
  for (const timeNode of descendants(timing.element, "cTn")) {
    if (timeNode.getAttribute("nodeType") !== "mainSeq") continue;
    if (hasGraphicTimingReader) {
      for (const behavior of descendants(timeNode, "*")) {
        graphicTargetsHandledByMotion.add(behavior);
      }
    }
    for (const command of descendants(timeNode, "cmd")) {
      const spid = targetIds(command).find((id) => mediaPictures.has(id));
      if (spid !== undefined) report(command, "media-in-main-sequence", spid);
    }
  }
  for (const behavior of descendants(timing.element, "*")) {
    if (
      !graphicBehaviors.has(behavior.localName ?? "") ||
      graphicTargetsHandledByMotion.has(behavior)
    )
      continue;
    const spid = targetIds(behavior).find((id) => mediaPictures.has(id));
    if (spid !== undefined) report(behavior, "graphic-motion-on-media", spid);
  }

  // A selected media reader may be the sole timing consumer for an otherwise media-only page.
  if (
    directBranches.length > 0 &&
    Array.from(rootChildren.element.childNodes).filter(
      (node) => node.nodeType === 1,
    ).length === directBranches.length
  ) {
    root?.suppressUnconsumed();
  }
  return result;
}
