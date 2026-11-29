import type { ImportDiagnostic } from "#/kernel/pptx-read/diagnostics.ts";
import {
  mediaPictureKind,
  type ImportedMediaTiming,
} from "#/kernel/pptx-read/media.ts";
import { P_NS } from "#/kernel/pptx-read/namespaces.ts";
import { peekShapeTreeObjectIdentity } from "#/kernel/pptx-read/resources.ts";
import { ooxmlNonNegativeIntSchema } from "#/kernel/pptx-read/xml-fragments.ts";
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

function pChildren(
  element: XmlElement | undefined,
  name: string,
): XmlElement[] {
  return element === undefined
    ? []
    : descendants(element, name).filter(
        (child) => child.parentNode === element,
      );
}

function startsWithMainSequence(
  step: XmlElement,
  mainSequenceId: string,
): boolean {
  const start = pChildren(step, "stCondLst")[0];
  const conditions = pChildren(start, "cond");
  const entry = conditions.find(
    (condition) =>
      condition.getAttribute("evt") === "onBegin" &&
      Number(condition.getAttribute("delay")) === 0 &&
      pChildren(condition, "tn")[0]?.getAttribute("val") === mainSequenceId,
  );
  return (
    entry !== undefined &&
    conditions.every(
      (condition) =>
        condition === entry ||
        (!condition.getAttribute("evt") &&
          condition.getAttribute("delay") === "indefinite" &&
          condition.childNodes.length === 0),
    )
  );
}

function readStartupCommands(
  step: XmlElement,
  mediaSpids: ReadonlySet<number>,
): ReadonlyMap<XmlElement, number> | undefined {
  const nodes = descendants(pChildren(step, "childTnLst")[0] ?? step, "*");
  const effects = nodes.filter(
    (node) => node.localName === "cTn" && node.hasAttribute("presetID"),
  );
  if (
    effects.length === 0 ||
    nodes.some(
      (node) =>
        graphicBehaviors.has(node.localName ?? "") ||
        (node.localName === "cond" &&
          (node.getAttribute("evt") || pChildren(node, "tn").length > 0)),
    )
  )
    return undefined;

  const startup = new Map<XmlElement, number>();
  const playTargets = new Set<number>();
  const stopTargets = new Set<number>();
  const stopConditions = new Set<XmlElement>();
  for (const effect of effects) {
    const [command, ...more] = pChildren(
      pChildren(effect, "childTnLst")[0],
      "cmd",
    );
    if (
      effect.getAttribute("nodeType") !== "withEffect" ||
      effect.getAttribute("presetClass") !== "mediacall" ||
      command === undefined ||
      more.length > 0 ||
      command.getAttribute("type") !== "call"
    )
      return undefined;

    const [spid, ...others] = targetIds(command);
    if (spid === undefined || others.length > 0 || !mediaSpids.has(spid))
      return undefined;
    const call = command.getAttribute("cmd") ?? "";
    if (/^(?:play|playFrom\(0(?:\.0+)?\))$/u.test(call)) {
      playTargets.add(spid);
    } else if (call === "stop" && effect.getAttribute("presetID") === "3") {
      const [condition, ...others] = pChildren(
        pChildren(effect, "stCondLst")[0],
        "cond",
      );
      if (
        condition === undefined ||
        others.length > 0 ||
        !(Number(condition.getAttribute("delay")) > 0) ||
        condition.firstChild !== null
      )
        return undefined;
      stopTargets.add(spid);
      stopConditions.add(condition);
    } else {
      return undefined;
    }
    startup.set(command, spid);
  }
  return startup.size ===
    nodes.filter((node) => node.localName === "cmd").length &&
    [...stopTargets].every((spid) => playTargets.has(spid)) &&
    nodes.every(
      (node) =>
        node.localName !== "cond" ||
        stopConditions.has(node) ||
        Number(node.getAttribute("delay")) === 0,
    )
    ? startup
    : undefined;
}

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

  const automaticTargets = new Set<number>();
  const startupCommands = new Set<XmlElement>();
  let consumedMainSequence = false;
  const mainSeqElement = pChildren(rootChildren.element, "seq").find(
    (seq) => pChildren(seq, "cTn")[0]?.getAttribute("nodeType") === "mainSeq",
  );
  const mainTimeNode = pChildren(mainSeqElement, "cTn")[0];
  const mainSequenceId = mainTimeNode?.getAttribute("id");
  if (
    mainSeqElement !== undefined &&
    mainTimeNode !== undefined &&
    mainSequenceId
  ) {
    const stepList = pChildren(mainTimeNode, "childTnLst")[0];
    const steps = pChildren(stepList, "par");
    const mediaEntryGroups = new Set<XmlElement>();
    for (const wrapper of steps) {
      const step = pChildren(wrapper, "cTn")[0];
      if (step === undefined || !startsWithMainSequence(step, mainSequenceId))
        break;
      const commands = readStartupCommands(step, result.mediaSpids);
      if (commands === undefined) continue;

      mediaEntryGroups.add(wrapper);
      for (const [command, spid] of commands) {
        startupCommands.add(command);
        automaticTargets.add(spid);
      }
    }
    // This empty sequence lets PowerPoint dispatch media clicks without adding a motion step.
    const emptyMediaSequence =
      !hasGraphicTimingReader &&
      clickTargets.size > 0 &&
      Array.from(mainTimeNode.childNodes).every(
        (node) => node.nodeType !== 1,
      ) &&
      Array.from(mainSeqElement.childNodes).every(
        (node) =>
          node.nodeType !== 1 ||
          node === mainTimeNode ||
          (node.namespaceURI === P_NS &&
            (node.localName === "prevCondLst" ||
              node.localName === "nextCondLst")),
      );
    if (mediaEntryGroups.size > 0 || emptyMediaSequence) {
      const [sequence] = rootChildren.matchingChildren(
        (node) => node === mainSeqElement,
      );
      const mainNode = sequence?.child(P_NS, "cTn");
      const stepListCursor = mainNode?.child(P_NS, "childTnLst");
      for (const entry of stepListCursor?.matchingChildren((node) =>
        mediaEntryGroups.has(node),
      ) ?? []) {
        rootBranches.add(entry.element);
        entry.suppressUnconsumed();
      }
      consumedMainSequence =
        Array.from(stepList?.childNodes ?? []).filter(
          (node) => node.nodeType === 1,
        ).length === mediaEntryGroups.size;
      if (consumedMainSequence && sequence !== undefined) {
        rootBranches.add(sequence.element);
        sequence.suppressUnconsumed();
        mainNode?.suppressUnconsumed();
      }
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
    const rawDuration = timeNode?.getAttribute("dur");
    const duration =
      rawDuration === undefined || rawDuration === null || rawDuration === ""
        ? Number.NaN
        : Number(rawDuration);
    const rawVolume = mediaNode.getAttribute("vol");
    // Media nodes with an omitted volume play at half volume in PowerPoint.
    let volume = 0.5;
    if (rawVolume !== null) {
      const integer = rawVolume
        .replace(/^[ \t\r\n]+|[ \t\r\n]+$/gu, "")
        .replace(/^\+(?=\d)/u, "");
      const parsed = ooxmlNonNegativeIntSchema.safeParse(integer);
      if (parsed.success && parsed.data <= 100_000) {
        volume = parsed.data / 100_000;
      } else {
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "recovered",
          location: {
            part: slide.part,
            slideIndex,
            ...mediaPictures.get(spid),
            xpath: `${timing.descendantXpath(mediaNode)}/@vol`,
          },
          attributeOrElement: "p:cMediaNode/@vol",
          rawValue: rawVolume,
        });
      }
    }
    const muted = readBool(mediaNode.getAttribute("mute"));
    const rawShowWhenStopped = mediaNode.getAttribute("showWhenStopped");
    // CT_TLCommonMediaNodeData defaults to showing the native media icon.
    const showWhenStopped =
      rawShowWhenStopped === null || rawShowWhenStopped === ""
        ? true
        : readBool(rawShowWhenStopped);
    const starts =
      timeNode === undefined
        ? []
        : descendants(timeNode, "stCondLst").flatMap((list) =>
            descendants(list, "cond"),
          );
    bySpid.set(spid, {
      kind: media.localName === "video" ? "video" : "audio",
      autoPlay:
        automaticTargets.has(spid) ||
        (!clickTargets.has(spid) &&
          (starts.length === 0 ||
            starts.some((cond) => cond.getAttribute("delay") === "0"))),
      loop: timeNode?.getAttribute("repeatCount") === "indefinite",
      ...(timeNode !== undefined && Number.isFinite(duration) && duration > 0
        ? {
            duration: {
              milliseconds: duration,
              xpath: `${timing.descendantXpath(timeNode)}/@dur`,
            },
          }
        : {}),
      volume,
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
      if (startupCommands.has(command)) continue;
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
    rootBranches.size > 0 &&
    Array.from(rootChildren.element.childNodes).filter(
      (node) => node.nodeType === 1,
    ).length ===
      directBranches.length + Number(consumedMainSequence)
  ) {
    root?.suppressUnconsumed();
  }
  return result;
}
