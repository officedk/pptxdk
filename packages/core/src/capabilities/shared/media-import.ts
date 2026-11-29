import type { CommonNode } from "#/kernel/document.ts";
import { bytesSha256 } from "#/kernel/font-seal.ts";
import {
  A_NS,
  P14_NS,
  P_NS,
  R_NS,
  peekShapeTreeObjectIdentity,
  resolveExternalRelationshipTarget,
  resolveInternalRelationshipTarget,
  type ImportDiagnostic,
  type ImportLocation,
  type ShapeTreeImportContext,
  type ShapeTreeImportOutcome,
} from "#/kernel/pptx-read/index.ts";
import { REL_MEDIA } from "#/kernel/pptx-read/namespaces.ts";

import type { ImageDeclarationProps, ImageSource } from "./image-schemas.ts";
import {
  mediaTrimSchema,
  type MediaPlaybackProps,
  type MediaTrim,
} from "./media-schemas.ts";
import {
  importNativeTrimEnd,
  isMediaTrimWithinDuration,
  maxMediaStopDelay,
  mediaStopDelay,
  parseNativeTrimTime,
  trimTimeNumber,
} from "./media-trim.ts";
import { mediaExtensionUri, type MediaPictureOptions } from "./media.ts";
import { readPicture } from "./picture-import.ts";

export type ImportedMediaPicture = Omit<ImageDeclarationProps, "src" | "link"> &
  MediaPlaybackProps & {
    readonly src: ImageSource;
    readonly poster?: ImageSource;
    readonly hideDuringShow?: boolean;
  };

function hasPosterModifications({
  crop,
  geometry,
  style,
}: ImageDeclarationProps): boolean {
  return (
    crop !== undefined ||
    geometry !== undefined ||
    Object.keys(style ?? {}).some(
      (key) =>
        key !== "position" &&
        key !== "left" &&
        key !== "top" &&
        key !== "width" &&
        key !== "height",
    )
  );
}

/** Reads an embedded or linked media resource and its authorable picture surface. */
export function readMediaPicture(
  context: ShapeTreeImportContext,
  options: MediaPictureOptions & {
    createNode(
      props: ImportedMediaPicture,
      location: ImportLocation,
      diagnostics: ImportDiagnostic[],
    ): CommonNode;
  },
): ShapeTreeImportOutcome {
  const { cursor, part, slideIndex } = context;
  const { kind } = options;
  const identity = peekShapeTreeObjectIdentity(cursor.element);
  const location: ImportLocation = {
    part,
    xpath: cursor.xpath,
    slideIndex,
    ...identity,
  };
  const nvPr = cursor.child(P_NS, "nvPicPr")?.child(P_NS, "nvPr");
  const fileId = nvPr?.child(A_NS, `${kind}File`)?.attr("link", R_NS);
  const extLst = nvPr?.child(P_NS, "extLst");
  const media = extLst
    ?.children(P_NS, "ext")
    .find((ext) => ext.element.getAttribute("uri") === mediaExtensionUri);
  media?.consumeAttr("uri");
  const nativeMedia = media?.child(P14_NS, "media");
  const embedId = nativeMedia?.attr("embed", R_NS);
  const linkId = nativeMedia?.attr("link", R_NS);
  const relationId = (embedId || linkId || fileId) ?? "";
  const relType = embedId || linkId ? REL_MEDIA : `${R_NS}/${kind}`;
  const relationships = context.relationships ?? new Map();
  const targetRel = relationships.get(relationId);
  let src: ImageSource;
  let duration: number | undefined;
  if (targetRel?.TargetMode === "External" && !embedId) {
    const resource = resolveExternalRelationshipTarget(
      relationships,
      relationId,
      location,
      relType,
    );
    if (!resource.ok) return { diagnostics: [resource.diagnostic] };
    if (resource.target.trim() === "" || resource.target === "NULL") {
      return {
        diagnostics: [
          {
            code: "corrupt-part",
            category: "corrupt-input",
            disposition: "omitted",
            location,
          },
        ],
      };
    }
    src = { externalUrl: resource.target };
  } else {
    const resource = resolveInternalRelationshipTarget(
      context.package,
      relationships,
      part,
      relationId,
      location,
      relType,
    );
    if (!resource.ok) return { diagnostics: [resource.diagnostic] };
    const format = options.detectMedia(resource.bytes);
    if (format === undefined) {
      return {
        diagnostics: [
          {
            code: "corrupt-part",
            category: "corrupt-input",
            disposition: "omitted",
            location,
            cascaded: [
              { location: { part: resource.targetPart }, role: "media" },
            ],
          },
        ],
      };
    }
    src = resource.bytes;
    duration = format.duration;
  }

  const diagnostics: ImportDiagnostic[] = [];
  const nativeTrim = nativeMedia?.child(P14_NS, "trim");
  const rawStart = nativeTrim?.attr("st");
  const rawEnd = nativeTrim?.attr("end");
  const parsedStart = parseNativeTrimTime(rawStart);
  const start =
    parsedStart === undefined ? undefined : trimTimeNumber(parsedStart);
  const removed = parseNativeTrimTime(rawEnd);
  const selectedTiming =
    identity.objectId === undefined
      ? undefined
      : context.mediaTiming?.get(identity.objectId);
  const timing = selectedTiming?.kind === kind ? selectedTiming : undefined;
  const validStart =
    rawStart === undefined ||
    (start !== undefined && (duration === undefined || start < duration));
  // Older SDK files pair a trim marker with a media duration for absolute endpoints.
  const legacyEndpoint =
    duration === undefined && nativeTrim !== undefined && rawEnd === undefined
      ? timing?.duration
      : undefined;

  const startTrim = validStart && start !== undefined ? { start } : {};
  let end: MediaTrim["end"];
  if (removed !== undefined) {
    end = importNativeTrimEnd(
      removed,
      duration,
      validStart ? parsedStart : undefined,
    );
  }
  if (legacyEndpoint !== undefined) {
    const endpoint = (startTrim.start ?? 0) + legacyEndpoint.milliseconds;
    if (
      legacyEndpoint.milliseconds > maxMediaStopDelay ||
      mediaStopDelay(endpoint, startTrim.start) > maxMediaStopDelay
    ) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "recovered",
        location: { ...location, xpath: legacyEndpoint.xpath },
        attributeOrElement: "p:cTn/@dur",
        rawValue: String(legacyEndpoint.milliseconds),
      });
    } else if (timing?.loop) {
      diagnostics.push({
        code: "compatibility-fallback",
        category: "unsupported",
        disposition: "fallback",
        location: { ...location, xpath: legacyEndpoint.xpath },
        preferredMechanism:
          "absolute-media-trim-end-with-unknown-duration-and-loop",
        selectedFallback: "looping-media-without-trim-end",
        loss: { lost: "native-mechanism", retainedAs: kind },
      });
    } else {
      end = endpoint;
    }
  }

  const checkedTrim = mediaTrimSchema.safeParse({ ...startTrim, end });
  const validTrim =
    checkedTrim.success &&
    (duration === undefined ||
      isMediaTrimWithinDuration(checkedTrim.data, duration));
  if (
    !validTrim ||
    !validStart ||
    (rawEnd !== undefined && end === undefined)
  ) {
    diagnostics.push({
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "recovered",
      location: { ...location, xpath: nativeTrim?.xpath ?? cursor.xpath },
      attributeOrElement: "p14:trim",
      rawValue: JSON.stringify({ st: rawStart, end: rawEnd }),
    });
  }
  const trim =
    validTrim && end !== undefined ? { ...startTrim, end } : startTrim;
  const picture = readPicture(context, {
    objectKind: kind,
    createNode(props) {
      const { src: artwork, link: _link, ...surface } = props;
      const poster =
        artwork instanceof Uint8Array &&
        !hasPosterModifications(props) &&
        bytesSha256(artwork) === bytesSha256(options.defaultPoster().bytes)
          ? undefined
          : artwork;
      return options.createNode(
        {
          ...surface,
          src,
          ...(poster === undefined ? {} : { poster }),
          ...(Object.keys(trim).length === 0 ? {} : { trim }),
          ...(timing === undefined
            ? {}
            : {
                autoPlay: timing.autoPlay,
                loop: timing.loop,
                ...(timing.volume === undefined
                  ? {}
                  : { volume: timing.volume }),
                ...(timing.muted === undefined ? {} : { muted: timing.muted }),
                ...(kind !== "audio" || timing.showWhenStopped === undefined
                  ? {}
                  : { hideDuringShow: !timing.showWhenStopped }),
              }),
        },
        location,
        diagnostics,
      );
    },
  });
  return {
    ...picture,
    diagnostics: [...diagnostics, ...(picture.diagnostics ?? [])],
  };
}
