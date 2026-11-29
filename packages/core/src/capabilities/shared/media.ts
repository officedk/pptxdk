import {
  CapabilityError,
  type BoundObjectCapability,
  type CapabilityInput,
  type CapabilityParseContext,
  type EmitContext,
  type EmitOutput,
  type ObjectResolution,
} from "#/kernel/capability.ts";
import { P14_NS, R_NS } from "#/kernel/pptx-read/namespaces.ts";
import { xmlEscape } from "#/kernel/pptx-write/xml.ts";
import type { ResolveWork } from "#/kernel/resolve-work.ts";

import type { LoadedImage } from "./image-decode.ts";
import {
  mediaPlaybackPropsSchema,
  mediaPlaybackPropsShape,
  type MediaTrim,
} from "./media-schemas.ts";
import {
  readMediaSource,
  type DetectMedia,
  type LoadedMedia,
} from "./media-source.ts";
import {
  bindPicture,
  emitImageModel,
  readImageSource,
  type ResolvedImageModel,
} from "./picture.ts";
import { compatiblePlaceholderRoles } from "./placeholder-roles.ts";

export type MediaKind = "video" | "audio";

export const mediaRelationshipType =
  "http://schemas.microsoft.com/office/2007/relationships/media";
export const mediaExtensionUri = "{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}";
export const mediaAction = "ppaction://media";

export type MediaPictureOptions = {
  readonly kind: MediaKind;
  readonly defaultPoster: () => LoadedImage;
  readonly detectMedia: DetectMedia;
};

export type MediaPlayback = {
  readonly autoPlay: boolean;
  readonly loop: boolean;
  readonly muted: boolean;
  readonly volume: number;
  readonly trim?: MediaTrim;
};

export type MediaPictureModel = {
  readonly kind: MediaKind;
  readonly picture: ResolvedImageModel;
  readonly media: LoadedMedia;
  readonly playback: MediaPlayback;
  readonly hideDuringShow: boolean;
};

type MediaResourceObservation =
  | { readonly kind: "embedded" }
  | { readonly kind: "external"; readonly url: string };

export function mediaResourceObservation(
  media: LoadedMedia,
): MediaResourceObservation {
  return media.kind === "embedded"
    ? { kind: "embedded" }
    : { kind: "external", url: media.externalUrl };
}

/** Binds a video or audio surface using common poster layout and standalone playback rules. */
export function* bindMediaPicture(
  input: CapabilityInput,
  context: CapabilityParseContext,
  options: MediaPictureOptions & {
    resolve(
      model: MediaPictureModel,
      picture: ObjectResolution,
    ): ObjectResolution;
  },
): ResolveWork<BoundObjectCapability> {
  const isVideo = options.kind === "video";
  const label = isVideo ? "Video" : "Audio";
  const allowed = new Set([
    "id",
    "name",
    "alt",
    "style",
    "src",
    "poster",
    ...Object.keys(mediaPlaybackPropsShape),
    ...(isVideo
      ? ["placeholder", "morphKey", "fit", "crop", "geometry"]
      : ["hideDuringShow"]),
  ]);
  const unknown = Object.keys(input.props).find((key) => !allowed.has(key));
  if (unknown !== undefined) {
    throw new CapabilityError(
      "unknown-parameter",
      `${label} contains unsupported parameter ${unknown}`,
    );
  }
  if (
    input.children.some((child) => "props" in child || child.text.trim() !== "")
  ) {
    throw new CapabilityError(
      "unsupported-children",
      `${label} does not accept children`,
    );
  }
  const role = context.placeholder?.nativeRef.type;
  if (
    role !== undefined &&
    (!isVideo || !compatiblePlaceholderRoles.video.has(role))
  ) {
    throw new CapabilityError(
      "incompatible-placeholder-content",
      `${label} cannot be bound to ${role} placeholder`,
    );
  }
  const parsed = mediaPlaybackPropsSchema.safeParse(
    Object.fromEntries(
      Object.keys(mediaPlaybackPropsShape).map((name) => [
        name,
        input.props[name],
      ]),
    ),
  );
  if (!parsed.success) {
    throw new CapabilityError(
      "invalid-parameter",
      parsed.error.issues[0]?.message ?? "Invalid media playback",
    );
  }
  const {
    autoPlay = false,
    loop = false,
    muted = false,
    volume = muted ? 0 : 1,
    trim,
  } = parsed.data;
  const hide = input.props["hideDuringShow"];
  if (hide !== undefined && typeof hide !== "boolean") {
    throw new CapabilityError(
      "invalid-parameter",
      "hideDuringShow must be a boolean",
    );
  }
  const hideDuringShow = !isVideo && (hide ?? autoPlay);
  const media = yield* readMediaSource(input.props["src"], options.detectMedia);
  const duration =
    media.kind === "embedded" ? media.format.duration : undefined;
  if (
    trim !== undefined &&
    duration !== undefined &&
    ((trim.start ?? 0) > duration || (trim.end ?? 0) > duration)
  ) {
    throw new CapabilityError(
      "invalid-parameter",
      "Media trim range must be within the clip duration",
    );
  }
  const playback: MediaPlayback = Object.freeze({
    autoPlay,
    loop,
    muted,
    volume,
    ...(trim === undefined ? {} : { trim: Object.freeze(trim) }),
  });
  const poster = options.defaultPoster();
  const pictureInput = isVideo
    ? input
    : {
        ...input,
        props: {
          ...input.props,
          // Audio has independent default axes, even with a non-square custom poster.
          style: {
            width: 40,
            height: 40,
            ...(input.props["style"] as object | undefined),
          },
        },
      };
  return yield* bindPicture(pictureInput, context, {
    label,
    externalSize: { width: poster.width, height: poster.height },
    *readSource() {
      const source = input.props["poster"];
      return source === undefined
        ? { kind: "embedded", ...poster }
        : yield* readImageSource(source);
    },
    resolve(picture, resolution) {
      return options.resolve(
        { kind: options.kind, picture, media, playback, hideDuringShow },
        resolution,
      );
    },
  });
}

export function emitMediaPicture(
  model: MediaPictureModel,
  context: EmitContext,
): EmitOutput {
  const { kind, media, playback, hideDuringShow } = model;
  const legacy = context.registerResource(
    media.kind === "embedded"
      ? {
          bytes: media.bytes,
          extension: media.format.extension,
          contentType: media.format.contentType,
          relationshipType: `${R_NS}/${kind}`,
        }
      : {
          externalTarget: media.externalUrl,
          relationshipType: `${R_NS}/${kind}`,
        },
  );
  const mediaId = context.registerResource(
    media.kind === "embedded"
      ? {
          bytes: media.bytes,
          extension: media.format.extension,
          contentType: media.format.contentType,
          relationshipType: mediaRelationshipType,
        }
      : {
          externalTarget: media.externalUrl,
          relationshipType: mediaRelationshipType,
        },
  );
  const { trim } = playback;
  const start = trim?.start;
  const duration =
    media.kind === "embedded" ? media.format.duration : undefined;
  // PresentationML trim end counts backwards from the end of the underlying asset.
  const end =
    trim?.end === undefined || duration === undefined
      ? undefined
      : duration - trim.end;
  const trimXml =
    start === undefined && trim?.end === undefined
      ? ""
      : `<p14:trim${start === undefined ? "" : ` st="${decimalTime(start)}"`}${end === undefined ? "" : ` end="${decimalTime(end)}"`}/>`;
  const relationship = media.kind === "embedded" ? "embed" : "link";
  const properties = `<a:${kind}File r:link="${xmlEscape(legacy)}"/><p:extLst><p:ext uri="${mediaExtensionUri}"><p14:media xmlns:p14="${P14_NS}" r:${relationship}="${xmlEscape(mediaId)}">${trimXml}</p14:media></p:ext></p:extLst>`;
  const output = emitImageModel(model.picture, context, {
    action: `<a:hlinkClick r:id="" action="${mediaAction}"/>`,
    properties,
  });
  const stopAfter =
    trim?.end === undefined || duration !== undefined
      ? undefined
      : trim.end - (start ?? 0);
  const target = `<p:tgtEl><p:spTgt spid="${context.id}"/></p:tgtEl>`;
  const click = `<p:cond evt="onClick" delay="0">${target}</p:cond>`;
  const condition = '<p:stCondLst><p:cond delay="0"/></p:stCondLst>';
  const mediaAttributes = ` vol="${Math.round(playback.volume * 100000)}"${playback.muted ? ' mute="1"' : ""}${kind === "audio" ? ` showWhenStopped="${hideDuringShow ? 0 : 1}"` : ""}`;
  return {
    ...output,
    timing(ids) {
      const rootChildren: string[] = [];
      const startupEffects = playback.autoPlay
        ? [
            `<p:par><p:cTn id="${ids.take()}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="withEffect">${condition}<p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="${ids.take()}" dur="1" fill="hold"/>${target}</p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>`,
          ]
        : [];

      if (!playback.autoPlay) {
        const seq = ids.take();
        const group = ids.take();
        const step = ids.take();
        const effect = ids.take();
        const command = ids.take();
        rootChildren.push(
          `<p:seq concurrent="1" nextAc="seek"><p:cTn id="${seq}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst>${click}</p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst><p:par><p:cTn id="${group}" fill="hold">${condition}<p:childTnLst><p:par><p:cTn id="${step}" fill="hold">${condition}<p:childTnLst><p:par><p:cTn id="${effect}" presetID="2" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="clickEffect">${condition}<p:childTnLst><p:cmd type="call" cmd="togglePause"><p:cBhvr><p:cTn id="${command}" dur="1" fill="hold"/>${target}</p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:nextCondLst>${click}</p:nextCondLst></p:seq>`,
        );
      }
      const audioEnd =
        kind === "audio"
          ? '<p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst>'
          : "";
      rootChildren.push(
        `<p:${kind}><p:cMediaNode${mediaAttributes}><p:cTn id="${ids.take()}"${stopAfter === undefined ? "" : ` dur="${Math.round(stopAfter)}"`}${playback.loop ? ' repeatCount="indefinite"' : ""} fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>${audioEnd}</p:cTn>${target}</p:cMediaNode></p:${kind}>`,
      );
      // PowerPoint needs a main sequence to dispatch object clicks to the interactive sequence.
      return {
        rootChildren,
        startupEffects,
        requiresMainSequence: !playback.autoPlay,
      };
    },
  };
}

function decimalTime(time: number): string {
  return time.toLocaleString("en-US", {
    useGrouping: false,
    maximumFractionDigits: 10,
  });
}
