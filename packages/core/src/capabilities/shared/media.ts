import {
  CapabilityError,
  type BoundObjectCapability,
  type CapabilityInput,
  type CapabilityParseContext,
  type EmitContext,
  type EmitOutput,
  type ObjectResolution,
} from "#/kernel/capability.ts";
import type { MediaKind } from "#/kernel/pptx-read/media.ts";
import { P14_NS, REL_MEDIA, R_NS } from "#/kernel/pptx-read/namespaces.ts";
import { xmlEscape } from "#/kernel/pptx-write/xml.ts";
import type { ResolveWork } from "#/kernel/resolve-work.ts";

import type { LoadedImage } from "./image-decode.ts";
import {
  audioDeclarationPropsObjectSchema,
  mediaPlaybackPropsSchema,
  mediaPlaybackPropsShape,
  supportsMediaProperty,
  type MediaTrim,
} from "./media-schemas.ts";
import {
  readMediaSource,
  type DetectMedia,
  type LoadedMedia,
} from "./media-source.ts";
import {
  emitNativeTrimEnd,
  emitNativeTrimStart,
  isMediaTrimWithinDuration,
  maxMediaStopDelay,
  mediaStopDelay,
} from "./media-trim.ts";
import {
  bindPicture,
  emitImageModel,
  readImageSource,
  type ResolvedImageModel,
} from "./picture.ts";
import { compatiblePlaceholderRoles } from "./placeholder-roles.ts";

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
  const unknown = Object.keys(input.props).find(
    (key) => !supportsMediaProperty(options.kind, key),
  );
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
  const parsedHide =
    audioDeclarationPropsObjectSchema.shape.hideDuringShow.safeParse(
      input.props["hideDuringShow"],
    );
  if (!parsedHide.success) {
    throw new CapabilityError(
      "invalid-parameter",
      "hideDuringShow must be a boolean",
    );
  }
  const hideDuringShow = !isVideo && (parsedHide.data ?? autoPlay);
  const media = yield* readMediaSource(input.props["src"], options.detectMedia);
  const duration =
    media.kind === "embedded" ? media.format.duration : undefined;
  if (typeof trim?.end === "number" && duration === undefined) {
    if (loop) {
      throw new CapabilityError(
        "invalid-parameter",
        "Media trim.end needs a known clip duration for looping. Use { fromEnd: milliseconds } to trim from the end.",
        "trim.end",
        { field: "trim.end" },
      );
    }
    if (mediaStopDelay(trim.end, trim.start) > maxMediaStopDelay) {
      throw new CapabilityError(
        "invalid-parameter",
        `Media trim.end exceeds the native delay maximum of ${maxMediaStopDelay} milliseconds for media with unknown duration. Use { fromEnd: milliseconds } to trim from the end.`,
        "trim.end",
        { field: "trim.end" },
      );
    }
  }
  if (
    trim !== undefined &&
    duration !== undefined &&
    !isMediaTrimWithinDuration(trim, duration)
  ) {
    throw new CapabilityError(
      "invalid-parameter",
      "Media trim must describe a nonempty range within the clip duration",
    );
  }
  if (typeof trim?.end === "object") Object.freeze(trim.end);
  const playback: MediaPlayback = Object.freeze({
    autoPlay,
    loop,
    muted,
    volume,
    ...(trim === undefined ? {} : { trim: Object.freeze(trim) }),
  });
  const poster = options.defaultPoster();
  return yield* bindPicture(input, context, {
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
          relationshipType: REL_MEDIA,
        }
      : {
          externalTarget: media.externalUrl,
          relationshipType: REL_MEDIA,
        },
  );
  const { trim } = playback;
  const start = trim?.start;
  const duration =
    media.kind === "embedded" ? media.format.duration : undefined;
  const end = emitNativeTrimEnd(trim?.end, duration);
  const trimXml =
    start === undefined && trim?.end === undefined
      ? ""
      : `<p14:trim${start === undefined ? "" : ` st="${emitNativeTrimStart(start)}"`}${end === undefined ? "" : ` end="${end}"`}/>`;
  const relationship = media.kind === "embedded" ? "embed" : "link";
  const properties = `<a:${kind}File r:link="${xmlEscape(legacy)}"/><p:extLst><p:ext uri="${mediaExtensionUri}"><p14:media xmlns:p14="${P14_NS}" r:${relationship}="${xmlEscape(mediaId)}">${trimXml}</p14:media></p:ext></p:extLst>`;
  const output = emitImageModel(model.picture, context, {
    action: `<a:hlinkClick r:id="" action="${mediaAction}"/>`,
    properties,
  });
  const stopAfter =
    typeof trim?.end !== "number" || duration !== undefined
      ? undefined
      : mediaStopDelay(trim.end, start);
  const target = `<p:tgtEl><p:spTgt spid="${context.id}"/></p:tgtEl>`;
  const click = `<p:cond evt="onClick" delay="0">${target}</p:cond>`;
  const condition = '<p:stCondLst><p:cond delay="0"/></p:stCondLst>';
  const mediaAttributes = ` vol="${Math.round(playback.volume * 100000)}"${playback.muted ? ' mute="1"' : ""}${kind === "audio" ? ` showWhenStopped="${hideDuringShow ? 0 : 1}"` : ""}`;
  return {
    ...output,
    timing(ids) {
      const rootChildren: string[] = [];
      const mediaCommand = (
        preset: number,
        command: string,
        nodeType: "withEffect" | "clickEffect",
        delay = 0,
      ): string => {
        const startCondition = `<p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>`;
        return `<p:par><p:cTn id="${ids.take()}" presetID="${preset}" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="${nodeType}">${startCondition}<p:childTnLst><p:cmd type="call" cmd="${command}"><p:cBhvr><p:cTn id="${ids.take()}" dur="1" fill="hold"/>${target}</p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>`;
      };
      // PowerPoint ignores a media node duration as an absolute clip boundary.
      // An absolute endpoint without a source duration needs an explicit stop.
      const effects = (trigger: "withEffect" | "clickEffect"): string[] => [
        !playback.autoPlay && stopAfter === undefined
          ? mediaCommand(2, "togglePause", trigger)
          : mediaCommand(1, "playFrom(0.0)", trigger),
        ...(stopAfter !== undefined
          ? [mediaCommand(3, "stop", "withEffect", stopAfter)]
          : []),
      ];
      const startupEffects = playback.autoPlay ? effects("withEffect") : [];

      if (!playback.autoPlay) {
        const seq = ids.take();
        const group = ids.take();
        const step = ids.take();
        rootChildren.push(
          `<p:seq concurrent="1" nextAc="seek"><p:cTn id="${seq}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst>${click}</p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst><p:par><p:cTn id="${group}" fill="hold">${condition}<p:childTnLst><p:par><p:cTn id="${step}" fill="hold">${condition}<p:childTnLst>${effects("clickEffect").join("")}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:nextCondLst>${click}</p:nextCondLst></p:seq>`,
        );
      }
      const audioEnd =
        kind === "audio"
          ? '<p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst>'
          : "";
      rootChildren.push(
        `<p:${kind}><p:cMediaNode${mediaAttributes}><p:cTn id="${ids.take()}"${stopAfter === undefined ? "" : ` dur="${stopAfter}"`}${playback.loop ? ' repeatCount="indefinite"' : ""} fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>${audioEnd}</p:cTn>${target}</p:cMediaNode></p:${kind}>`,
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
