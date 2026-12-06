import type { AuthorValueExemption } from "./author-value-coverage.ts";

const containerOnlyStyleReason =
  "Footer placeholder styles are text styles: flex and grid container layout values are accepted by the shared style schema but no footer writer consumes them, so the emitted package is byte-identical with or without the value.";

const footerContainerValues = {
  alignContent: [
    "center",
    "end",
    "flex-end",
    "flex-start",
    "space-around",
    "space-between",
    "space-evenly",
    "start",
    "stretch",
  ],
  alignItems: [
    "baseline",
    "center",
    "end",
    "flex-end",
    "flex-start",
    "start",
    "stretch",
  ],
  alignSelf: [
    "auto",
    "baseline",
    "center",
    "end",
    "flex-end",
    "flex-start",
    "start",
    "stretch",
  ],
  display: ["flex", "grid"],
  flexDirection: ["column", "column-reverse", "row", "row-reverse"],
  flexWrap: ["nowrap", "wrap"],
  justifyContent: [
    "center",
    "end",
    "flex-end",
    "flex-start",
    "space-around",
    "space-between",
    "space-evenly",
    "start",
  ],
  justifyItems: ["center", "end", "flex-end", "flex-start", "start", "stretch"],
  justifySelf: [
    "auto",
    "center",
    "end",
    "flex-end",
    "flex-start",
    "start",
    "stretch",
  ],
} as const;

const footerSlotPaths = [
  "dateTime.style",
  "footer.style",
  "slideNumber.style",
  "footerPlaceholders.dateTime.style",
  "footerPlaceholders.footer.style",
  "footerPlaceholders.slideNumber.style",
] as const;

const footerContainerExemptions: readonly AuthorValueExemption[] =
  footerSlotPaths.flatMap((slotPath) =>
    Object.entries(footerContainerValues).flatMap(([key, values]) =>
      values.map((value): AuthorValueExemption => ({
        type: "does-not-affect-output",
        path: `${slotPath}.${key}`,
        value,
        reason: containerOnlyStyleReason,
      })),
    ),
  );

/**
 * Author schema fields that need no per-value capability scenario. Every entry is machine-checked:
 * `unusable` requires a typed BuildError from resolve, `does-not-affect-output` requires identical
 * emitted packages, and `opaque` requires a legal sealed handle value in a registered scenario.
 * Paths or values that disappear from the public author types fail the check.
 */
export const authorValueExemptions: readonly AuthorValueExemption[] = [
  {
    type: "opaque",
    path: "scope",
    reason:
      "MotionScope identity is an opaque runtime handle; only its generated native ids reach the PPTX, so no enumerable author value exists.",
  },
  {
    type: "opaque",
    path: "morphKey",
    reason:
      "Morph keys are runtime handles created by morphKey(); their identity is generated per object and has no enumerable literal vocabulary.",
  },
  {
    type: "opaque",
    path: "theme",
    reason:
      "Theme objects are sealed by defineTheme; colors, fonts, and format styles are authored through the theme override roots and the theme fixture scenarios.",
  },
  {
    type: "opaque",
    path: "layout",
    reason:
      "Slide layout references are validated by isSlideLayoutSource; layout structure and types are authored through the masters layout roots.",
  },
  {
    type: "opaque",
    path: "**.faces[].data",
    reason:
      "Font face bytes are opaque resource payloads owned by the sealed Font handle, not author enum values.",
  },
  {
    type: "opaque",
    path: "**.image",
    reason:
      "Background image sources are opaque binary or URL resources validated by the resource source schema, not enum author values.",
  },
  {
    type: "opaque",
    path: "src",
    reason:
      "ResourceSource embeds Uint8Array bytes alongside external URL records; the byte payload is not an enumerable author value.",
  },
  {
    type: "opaque",
    path: "poster",
    reason:
      "Video and audio poster sources embed Uint8Array bytes alongside external URL records; the byte payload is not an enumerable author value.",
  },
  {
    type: "opaque",
    path: "createdAt",
    reason:
      "Comment timestamps are Date handles supplied by the author or import; the instant is not a literal enum vocabulary.",
  },
  {
    type: "unusable",
    path: "enter.type",
    value: "repeated-effect",
    reason:
      "The repeated-entrance union branch is rejected during resolve because no entrance preset supports repetition; the effect and stepped-effect branches are exercised by every authored entrance.",
  },
  {
    type: "unusable",
    path: "enter.count",
    value: "forever",
    reason:
      "Entrance effects reject unlimited repetition during resolve; only emphasis spin and breathe accept repeat counts, which the emphasis path covers.",
  },
  {
    type: "unusable",
    path: "exit.type",
    value: "repeated-effect",
    reason:
      "The repeated-exit union branch is rejected during resolve because no exit preset supports repetition; the effect and stepped-effect branches are exercised by authored exits.",
  },
  {
    type: "unusable",
    path: "exit.count",
    value: "forever",
    reason:
      "Exit effects reject unlimited repetition during resolve; only emphasis spin and breathe accept repeat counts, which the emphasis path covers.",
  },
  ...footerContainerExemptions,
];
