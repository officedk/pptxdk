import type { AuthorValueExemption } from "./author-value-coverage.ts";

const containerOnlyStyleReason =
  "Footer placeholder styles are text styles: resolve rejects flex or grid container layout values with a typed BuildError, so these values cannot reach written output in that context.";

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

const footerContainerExemptions: readonly AuthorValueExemption[] =
  Object.entries(footerContainerValues).flatMap(([key, values]) =>
    values.map((value): AuthorValueExemption => ({
      type: "unusable",
      path: `footerPlaceholders.dateTime.style.${key}`,
      value,
      reason: containerOnlyStyleReason,
    })),
  );

const motionSchemeColors = [
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "bg1",
  "bg2",
  "dk1",
  "dk2",
  "folHlink",
  "hlink",
  "lt1",
  "lt2",
  "tx1",
  "tx2",
] as const;

/**
 * Author schema fields that need no per-value capability scenario. Every entry is machine-checked:
 * `unusable` requires a typed BuildError from resolve, `does-not-affect-output` requires identical
 * emitted packages, and `opaque` requires a legal `z.custom` value in a registered scenario.
 * Paths or values that disappear from the schemas fail the check.
 */
export const authorValueExemptions: readonly AuthorValueExemption[] = [
  {
    type: "opaque",
    path: "axes.*.min",
    reason:
      "Axis minimum is a custom schema accepting finite numeric or date bounds; authored bounds are concrete values, not an enumerable literal vocabulary.",
  },
  {
    type: "opaque",
    path: "axes.*.style.fontFamily",
    reason:
      "Chart axis font references are runtime Font objects validated by a custom schema; concrete faces and weights are enumerated at their own schema paths.",
  },
  {
    type: "opaque",
    path: "axes.*.style.fontFamily.faces[].data",
    reason:
      "Font face bytes are opaque resource data validated by a custom byte schema, not author-selectable literal values.",
  },
  {
    type: "opaque",
    path: "scope",
    reason:
      "MotionScope identity is an opaque runtime handle; only its generated native ids reach the PPTX, so no enumerable author value exists.",
  },
  ...motionSchemeColors.map((value): AuthorValueExemption => ({
    type: "unusable",
    path: "enter.fromColor",
    value,
    reason:
      "motionHexColorSchema pipes the shared color vocabulary into a #RRGGBB requirement; resolve rejects scheme color names before writing.",
  })),
  {
    type: "opaque",
    path: "morphKey",
    reason:
      "Morph keys are runtime handles created by morphKey(); their identity is generated per object and has no enumerable literal vocabulary.",
  },
  {
    type: "opaque",
    path: "themeOverride.fonts.major",
    reason:
      "Theme font slots are runtime Font objects validated by a custom schema; concrete families are authored but not enumerable as literals.",
  },
  {
    type: "opaque",
    path: "themeOverride.fonts.major.faces[].data",
    reason:
      "Font face bytes are opaque resource payloads owned by the sealed Font handle, not author enum values.",
  },
  {
    type: "opaque",
    path: "layout",
    reason:
      "Slide layout references are validated by isSlideLayoutSource; layout structure and types are authored through the masters layout roots.",
  },
  {
    type: "opaque",
    path: "theme",
    reason:
      "Theme objects are sealed by isTheme; colors, fonts, and format styles are authored through the theme override roots and the theme fixture scenarios.",
  },
  {
    type: "opaque",
    path: "placeholders.*.style.fontFamily",
    reason:
      "Placeholder font references are sealed Font handles validated at authoring time; family and face metadata are exercised by the font and text scenarios.",
  },
  {
    type: "opaque",
    path: "placeholders.*.style.fontFamily.faces[].data",
    reason:
      "Font face bytes are opaque resource payloads owned by the sealed Font handle, not author enum values.",
  },
  {
    type: "opaque",
    path: "footerPlaceholders.dateTime.style.fontFamily",
    reason:
      "Footer font references are sealed Font handles validated at authoring time; family and face metadata are exercised by the font and text scenarios.",
  },
  {
    type: "opaque",
    path: "footerPlaceholders.dateTime.style.fontFamily.faces[].data",
    reason:
      "Font face bytes are opaque resource payloads owned by the sealed Font handle, not author enum values.",
  },
  {
    type: "opaque",
    path: "style.background.image",
    reason:
      "Background image sources are opaque binary or URL resources validated by the resource source schema, not enum author values.",
  },
  {
    type: "opaque",
    path: "style.fontFamily",
    reason:
      "Text font references are sealed Font handles validated at authoring time; family and face metadata are exercised by the font and text scenarios.",
  },
  {
    type: "opaque",
    path: "style.fontFamily.faces[].data",
    reason:
      "Font face bytes are opaque resource payloads owned by the sealed Font handle, not author enum values.",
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
      "Entrance and exit effects reject unlimited repetition during resolve; only emphasis spin and breathe accept repeat counts, which the emphasis path covers.",
  },
  {
    type: "unusable",
    path: "exit.type",
    value: "repeated-effect",
    reason:
      "The repeated-exit union branch is rejected during resolve because no exit preset supports repetition; the effect and stepped-effect branches are exercised by authored exits.",
  },
  ...footerContainerExemptions,
  {
    type: "opaque",
    path: "src",
    reason:
      "ResourceSource is an opaque z.custom union of embedded media bytes and external URLs validated at runtime; its payload is not an enumerable author value.",
  },
  {
    type: "opaque",
    path: "background.image",
    reason:
      "The image source of an image background is an opaque z.custom ResourceSource of bytes or a URL; its payload is not an enumerable author value.",
  },
];
