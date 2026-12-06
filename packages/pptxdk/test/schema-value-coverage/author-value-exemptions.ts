import type { AuthorValueExemption } from "./author-value-coverage.ts";

const staticSlotStyleReason =
  "Placeholder slot styles are neither Flex/Grid containers nor Flex/Grid children, so resolve rejects every Flex/Grid container or item property with a typed invalid-style BuildError instead of silently ignoring it.";

const forbiddenSlotStyleValues = {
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

const staticSlotStylePaths = [
  "dateTime.style",
  "footer.style",
  "slideNumber.style",
  "footerPlaceholders.dateTime.style",
  "footerPlaceholders.footer.style",
  "footerPlaceholders.slideNumber.style",
  "placeholders.*.style",
] as const;

const staticSlotStyleExemptions: readonly AuthorValueExemption[] =
  staticSlotStylePaths.flatMap((slotPath) =>
    Object.entries(forbiddenSlotStyleValues).flatMap(([key, values]) =>
      values.map((value): AuthorValueExemption => ({
        type: "unusable",
        path: `${slotPath}.${key}`,
        value,
        reason: staticSlotStyleReason,
      })),
    ),
  );

const unionVariantExemptions: readonly AuthorValueExemption[] = (
  ["bottom", "left", "right", "top"] as const
).flatMap((value): AuthorValueExemption[] => [
  {
    type: "unusable",
    capability: "motion",
    path: "emphasis.effect.effect.from",
    value,
    reason:
      "Repeated emphasis effects only accept the numeric spin angle in the inner from slot; native direction strings are rejected during resolve.",
  },
  {
    type: "unusable",
    capability: "motion",
    path: "emphasis.effect.from",
    value,
    reason:
      "Emphasis effects only accept the numeric spin angle in the from slot; native direction strings are rejected during resolve.",
  },
  {
    type: "unusable",
    capability: "motion",
    path: "emphasis.from",
    value,
    reason:
      "Emphasis effects only accept the numeric spin angle in the from slot; native direction strings are rejected during resolve.",
  },
  {
    type: "unusable",
    capability: "motion",
    path: "emphasis[].effect.effect.from",
    value,
    reason:
      "Repeated emphasis effects only accept the numeric spin angle in the inner from slot; native direction strings are rejected during resolve.",
  },
  {
    type: "unusable",
    capability: "motion",
    path: "emphasis[].effect.from",
    value,
    reason:
      "Emphasis effects only accept the numeric spin angle in the from slot; native direction strings are rejected during resolve.",
  },
  {
    type: "unusable",
    capability: "motion",
    path: "emphasis[].from",
    value,
    reason:
      "Emphasis effects only accept the numeric spin angle in the from slot; native direction strings are rejected during resolve.",
  },
]);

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
  {
    type: "unusable",
    capability: "motion",
    path: "enter.effect.type",
    value: "repeated-effect",
    reason:
      "Native entrance repetition only supports spin and breathe emphasis presets; repeated entrance branches are rejected during resolve.",
  },
  {
    type: "unusable",
    capability: "motion",
    path: "enter.effect.count",
    value: "forever",
    reason:
      "Entrance repetition rejects unlimited repeat counts during resolve; only emphasis spin and breathe accept them.",
  },
  {
    type: "unusable",
    capability: "motion",
    path: "exit.effect.type",
    value: "repeated-effect",
    reason:
      "Native exit repetition only supports spin and breathe emphasis presets; repeated exit branches are rejected during resolve.",
  },
  {
    type: "unusable",
    capability: "motion",
    path: "exit.effect.count",
    value: "forever",
    reason:
      "Exit repetition rejects unlimited repeat counts during resolve; only emphasis spin and breathe accept them.",
  },
  ...[
    ["publishStart.point", "start"],
    ["publishStart.point", "end"],
    ["publishStart.point", "named"],
    ["publishEnd.point", "start"],
    ["publishEnd.point", "end"],
  ].map(([path, value]): AuthorValueExemption => ({
    type: "unusable",
    capability: "motion",
    path: path!,
    value,
    reason:
      "Raw publish moments cannot be authored directly; publish timing only accepts named moment handles created by a motion scope during resolve.",
  })),
  {
    type: "unusable",
    capability: "motion",
    path: "publishStart.type",
    value: "motion-moment",
    reason:
      "Raw publish moments cannot be authored directly; publish timing only accepts named moment handles created by a motion scope during resolve.",
  },
  ...(
    [
      ["enter[].type", "repeated-effect"],
      ["enter[].count", "forever"],
      ["enter[].effect.type", "repeated-effect"],
      ["enter[].effect.count", "forever"],
      ["exit[].type", "repeated-effect"],
      ["exit[].count", "forever"],
      ["exit[].effect.type", "repeated-effect"],
      ["exit[].effect.count", "forever"],
    ] as const
  ).map(([path, value]): AuthorValueExemption => ({
    type: "unusable",
    capability: "motion",
    path,
    value,
    reason:
      "Native effect arrays only repeat spin and breathe emphasis presets, and entrance/exit repetition rejects unlimited counts; resolve rejects these branches.",
  })),
  ...unionVariantExemptions,
  ...staticSlotStyleExemptions,
];
