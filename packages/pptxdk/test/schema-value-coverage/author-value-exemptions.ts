import type { AuthorValueExemption } from "./author-value-coverage.ts";

const staticSlotStyleReason =
  "Fixed placeholder and footer slot styles resolve explicit canvas coordinates outside flow containers, so resolve rejects display modes, non-absolute position modes, and Flex/Grid container or item properties with a typed invalid-style BuildError instead of silently ignoring them.";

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
  display: ["block", "flex", "grid", "none"],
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
  position: ["relative", "static"],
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

const leafLayoutDeclarations = [
  "shape",
  "line",
  "image",
  "video",
  "audio",
  "table",
  "chart",
  "text",
  "placeholder",
] as const;

const leafContainerOnlyStyleValues = {
  alignContent: forbiddenSlotStyleValues.alignContent,
  alignItems: forbiddenSlotStyleValues.alignItems,
  display: ["flex", "grid"] as const,
  flexDirection: forbiddenSlotStyleValues.flexDirection,
  flexWrap: forbiddenSlotStyleValues.flexWrap,
  justifyContent: forbiddenSlotStyleValues.justifyContent,
  justifyItems: forbiddenSlotStyleValues.justifyItems,
} as const;

const leafContainerStyleExemptions: readonly AuthorValueExemption[] =
  leafLayoutDeclarations.flatMap((declaration) =>
    Object.entries(leafContainerOnlyStyleValues).flatMap(([key, values]) =>
      values.map((value): AuthorValueExemption => ({
        type: "unusable",
        declaration,
        path: `style.${key}`,
        value,
        reason:
          "Leaf non-container declarations cannot create Flex or Grid formatting contexts; resolve rejects container-only style fields with invalid-layout-context.",
      })),
    ),
  );

const nonFlowItemDeclarations = [
  "slide",
  "slide-master",
  "slide-layout",
  "placeholder",
] as const;

const nonFlowItemStyleExemptions: readonly AuthorValueExemption[] =
  nonFlowItemDeclarations.flatMap((declaration) =>
    (
      [
        ["alignSelf", forbiddenSlotStyleValues.alignSelf],
        ["justifySelf", forbiddenSlotStyleValues.justifySelf],
      ] as const
    ).flatMap(([key, values]) =>
      values.map((value): AuthorValueExemption => ({
        type: "unusable",
        declaration,
        path: `style.${key}`,
        value,
        reason:
          "Root slide/master/layout containers and bound native placeholders do not participate as Flex or Grid items; resolve rejects item self-alignment with invalid-layout-context.",
      })),
    ),
  );

const motionByPathsFor = (
  slot: "enter" | "emphasis" | "exit",
): readonly string[] => [
  `${slot}.by`,
  `${slot}.effect.by`,
  `${slot}.effect.effect.by`,
  `${slot}[].by`,
  `${slot}[].effect.by`,
  `${slot}[].effect.effect.by`,
];

const allMotionByPaths = [
  ...motionByPathsFor("enter"),
  ...motionByPathsFor("emphasis"),
  ...motionByPathsFor("exit"),
] as const;

const emphasisExitByPaths = [
  ...motionByPathsFor("emphasis"),
  ...motionByPathsFor("exit"),
] as const;

const textMotionGranularities = ["paragraph", "word", "letter"] as const;
const chartMotionGranularities = [
  "series",
  "category",
  "seriesElements",
  "categoryElements",
] as const;

const emphasisPresetPaths = [
  "emphasis.preset",
  "emphasis.effect.preset",
  "emphasis.effect.effect.preset",
  "emphasis[].preset",
  "emphasis[].effect.preset",
  "emphasis[].effect.effect.preset",
] as const;

const emphasisCountPaths = [
  "emphasis.count",
  "emphasis.effect.count",
  "emphasis[].count",
  "emphasis[].effect.count",
] as const;

const declarationMotionExemptions: readonly AuthorValueExemption[] = [
  ...(
    ["shape", "line", "group", "image", "table", "text", "paragraph"] as const
  ).flatMap((declaration) =>
    allMotionByPaths.flatMap((path) =>
      chartMotionGranularities.map((value): AuthorValueExemption => ({
        type: "unusable",
        capability: "motion",
        declaration,
        path,
        value,
        reason:
          "Chart series and category animation granularities require a native Chart target; resolve rejects them on non-chart declarations with invalid-motion-granularity.",
      })),
    ),
  ),
  ...(
    ["line", "group", "image", "table", "chart", "paragraph"] as const
  ).flatMap((declaration) =>
    allMotionByPaths.flatMap((path) =>
      textMotionGranularities.map((value): AuthorValueExemption => ({
        type: "unusable",
        capability: "motion",
        declaration,
        path,
        value,
        reason:
          "Paragraph, word, and letter animation granularities require a whole native text object; resolve rejects them on non-text and paragraph-range declarations with invalid-motion-granularity.",
      })),
    ),
  ),
  ...(["slide-master", "slide-layout"] as const).flatMap((declaration) =>
    (
      [
        "motion.steps[].effects[].effect.by",
        "motion.steps[].effects[].effect.effect.by",
      ] as const
    ).flatMap((path) =>
      [...textMotionGranularities, ...chartMotionGranularities].map(
        (value): AuthorValueExemption => ({
          type: "unusable",
          capability: "motion",
          declaration,
          path,
          value,
          reason:
            "Master and layout owner motion targets whole placeholder or shape shells without text or chart sub-element build lists; resolve rejects sub-element granularities with invalid-motion-granularity.",
        }),
      ),
    ),
  ),
  ...emphasisExitByPaths.flatMap((path) =>
    [...textMotionGranularities, ...chartMotionGranularities].map(
      (value): AuthorValueExemption => ({
        type: "unusable",
        capability: "motion",
        declaration: "box",
        path,
        value,
        reason:
          "Box emphasis and exit target the container background shape without text or chart series; resolve rejects text and chart granularities with invalid-motion-granularity.",
      }),
    ),
  ),
  ...(
    ["line", "group", "image", "table", "chart", "text", "paragraph"] as const
  ).flatMap((declaration) => [
    ...emphasisPresetPaths.flatMap((path) =>
      (["breathe", "fillColor"] as const).map(
        (value): AuthorValueExemption => ({
          type: "unusable",
          capability: "motion",
          declaration,
          path,
          value,
          reason:
            "breathe() and fillColor() emphasis effects require a whole solid-filled Shape target; resolve rejects non-shape and paragraph-range targets.",
        }),
      ),
    ),
    ...emphasisCountPaths.map((path): AuthorValueExemption => ({
      type: "unusable",
      capability: "motion",
      declaration,
      path,
      value: "forever",
      reason:
        "Unlimited repeat count ('forever') is only valid for breathe() cycles, which require a Shape target; resolve rejects forever repetition on non-shape targets.",
    })),
  ]),
  ...emphasisPresetPaths.map((path): AuthorValueExemption => ({
    type: "unusable",
    capability: "motion",
    declaration: "box",
    path,
    value: "fillColor",
    reason:
      "fillColor() requires a standalone solid-filled Shape target; resolve rejects fillColor on Box containers with invalid-fill-color-target.",
  })),
];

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
  ...leafContainerStyleExemptions,
  ...nonFlowItemStyleExemptions,
  ...declarationMotionExemptions,
];
