import type { AuthorValueExemption } from "./author-value-coverage.ts";

const containerOnlyStyleReason =
  "Container flex/grid layout properties are rejected for non-container declarations such as Text, footer slots, and placeholders, so they have no written OOXML representation there.";

const containerOnlyStyleKeys = [
  "display",
  "flexDirection",
  "flexWrap",
  "alignContent",
  "alignItems",
  "alignSelf",
  "justifyContent",
  "justifyItems",
  "justifySelf",
] as const;

const containerOnlyStylePrefixes = [
  "style",
  "footerPlaceholders.dateTime.style",
] as const;

/**
 * Author schema fields that need no per-value capability scenario: opaque custom schemas whose
 * values still reach output, and values that resolve rejects before writing. Every entry must
 * explain why; entries whose path disappears from the author schemas fail the check.
 */
export const authorValueExemptions: readonly AuthorValueExemption[] = [
  {
    path: "axes.*.min",
    reason:
      "Axis minimum is a custom schema accepting finite numeric or date bounds; authored bounds are concrete values, not an enumerable literal vocabulary.",
  },
  {
    path: "axes.*.style.fontFamily",
    reason:
      "Chart axis font references are runtime Font objects validated by a custom schema; concrete faces and weights are enumerated at their own schema paths.",
  },
  {
    path: "axes.*.style.fontFamily.faces[].data",
    reason:
      "Font face bytes are resource data, not author-selectable literal values.",
  },
  {
    path: "scope",
    reason:
      "MotionScope identity is an opaque runtime handle; only its generated native ids reach the PPTX, so no enumerable author value exists.",
  },
  {
    path: "enter.fromColor",
    reason:
      "The motion color schema pipes the shared color vocabulary through an RGB-hex transform. Scheme color names enumerated from the pipe input are rejected before authoring and never reach written output.",
  },
  {
    path: "morphKey",
    reason:
      "Morph keys are runtime handles created by morphKey(); their identity is generated per object and has no enumerable literal vocabulary.",
  },
  {
    path: "themeOverride.fonts.major",
    reason:
      "Theme fonts are runtime Font objects validated by a custom schema; concrete families are authored but not enumerable as literals.",
  },
  {
    path: "themeOverride.fonts.major.faces[].data",
    reason:
      "Font face bytes are opaque resource payloads owned by the sealed Font handle, not author enum values.",
  },
  {
    path: "layout",
    reason:
      "Slide layout references are validated by isSlideLayoutSource; layout structure and types are authored through the masters layout roots.",
  },
  {
    path: "theme",
    reason:
      "Theme objects are sealed by isTheme; colors, fonts, and format styles are authored through the theme override roots and the theme fixture scenarios.",
  },
  {
    path: "placeholders.*.style.fontFamily",
    reason:
      "Placeholder font references are sealed Font handles validated at authoring time; family and face metadata are exercised by the font and text scenarios.",
  },
  {
    path: "placeholders.*.style.fontFamily.faces[].data",
    reason:
      "Font face bytes are opaque resource payloads owned by the sealed Font handle, not author enum values.",
  },
  {
    path: "footerPlaceholders.dateTime.style.fontFamily",
    reason:
      "Footer font references are sealed Font handles validated at authoring time; family and face metadata are exercised by the font and text scenarios.",
  },
  {
    path: "footerPlaceholders.dateTime.style.fontFamily.faces[].data",
    reason:
      "Font face bytes are opaque resource payloads owned by the sealed Font handle, not author enum values.",
  },
  {
    path: "style.background.image",
    reason:
      "Background image sources are opaque binary or URL resources validated by the resource source schema, not enum author values.",
  },
  {
    path: "style.fontFamily",
    reason:
      "Text font references are sealed Font handles validated at authoring time; family and face metadata are exercised by the font and text scenarios.",
  },
  {
    path: "style.fontFamily.faces[].data",
    reason:
      "Font face bytes are opaque resource payloads owned by the sealed Font handle, not author enum values.",
  },
  {
    path: "enter.type",
    reason:
      "The repeated-entrance union branch is rejected during resolve because no entrance preset supports repetition. The effect and stepped-effect branches are exercised by every authored entrance.",
  },
  {
    path: "enter.count",
    reason:
      "Entrance and exit effects reject repetition during resolve; only emphasis spin and breathe accept repeat counts, which the emphasis path covers.",
  },
  {
    path: "exit.type",
    reason:
      "The repeated-exit union branch is rejected during resolve because no exit preset supports repetition. The effect and stepped-effect branches are exercised by authored exits.",
  },
  {
    path: "motion.steps[].effects[].range.step",
    reason:
      "Owner-motion chart targets only accept the gridLegend sentinel range; series, category, and point ranges are rejected by validation for every owner target, so those schema values cannot reach written output.",
  },
  {
    path: "motion.steps[].effects[].range.type",
    reason:
      "Owner-motion paragraph ranges require a native paragraph build that owner timing does not emit, and non-sentinel chart ranges are rejected by validation, so only the gridLegend sentinel is writable.",
  },
  ...containerOnlyStylePrefixes.flatMap((prefix) =>
    containerOnlyStyleKeys.map((key) => ({
      path: `${prefix}.${key}`,
      reason: containerOnlyStyleReason,
    })),
  ),
  {
    path: "src",
    reason:
      "ResourceSource is an opaque z.custom union of embedded media bytes and external URLs validated at runtime; its payload is not an enumerable author value.",
  },
  {
    path: "background.image",
    reason:
      "The image source of an image background is an opaque z.custom ResourceSource of bytes or a URL; its payload is not an enumerable author value.",
  },
];
