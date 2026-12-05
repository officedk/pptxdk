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
 * Author schema fields that never reach written output. Every entry must explain why the field is
 * invisible in the PPTX; entries whose path disappears from the author schemas fail the check.
 */
export const authorValueExemptions: readonly AuthorValueExemption[] = [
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
    path: "themeOverride.fonts.major",
    reason:
      "Theme font references are sealed Font handles validated at authoring time; family and face metadata are exercised by the font and text scenarios.",
  },
  {
    path: "themeOverride.fonts.major.faces[].data",
    reason:
      "Font face bytes are opaque resource payloads owned by the sealed Font handle, not author enum values.",
  },
  {
    path: "morphKey",
    reason:
      "Morph keys are opaque cross-slide identities validated at authoring time; they only write the selection-pane name attribute.",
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
      "Repeated and stepped entrance declarations are rejected at resolve time; repetition is only supported for spin and breathe emphasis effects, so entrance repetition has no written OOXML representation.",
  },
  {
    path: "enter.count",
    reason:
      "Entrance repeat counts are rejected at resolve time; repetition is only supported for spin and breathe emphasis effects, so entrance repeat counts have no written OOXML representation.",
  },
  {
    path: "exit.type",
    reason:
      "Repeated and stepped exit declarations are rejected at resolve time; repetition is only supported for spin and breathe emphasis effects, so exit repetition has no written OOXML representation.",
  },
  ...containerOnlyStylePrefixes.flatMap((prefix) =>
    containerOnlyStyleKeys.map((key) => ({
      path: `${prefix}.${key}`,
      reason: containerOnlyStyleReason,
    })),
  ),
];
