import type { AuthorValueExemption } from "./author-value-coverage.ts";

/**
 * Author schema fields that never reach written output. Every entry must explain why the field is
 * invisible in the PPTX; entries whose path disappears from the author schemas fail the check.
 */
export const authorValueExemptions: readonly AuthorValueExemption[] = [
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
    path: "enter.count",
    reason:
      "Entrance and exit effects reject repetition during resolve; only emphasis spin and breathe accept repeat counts, which the emphasis path covers.",
  },
  {
    path: "enter.type",
    reason:
      "The repeated-entrance union branch is rejected during resolve because no entrance preset supports repetition. The effect and stepped-effect branches are exercised by every authored entrance.",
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
];
