import type {
  MotionNativeProjection,
  ResolvedMotionScope,
  ResolvedMotionStep,
} from "@officedk/pptxdk";

/** Structural view of the immutable motion capability observation reported on a slide. */
export type ResolvedMotion = {
  readonly steps: readonly ResolvedMotionStep[];
  readonly scopes?: readonly ResolvedMotionScope[];
  readonly nativeProjections?: readonly MotionNativeProjection[];
};
