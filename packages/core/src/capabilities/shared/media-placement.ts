import { motionPropKeys } from "#/capabilities/shared/motion-schemas.ts";
import {
  CapabilityError,
  type CapabilityInput,
  type CapabilityPlacementContext,
} from "#/kernel/capability.ts";

function hasEffects(input: CapabilityInput): boolean {
  return ["enter", "emphasis", "exit"].some((key) => {
    const value = input.props[key];
    return value !== undefined && (!Array.isArray(value) || value.length > 0);
  });
}

/** Rejects media placements that have no standalone playback representation. */
export function validateMediaPlacement(
  input: CapabilityInput,
  { insideSlide, ancestors }: CapabilityPlacementContext,
): void {
  if (!insideSlide || ancestors.some((ancestor) => ancestor.type === "group")) {
    throw new CapabilityError(
      "unsupported-media-host",
      "Media objects must be placed on a Slide outside of a Group",
    );
  }
  if (
    motionPropKeys.some((key) => input.props[key] !== undefined) ||
    ancestors.some(
      (ancestor) =>
        ancestor.type === "motion-step" ||
        ancestor.type === "motion-scope" ||
        hasEffects(ancestor),
    )
  ) {
    throw new CapabilityError(
      "unsupported-motion-host",
      "Media objects cannot participate in graphic animation, Step, or MotionScope",
    );
  }
}
