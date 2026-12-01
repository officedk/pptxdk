import {
  BuildError,
  toBuildDiagnostic,
  type CapabilityModule,
} from "@pptxdk/core/kernel";
import { officialCapabilityNames } from "@pptxdk/core/stages";
import { z } from "zod";

export { officialCapabilityNames };

/** An official module name accepted by `selectCapabilities` and capability selection options. */
export type OfficialCapabilityName = (typeof officialCapabilityNames)[number];

export const officialCapabilityNameSchema: z.ZodType<OfficialCapabilityName> =
  z.enum(officialCapabilityNames);

export const capabilitiesSelectionSchema = z
  .array(officialCapabilityNameSchema)
  .readonly();

const capabilityLoaders: Readonly<
  Record<OfficialCapabilityName, () => Promise<CapabilityModule>>
> = {
  audio: async () =>
    (await import("@pptxdk/core/capabilities/audio")).audioCapability,
  box: async () =>
    (await import("@pptxdk/core/capabilities/box")).boxCapability,
  chart: async () =>
    (await import("@pptxdk/core/capabilities/chart")).chartCapability,
  comment: async () =>
    (await import("@pptxdk/core/capabilities/comment")).commentCapability,
  "footer-placeholder": async () =>
    (await import("@pptxdk/core/capabilities/footer-placeholder"))
      .footerPlaceholderCapability,
  group: async () =>
    (await import("@pptxdk/core/capabilities/group")).groupCapability,
  image: async () =>
    (await import("@pptxdk/core/capabilities/image")).imageCapability,
  line: async () =>
    (await import("@pptxdk/core/capabilities/line")).lineCapability,
  masters: async () =>
    (await import("@pptxdk/core/capabilities/masters")).mastersCapability,
  motion: async () =>
    (await import("@pptxdk/core/capabilities/motion")).motionCapability,
  notes: async () =>
    (await import("@pptxdk/core/capabilities/notes")).notesCapability,
  placeholder: async () =>
    (await import("@pptxdk/core/capabilities/placeholder"))
      .placeholderCapability,
  shape: async () =>
    (await import("@pptxdk/core/capabilities/shape")).shapeCapability,
  "slide-background": async () =>
    (await import("@pptxdk/core/capabilities/slide-background"))
      .slideBackgroundCapability,
  table: async () =>
    (await import("@pptxdk/core/capabilities/table")).tableCapability,
  text: async () =>
    (await import("@pptxdk/core/capabilities/text")).textCapability,
  video: async () =>
    (await import("@pptxdk/core/capabilities/video")).videoCapability,
  transition: async () =>
    (await import("@pptxdk/core/capabilities/transition")).transitionCapability,
};

export function validateCapabilityNames(
  names: unknown,
): readonly OfficialCapabilityName[] {
  const parsed = capabilitiesSelectionSchema.safeParse(names);
  if (!parsed.success) {
    const issue = parsed.error.issues[0];
    if (issue !== undefined && issue.path.length > 0) {
      const index = Number(issue.path[0]);
      const badName = Array.isArray(names) ? names[index] : undefined;
      if (typeof badName !== "string")
        throw new BuildError([
          toBuildDiagnostic(
            `build.capabilities[${index}]`,
            "invalid-options",
            "Capability names must be strings",
            { field: "capabilities", expected: "string" },
          ),
        ]);
      throw new BuildError([
        toBuildDiagnostic(
          `build.capabilities[${index}]`,
          "unknown-capability",
          `Unknown official capability ${JSON.stringify(badName)}`,
          {
            capability: badName,
            field: "capabilities",
          },
        ),
      ]);
    }
    throw new BuildError([
      toBuildDiagnostic(
        "build.capabilities",
        "invalid-capability-selection",
        "capabilities must be an array of official capability names",
        { field: "capabilities" },
      ),
    ]);
  }
  return [...new Set(parsed.data)];
}

/**
 * Asynchronously loads the named official modules once per selection, in first-seen order.
 * Combine the result with custom modules and reuse the resolver, importer, or code generator
 * created from that collection. Pass `officialCapabilityNames` to select every official module.
 */
export async function selectCapabilities(
  names: readonly OfficialCapabilityName[],
  options: { readonly signal?: AbortSignal | undefined } = {},
): Promise<readonly CapabilityModule[]> {
  const orderedNames = validateCapabilityNames(names);
  if (options.signal?.aborted) {
    throw options.signal.reason;
  }
  const modules = await Promise.all(
    orderedNames.map((name) => capabilityLoaders[name]()),
  );
  if (options.signal?.aborted) {
    throw options.signal.reason;
  }
  return Object.freeze(modules);
}
