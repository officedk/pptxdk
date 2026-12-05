export {
  officialCapabilityNameSchema,
  officialCapabilityNames,
  selectCapabilities,
  type OfficialCapabilityName,
} from "./select-capabilities.ts";
export type { AuthorSchemaRoot } from "@pptxdk/core/author-schema-roots";

/**
 * Loads every author schema root for the value coverage check.
 *
 * The dynamic import keeps `@officedk/pptxdk/capabilities` lightweight so selecting one capability
 * does not eagerly load every capability's author schemas.
 */
export async function loadAuthorSchemaRoots(): Promise<
  readonly import("@pptxdk/core/author-schema-roots").AuthorSchemaRoot[]
> {
  const { authorSchemaRoots } =
    await import("@pptxdk/core/author-schema-roots");
  return authorSchemaRoots;
}

export {
  createCodegen,
  createImporter,
  createResolver,
} from "@pptxdk/core/stages";
import type { documentCapabilities } from "@pptxdk/core";

export type {
  CapabilityModule,
  NativeMechanismDefinition,
} from "@pptxdk/core/kernel";

/**
 * Static type of the tuple returned by selecting every official capability in order.
 * Lets compile-time exhaustive mechanism mappings stay keyed by literal mechanism names
 * while runtime callers assemble the same modules through `selectCapabilities`.
 */
export type OfficialCapabilityModules = typeof documentCapabilities;
