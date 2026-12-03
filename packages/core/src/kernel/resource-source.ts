import { z } from "zod";

/** Reference to a resource linked from the presentation. */
export type ExternalResourceSource = { readonly externalUrl: string };

/** Embedded binary bytes or a linked external resource. */
export type ResourceSource = Uint8Array | ExternalResourceSource;

export const uint8ArraySchema = z.instanceof(
  Uint8Array,
) as unknown as z.ZodType<Uint8Array>;

export const externalResourceSourceSchema: z.ZodType<ExternalResourceSource> = z
  .strictObject({ externalUrl: z.string().min(1) })
  .readonly();

export const resourceSourceSchema: z.ZodType<ResourceSource> = z.union([
  uint8ArraySchema,
  externalResourceSourceSchema,
]);
