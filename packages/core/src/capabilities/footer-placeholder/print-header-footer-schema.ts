import { z } from "zod";

import {
  dateTimeFormatSchema,
  type DateTimeFormat,
} from "#/capabilities/shared/date-time.ts";
import { xml10StringSchema } from "#/kernel/author-schemas.ts";
import { bcp47LangSchema } from "#/kernel/capability.ts";

/** Fixed text or an enabled native date field with format and language overrides. */
export type PrintDateTimeValue =
  | boolean
  | string
  | {
      readonly format?: DateTimeFormat | undefined;
      readonly lang?: string | undefined;
    };

/** Four independent print slots. A string enables its slot, including empty text. */
export type PrintHeaderFooter = {
  readonly header?: boolean | string | undefined;
  readonly footer?: boolean | string | undefined;
  readonly pageNumber?: boolean | undefined;
  readonly dateTime?: PrintDateTimeValue | undefined;
};

const printDateTimeValueSchema: z.ZodType<PrintDateTimeValue> = z.union([
  z.boolean(),
  xml10StringSchema,
  z
    .strictObject({
      format: dateTimeFormatSchema.optional(),
      lang: bcp47LangSchema.optional(),
    })
    .readonly(),
]);

export const printHeaderFooterSchema: z.ZodType<PrintHeaderFooter> = z
  .strictObject({
    header: z.union([z.boolean(), xml10StringSchema]).optional(),
    footer: z.union([z.boolean(), xml10StringSchema]).optional(),
    pageNumber: z.boolean().optional(),
    dateTime: printDateTimeValueSchema.optional(),
  })
  .readonly();
