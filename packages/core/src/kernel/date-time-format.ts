import { z } from "zod";

const dateTimeFormats = [
  "datetimeFigureOut",
  "datetime1",
  "datetime2",
  "datetime3",
  "datetime4",
  "datetime5",
  "datetime6",
  "datetime7",
  "datetime8",
  "datetime9",
  "datetime10",
  "datetime11",
  "datetime12",
  "datetime13",
] as const;

/** Native DrawingML date and time field formats. */
export type DateTimeFormat = (typeof dateTimeFormats)[number];

export const dateTimeFormatSchema: z.ZodType<DateTimeFormat> =
  z.enum(dateTimeFormats);

/** A date slot can hold fixed text or a native date field. A style-only override inherits content. */
export type DateTimeContent =
  | { readonly text?: string | undefined; readonly format?: undefined }
  | { readonly format: DateTimeFormat; readonly text?: undefined };
