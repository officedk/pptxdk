import { z } from "zod";

/** Native DrawingML date and time field formats. */
export const dateTimeFormatSchema = z.enum([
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
]);
export type DateTimeFormat = z.infer<typeof dateTimeFormatSchema>;

/** A date slot can hold fixed text or a native date field. A style-only override inherits content. */
export type DateTimeContent =
  | { readonly text?: string | undefined; readonly format?: undefined }
  | { readonly format: DateTimeFormat; readonly text?: undefined };
