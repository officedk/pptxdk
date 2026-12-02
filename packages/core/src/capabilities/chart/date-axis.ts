/** Calendar dates are stored without a time zone. Serial 60 is Excel's fictitious leap day. */
export type IsoDateString = `${number}-${number}-${number}`;
export type ChartTimeUnit = "days" | "months" | "years";
const dayMs = 86_400_000;
const epoch = Date.UTC(1899, 11, 31);
export const defaultDateFormat = "yyyy-mm-dd";

export function excelDateSerial(iso: string): number {
  if (!/^\d{4}-\d{2}-\d{2}$/u.test(iso)) return NaN;
  const ms = Date.parse(iso + "T00:00:00Z");
  if (!Number.isFinite(ms) || new Date(ms).toISOString().slice(0, 10) !== iso) return NaN;
  const days = (ms - epoch) / dayMs;
  return days < 1 ? NaN : days + Number(days >= 60);
}

export function isoFromSerial(serial: number): IsoDateString | undefined {
  const day = Math.floor(serial);
  if (!Number.isFinite(day) || day < 1 || day === 60 || day > 2958465) return undefined;
  return new Date(epoch + (day - Number(day > 60)) * dayMs).toISOString().slice(0, 10) as IsoDateString;
}
