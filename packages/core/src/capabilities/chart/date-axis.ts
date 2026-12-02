/** Calendar dates are stored without a time zone. Serial 60 is Excel's fictitious leap day. */
export type IsoDateString = `${number}-${number}-${number}`;
export type ChartTimeUnit = "days" | "months" | "years";
const dayMs = 86_400_000;
const epoch = Date.UTC(1899, 11, 31);
export const defaultDateFormat = "yyyy-mm-dd";

export function excelDateSerial(iso: string): number {
  if (!/^\d{4}-\d{2}-\d{2}$/u.test(iso)) return NaN;
  const ms = Date.parse(iso + "T00:00:00Z");
  if (!Number.isFinite(ms) || new Date(ms).toISOString().slice(0, 10) !== iso)
    return NaN;
  const days = (ms - epoch) / dayMs;
  return days < 1 ? NaN : days + Number(days >= 60);
}

export function isoFromSerial(serial: number): IsoDateString | undefined {
  const day = Math.floor(serial);
  if (!Number.isFinite(day) || day < 1 || day === 60 || day > 2958465)
    return undefined;
  return new Date(epoch + (day - Number(day > 60)) * dayMs)
    .toISOString()
    .slice(0, 10) as IsoDateString;
}

/** Step from the original calendar day so month-end ticks keep their anchor across short months. */
export function stepCalendarDay(
  start: number,
  count: number,
  unit: ChartTimeUnit,
): number {
  if (unit === "days") return start + count;
  const d = new Date(start * dayMs);
  const months = unit === "months" ? count : 12 * count;
  const wholeMonths = Math.floor(months);
  const anniversary = (offset: number) => {
    const month = d.getUTCMonth() + offset;
    const year = d.getUTCFullYear();
    const last = new Date(Date.UTC(year, month + 1, 0)).getUTCDate();
    return Date.UTC(year, month, Math.min(d.getUTCDate(), last)) / dayMs;
  };
  const day = anniversary(wholeMonths);
  const fraction = months - wholeMonths;
  return fraction === 0
    ? day
    : day + fraction * (anniversary(wholeMonths + 1) - day);
}

export function calendarDay(iso: string): number {
  return Date.parse(iso + "T00:00:00Z") / dayMs;
}

export function dateTickLabel(day: number, format: string): string {
  const d = new Date(day * dayMs);
  const iso = d.toISOString().slice(0, 10);
  const tokens: Record<string, string> = {
    yyyy: iso.slice(0, 4),
    yy: iso.slice(2, 4),
    mm: iso.slice(5, 7),
    m: String(d.getUTCMonth() + 1),
    dd: iso.slice(8),
    d: String(d.getUTCDate()),
    mmm: d.toLocaleString("en-US", { month: "short", timeZone: "UTC" }),
    mmmm: d.toLocaleString("en-US", { month: "long", timeZone: "UTC" }),
    ddd: d.toLocaleString("en-US", { weekday: "short", timeZone: "UTC" }),
    dddd: d.toLocaleString("en-US", { weekday: "long", timeZone: "UTC" }),
  };
  return format.toLowerCase() === "general"
    ? String(excelDateSerial(iso))
    : format.replace(
        /"([^"]*)"|\\(.)|\[[^\]]*\]|yyyy|yy|m{1,4}|d{1,4}/giu,
        (
          token: string,
          literal: string | undefined,
          escaped: string | undefined,
        ) => literal ?? escaped ?? tokens[token.toLowerCase()] ?? "",
      );
}
