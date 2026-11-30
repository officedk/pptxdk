import type { MediaTrim } from "#/kernel/types.ts";

// Binary64 rounding boundaries terminate by the 1,075th fractional digit.
// Keep one more digit to distinguish longer nonzero tails from those boundaries.
const trimScale = 1076;
const decimalTime = new Intl.NumberFormat("en-US", {
  useGrouping: false,
  signDisplay: "never",
  maximumSignificantDigits: 17,
});

const trimUnitExponents: Readonly<Record<string, number>> = {
  h: 5,
  min: 4,
  s: 3,
  ms: 0,
  µs: -3,
  ns: -6,
};

/** Reads a native universal time offset into fixed-scale milliseconds. */
export function parseNativeTrimTime(
  raw: string | undefined,
): bigint | undefined {
  // The native offset's ABNF unit literals are case-insensitive for ASCII.
  const match = /^(\d+)(?:\.(\d+))?([A-Za-z]{1,3}|µ[sS])?$/u.exec(
    raw?.trim() ?? "",
  );
  if (match === null) return undefined;
  const [, integer = "", fraction = "", suffix = "ms"] = match;
  const unit = suffix.toLowerCase();
  const exponent = trimUnitExponents[unit];
  if (exponent === undefined) return undefined;
  const factor = unit === "h" ? 36n : unit === "min" ? 6n : 1n;
  const offset = scaleTrimTime(integer, fraction, exponent, factor);
  return offset !== undefined && Number.isFinite(trimTimeNumber(offset))
    ? offset
    : undefined;
}

function scaleTrimTime(
  integer: string,
  fraction: string,
  exponent: number,
  factor: bigint,
): bigint | undefined {
  const digits = integer + fraction;
  const first = digits.search(/[1-9]/u);
  if (first === -1) return 0n;
  const wholeDigits = integer.length + exponent - first;
  if (wholeDigits > 309) return undefined;
  // Scale with a few guard digits before multiplying the hour and minute factors.
  const length = Math.max(0, wholeDigits + trimScale + 2);
  const available = digits.slice(first, first + length);
  const product = BigInt(available.padEnd(length, "0") || "0") * factor;
  const tail = /[1-9]/u.test(digits.slice(first + length));
  const scaled = product / 100n;
  return product % 100n !== 0n || tail ? scaled | 1n : scaled;
}

function numericTrimTime(value: number): bigint {
  const [integer = "", fraction = ""] = decimalTime.format(value).split(".");
  return scaleTrimTime(integer, fraction, 0, 1n)!;
}

function formatTrimTime(value: bigint): string {
  const digits = value.toString().padStart(trimScale + 1, "0");
  const fraction = digits.slice(-trimScale).replace(/0+$/u, "");
  return digits.slice(0, -trimScale) + (fraction === "" ? "" : `.${fraction}`);
}

/** Converts a native time offset to the public millisecond representation. */
export function trimTimeNumber(value: bigint): number {
  return Number(formatTrimTime(value));
}

/** Chooses an authorable end that preserves the native amount removed. */
export function importNativeTrimEnd(
  removed: bigint,
  duration: number | undefined,
  start = 0n,
): MediaTrim["end"] {
  const fromEnd = trimTimeNumber(removed);
  if (duration !== undefined) {
    const nativeDuration = numericTrimTime(duration);
    const endpoint = nativeDuration - removed;
    if (endpoint <= start) return undefined;
    const absolute = trimTimeNumber(endpoint);
    // Prefer relative form when number subtraction would change a representable tail.
    if (
      nativeDuration - numericTrimTime(absolute) === removed &&
      (duration - absolute === fromEnd || numericTrimTime(fromEnd) !== removed)
    ) {
      return absolute;
    }
  }
  return { fromEnd };
}

/** Checks the interval against a known duration after individual values are parsed. */
export function isMediaTrimWithinDuration(
  { start = 0, end }: MediaTrim,
  duration: number,
): boolean {
  if (typeof end === "number") return start < end && end <= duration;
  return (
    numericTrimTime(start) + numericTrimTime(end?.fromEnd ?? 0) <
    numericTrimTime(duration)
  );
}

/** Largest millisecond delay represented by the native ST_TLTime unsigned integer. */
export const maxMediaStopDelay = 2 ** 32 - 1;

/** Quantizes an offline absolute interval to the native millisecond delay. */
export function mediaStopDelay(end: number, start = 0): number {
  return Math.max(1, Math.round(end - start));
}

/** Formats an end as native decimal milliseconds removed from the underlying asset. */
export function emitNativeTrimEnd(
  end: MediaTrim["end"],
  duration: number | undefined,
): string | undefined {
  if (typeof end === "number") {
    return duration === undefined
      ? undefined
      : formatTrimTime(numericTrimTime(duration) - numericTrimTime(end));
  }
  return end === undefined ? undefined : decimalTime.format(end.fromEnd);
}

/** Formats a public offset as native decimal milliseconds. */
export function emitNativeTrimStart(start: number): string {
  return decimalTime.format(start);
}

/** Validates trim bounds against clip duration, loop constraints, and native ST_TLTime stop delay. */
export function validateMediaTrimBounds(
  trim: MediaTrim | undefined,
  duration: number | undefined,
  loop: boolean,
):
  | {
      readonly field: "trim.end" | "trim.start" | "trim.end.fromEnd";
      readonly message: string;
    }
  | undefined {
  if (typeof trim?.end === "number" && duration === undefined) {
    if (loop) {
      return {
        field: "trim.end",
        message:
          "Media trim.end needs a known clip duration for looping. Use { fromEnd: milliseconds } to trim from the end.",
      };
    }
    if (mediaStopDelay(trim.end, trim.start) > maxMediaStopDelay) {
      return {
        field: "trim.end",
        message: `Media trim.end exceeds the native delay maximum of ${maxMediaStopDelay} milliseconds for media with unknown duration. Use { fromEnd: milliseconds } to trim from the end.`,
      };
    }
  }
  if (
    trim !== undefined &&
    duration !== undefined &&
    !isMediaTrimWithinDuration(trim, duration)
  ) {
    return {
      field:
        (trim.start ?? 0) >= duration
          ? "trim.start"
          : typeof trim.end === "object"
            ? "trim.end.fromEnd"
            : "trim.end",
      message:
        "Media trim must describe a nonempty range within the clip duration",
    };
  }
  return undefined;
}
