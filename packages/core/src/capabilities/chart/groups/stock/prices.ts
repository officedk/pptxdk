type Prices<T> = {
  readonly open?: T | undefined;
  readonly high: T;
  readonly low: T;
  readonly close: T;
};

const roles = ["open", "high", "low", "close"] as const;

/** Native series indexes, embedded columns, legend entries and build steps all use this order. */
export function orderedPrices<T>(prices: Prices<T>): T[] {
  const { open, high, low, close } = prices;
  return open === undefined ? [high, low, close] : [open, high, low, close];
}

/** The caller supplies one observation in native series order. Both import and resolve use this rule. */
export function invalidPriceObservation(values: readonly (number | null)[]) {
  const missing = values.indexOf(null);
  if (missing !== -1) {
    if (values.every((value) => value === null)) return undefined;
    return {
      role: roles[missing + roles.length - values.length]!,
      message: "A trading day must contain all prices or be entirely blank",
    };
  }
  const high = values.at(-3)!,
    low = values.at(-2)!,
    close = values.at(-1)!;
  if (low > high)
    return { role: "low", message: "Low must be less than or equal to high" };
  if (close < low || close > high)
    return { role: "close", message: "Close must be between low and high" };
  if (values.length === 4 && (values[0]! < low || values[0]! > high))
    return { role: "open", message: "Open must be between low and high" };
  return undefined;
}
