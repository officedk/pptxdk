type Prices<T> = {
  readonly open?: T | undefined;
  readonly high: T;
  readonly low: T;
  readonly close: T;
};

/** Native series indexes, embedded columns, legend entries and build steps all use this order. */
export function orderedPrices<T>(prices: Prices<T>): T[] {
  const { open, high, low, close } = prices;
  return open === undefined ? [high, low, close] : [open, high, low, close];
}

/** Resolve rejects an invalid observation; import recovers the same observation as one closed day. */
export function invalidPriceObservation(values: readonly (number | null)[]) {
  if (values.every((value) => value === null)) return undefined;
  if (values.some((value) => value === null))
    return "A trading day must contain all prices or be entirely blank";
  const [high, low, close] = values.slice(-3) as number[];
  if (high! < low!) return "High must be greater than or equal to low";
  if (close! < low! || close! > high!)
    return "Close must be between low and high";
  if (values.length === 4 && (values[0]! < low! || values[0]! > high!))
    return "Open must be between low and high";
  return undefined;
}
