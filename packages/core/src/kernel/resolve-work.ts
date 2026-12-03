/** Suspends a binding at points where it needs asynchronous preparation work. */
export type ResolveWork<T> = Generator<
  (signal?: AbortSignal) => Promise<void>,
  T,
  void
>;

export function* completeBinding<T>(
  binding: T | ResolveWork<T>,
): ResolveWork<T> {
  if (
    typeof binding === "object" &&
    binding !== null &&
    Symbol.iterator in binding
  ) {
    return yield* binding;
  }
  return binding;
}

/** Runs a part of resolution that requires no asynchronous preparation work. */
export function finishResolveWork<T>(work: ResolveWork<T>): T {
  let step = work.next();
  while (!step.done) {
    step = work.throw(
      new Error("Asynchronous resolve work was not completed during binding"),
    );
  }
  return step.value;
}

export async function completeResolveWork<T>(
  work: ResolveWork<T>,
  signal?: AbortSignal,
): Promise<T> {
  let step = work.next();
  try {
    while (!step.done) {
      try {
        await step.value(signal);
      } catch (error) {
        signal?.throwIfAborted();
        step = work.throw(error);
        continue;
      }
      signal?.throwIfAborted();
      step = work.next();
    }
    return step.value;
  } finally {
    if (!step.done) work.return(undefined as T);
  }
}
