import { readFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";

import { markImmutableBytes } from "#/kernel/font-seal.ts";

type LocalFile = string | URL;

/** Suspends a binding only at points where it needs local resource bytes. */
export type ResolveWork<T> = Generator<
  LocalFile | ((signal?: AbortSignal) => Promise<void>),
  T,
  Uint8Array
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

/** Runs a part of resolution after its resource bytes have been prepared. */
export function finishResolveWork<T>(
  work: ResolveWork<T>,
  readPrepared?: (file: LocalFile) => Uint8Array,
): T {
  let step = work.next();
  while (!step.done) {
    let bytes: Uint8Array;
    try {
      if (readPrepared === undefined || typeof step.value === "function")
        throw new Error("Local resource was not prepared during binding");
      bytes = readPrepared(step.value);
    } catch (error) {
      step = work.throw(error);
      continue;
    }
    step = work.next(bytes);
  }
  return step.value;
}

export function createResolveFileCache() {
  const files = new Map<string, Uint8Array>();
  const pathOf = (file: LocalFile) =>
    file instanceof URL ? fileURLToPath(file) : file;
  return {
    readPrepared: (file: LocalFile): Uint8Array => {
      const bytes = files.get(pathOf(file));
      if (bytes === undefined)
        throw new Error("Local resource was not prepared during binding");
      return bytes;
    },
    async complete<T>(work: ResolveWork<T>, signal?: AbortSignal): Promise<T> {
      let step = work.next();
      try {
        while (!step.done) {
          let bytes: Uint8Array | undefined;
          try {
            if (typeof step.value === "function") {
              await step.value(signal);
            } else {
              const path = pathOf(step.value);
              bytes =
                files.get(path) ??
                markImmutableBytes(await readFile(path, { signal }));
              files.set(path, bytes);
            }
          } catch (error) {
            signal?.throwIfAborted();
            step = work.throw(error);
            continue;
          }
          signal?.throwIfAborted();
          step = bytes === undefined ? work.next() : work.next(bytes);
        }
        return step.value;
      } finally {
        if (!step.done) work.return(undefined as T);
      }
    },
  };
}
