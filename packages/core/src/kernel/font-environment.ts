import { CapabilityError } from "#/kernel/diagnostics.ts";
import {
  bytesSha256,
  createSealedFontFace,
  markSealedFont,
} from "#/kernel/font-seal.ts";
import type { ResolveWork } from "#/kernel/resolve-work.ts";
import type { Font, FontFace, ThemeContext } from "#/kernel/theme.ts";
import type { FontStyleDescriptor } from "#/kernel/types.ts";

/** Canonical spacing for both host family queries and SFNT name comparisons. */
export function normalizeFontFamily(value: string): string {
  return value.trim().replace(/\s+/gu, " ");
}

/** Returns exact static SFNT faces from the installed fonts, or an empty list for an absent face. */
export type SystemFontQuery = (
  face: FontStyleDescriptor,
  signal?: AbortSignal,
) => Promise<readonly Uint8Array[]>;
/** A distribution supplies a lazy, exact face without exposing font files to other stages. */
export type BundledFontFace = FontStyleDescriptor & {
  readonly load: () => Promise<FontFace>;
};
type PrepareFace = (
  weight: number,
  style: FontStyleDescriptor["style"],
) => ResolveWork<void>;
export type FontEnvironment = {
  readonly resolve: (family: string, declared?: Font) => Font | undefined;
  readonly preparation: WeakMap<Font, PrepareFace>;
};
const environments = new WeakMap<ThemeContext, FontEnvironment>();

export function bindFontEnvironment(
  theme: ThemeContext,
  environment: FontEnvironment,
): void {
  environments.set(theme, environment);
}

export function namedFacePreparation(
  theme: ThemeContext,
  font: Font | string | undefined,
): PrepareFace | undefined {
  return typeof font === "object"
    ? environments.get(theme)?.preparation.get(font)
    : undefined;
}

/** Each resolve owns its name bindings, prepared face bytes, and negative lookup results. */
export function createFontEnvironment(
  bundled: readonly BundledFontFace[],
  query?: SystemFontQuery,
): FontEnvironment {
  const preparation = new WeakMap<Font, PrepareFace>();
  const bindings = new Map<string, Font>();
  const preparedFamilies = new Map<string, readonly FontFace[]>();
  const queried = new Set<string>();
  function resolve(family: string, declared?: Font): Font | undefined {
    if (
      declared &&
      (preparation.has(declared) ||
        declared.substitute ||
        declared.faces?.length)
    )
      return declared;
    const key = family.toLowerCase();
    const bundledFamilies = bundled.filter(
      (font) => normalizeFontFamily(font.family).toLowerCase() === key,
    );
    if (query === undefined && bundledFamilies.length === 0)
      return declared && declared.family !== family
        ? markSealedFont({ ...declared, family })
        : declared;
    const restricted = declared?.embeddable === false;
    const bindingKey = JSON.stringify([family, restricted]);
    const prior = bindings.get(bindingKey);
    if (prior) return prior;
    const binding = markSealedFont({
      family,
      ...(restricted ? { embeddable: false } : {}),
      get faces() {
        return preparedFamilies.get(key) ?? [];
      },
    });
    preparation.set(binding, function* (weight, style) {
      const slot = JSON.stringify([key, weight, style]);
      if (queried.has(slot)) return;
      const packaged = bundledFamilies.filter(
        (face) => face.weight === weight && face.style === style,
      );
      if (packaged.length > 0) {
        yield async () => {
          const faces = await Promise.all(packaged.map((face) => face.load()));
          preparedFamilies.set(
            key,
            Object.freeze([...(preparedFamilies.get(key) ?? []), ...faces]),
          );
          queried.add(slot);
        };
        return;
      }
      if (!query) return;
      const face = { family, weight, style };
      yield async (signal) => {
        let candidates: readonly Uint8Array[];
        try {
          candidates = await query(face, signal);
        } catch (error) {
          signal?.throwIfAborted();
          throw new CapabilityError(
            "font-unavailable",
            `System font query failed for ${family}: ${error instanceof Error ? error.message : String(error)}`,
            undefined,
            { font: face, reason: "system-query-failed" },
          );
        }
        const byDigest = new Map(
          candidates.map((bytes) => [bytesSha256(bytes), bytes]),
        );
        if (byDigest.size > 1)
          throw new CapabilityError(
            "font-resource-conflict",
            `Multiple installed files provide ${family} ${weight} ${style}`,
            undefined,
            { font: face },
          );
        for (const [sha256, bytes] of byDigest) {
          const face = createSealedFontFace({
            weight,
            style,
            bytes: new Uint8Array(bytes),
            sha256,
          });
          preparedFamilies.set(
            key,
            Object.freeze([...(preparedFamilies.get(key) ?? []), face]),
          );
        }
        queried.add(slot);
      };
    });
    bindings.set(bindingKey, binding);
    return binding;
  }
  return { resolve, preparation };
}
