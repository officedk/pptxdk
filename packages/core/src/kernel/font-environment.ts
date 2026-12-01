import { CapabilityError } from "#/kernel/diagnostics.ts";
import {
  bytesSha256,
  createSealedFontFace,
  markSealedFont,
} from "#/kernel/font-seal.ts";
import type { ResolveWork } from "#/kernel/resolve-work.ts";
import type { Font, FontFace, ThemeContext } from "#/kernel/theme.ts";
import type { FontStyleDescriptor } from "#/kernel/types.ts";

/** Returns exact static SFNT faces from the installed fonts, or an empty list for an absent face. */
export type SystemFontQuery = (
  face: FontStyleDescriptor,
  signal?: AbortSignal,
) => Promise<readonly Uint8Array[]>;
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
  bundled: readonly Font[],
  query?: SystemFontQuery,
): FontEnvironment {
  const preparation = new WeakMap<Font, PrepareFace>();
  const bindings = new Map<string, Font>();
  const hostFamilies = new Map<string, FontFace[]>();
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
      (font) => font.family.toLowerCase() === key,
    );
    if (query === undefined && bundledFamilies.length === 0) return declared;
    const restricted = declared?.embeddable === false;
    const bindingKey = JSON.stringify([family, restricted]);
    const prior = bindings.get(bindingKey);
    if (prior) return prior;
    const binding = markSealedFont({
      family,
      ...(restricted ? { embeddable: false } : {}),
      get faces() {
        return [
          ...bundledFamilies.flatMap((f) => f.faces ?? []),
          ...(hostFamilies.get(key) ?? []),
        ];
      },
    });
    if (query) {
      preparation.set(binding, function* (weight, style) {
        const slot = JSON.stringify([key, weight, style]);
        if (queried.has(slot)) return;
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
            const faces = hostFamilies.get(key) ?? [];
            faces.push(
              createSealedFontFace({
                weight,
                style,
                bytes: new Uint8Array(bytes),
                sha256,
              }),
            );
            hostFamilies.set(key, faces);
          }
          queried.add(slot);
        };
      });
    }
    bindings.set(bindingKey, binding);
    return binding;
  }
  return { resolve, preparation };
}
