import { CapabilityError } from "#/kernel/diagnostics.ts";
import {
  bytesSha256,
  createSealedFontFace,
  inspectFontCandidateBytes,
  isImmutableBytes,
  markSealedFont,
  peekFontFaceResource,
} from "#/kernel/font-seal.ts";
import type { ResolveWork } from "#/kernel/resolve-work.ts";
import type { Font, FontFace, ThemeContext } from "#/kernel/theme.ts";
import type { FontStyleDescriptor } from "#/kernel/types.ts";

/** Canonical spacing for both host family queries and SFNT name comparisons. */
export function normalizeFontFamily(value: string): string {
  return value.trim().replace(/\s+/gu, " ");
}

/** Value returned synchronously or asynchronously by a {@link FontProvider} for a requested face descriptor. */
export type FontProviderResult =
  | Font
  | readonly (Uint8Array | FontFace)[]
  | Uint8Array
  | undefined;

/** On-demand font resource resolver invoked when deck declarations lack a requested `(family, weight, style)` face. */
export type FontProvider = (
  descriptor: FontStyleDescriptor,
  signal?: AbortSignal,
) => FontProviderResult | Promise<FontProviderResult>;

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

type NormalizedCandidate = {
  readonly face?: FontFace | undefined;
  readonly bytes: Uint8Array;
  readonly sha256: string;
  readonly substitute?: boolean | undefined;
  readonly embeddable?: boolean | undefined;
};

function isFontValue(value: unknown): value is Font {
  return (
    typeof value === "object" &&
    value !== null &&
    !Array.isArray(value) &&
    !(value instanceof Uint8Array) &&
    "family" in value &&
    typeof (value as { readonly family?: unknown }).family === "string"
  );
}

function collectFontCandidates(
  fontValue: Font,
  requestedKey: string,
): NormalizedCandidate[] {
  if (normalizeFontFamily(fontValue.family).toLowerCase() !== requestedKey) {
    return [];
  }
  const candidates: NormalizedCandidate[] = [];
  for (const face of fontValue.faces ?? []) {
    const resource = peekFontFaceResource(face);
    if (resource === undefined) continue;
    candidates.push({
      face,
      bytes: resource.bytes,
      sha256: resource.sha256,
      substitute: resource.substitute ?? fontValue.substitute,
      embeddable:
        resource.embeddable === false || fontValue.embeddable === false
          ? false
          : undefined,
    });
  }
  return candidates;
}

function collectProviderCandidates(
  result: FontProviderResult,
  requestedKey: string,
  descriptor: FontStyleDescriptor,
): NormalizedCandidate[] {
  if (result === undefined) return [];
  if (result instanceof Uint8Array) {
    return [{ bytes: result, sha256: bytesSha256(result) }];
  }
  if (Array.isArray(result)) {
    const candidates: NormalizedCandidate[] = [];
    for (const item of result) {
      if (item instanceof Uint8Array) {
        candidates.push({ bytes: item, sha256: bytesSha256(item) });
        continue;
      }
      if (typeof item === "object" && item !== null) {
        const face = item as FontFace;
        const resource = peekFontFaceResource(face);
        if (resource !== undefined) {
          candidates.push({
            face,
            bytes: resource.bytes,
            sha256: resource.sha256,
            substitute: resource.substitute,
            embeddable: resource.embeddable,
          });
        }
        continue;
      }
      throw new CapabilityError(
        "font-unavailable",
        `Font provider returned an unsupported face entry for ${descriptor.family}`,
        undefined,
        { font: descriptor, reason: "system-query-failed" },
      );
    }
    return candidates;
  }
  if (isFontValue(result)) {
    return collectFontCandidates(result, requestedKey);
  }
  throw new CapabilityError(
    "font-unavailable",
    `Font provider returned an unsupported result for ${descriptor.family}`,
    undefined,
    { font: descriptor, reason: "system-query-failed" },
  );
}

function matchSlotCandidates(
  candidates: readonly NormalizedCandidate[],
  descriptor: FontStyleDescriptor,
): readonly NormalizedCandidate[] {
  const staticMatches: NormalizedCandidate[] = [];
  const variableMatches: NormalizedCandidate[] = [];
  const unsupportedMatches: NormalizedCandidate[] = [];

  for (const candidate of candidates) {
    const { face, bytes } = candidate;
    const inspected = inspectFontCandidateBytes(bytes);
    if (inspected.kind === "variable") {
      if (
        (face?.weight !== undefined && face.weight !== descriptor.weight) ||
        (face?.style !== undefined && face.style !== descriptor.style)
      ) {
        continue;
      }
      const supportsWeight =
        inspected.wght !== undefined
          ? inspected.wght.min <= descriptor.weight &&
            descriptor.weight <= inspected.wght.max
          : descriptor.weight === inspected.weightClass;
      const supportsStyle =
        inspected.hasItal || inspected.hasSlntNegative
          ? true
          : descriptor.style === inspected.style;
      if (supportsWeight && supportsStyle) {
        variableMatches.push(candidate);
      }
      continue;
    }
    if (inspected.kind === "static") {
      const effectiveWeight =
        inspected.format === "woff"
          ? (face?.weight ?? descriptor.weight)
          : (face?.weight ?? inspected.weightClass);
      const effectiveStyle =
        inspected.format === "woff"
          ? (face?.style ?? descriptor.style)
          : (face?.style ?? inspected.style);
      if (
        effectiveWeight === descriptor.weight &&
        effectiveStyle === descriptor.style
      ) {
        staticMatches.push(candidate);
      }
      continue;
    }
    if (
      (face?.weight ?? descriptor.weight) === descriptor.weight &&
      (face?.style ?? descriptor.style) === descriptor.style
    ) {
      unsupportedMatches.push(candidate);
    }
  }

  return staticMatches.length > 0
    ? staticMatches
    : variableMatches.length > 0
      ? variableMatches
      : unsupportedMatches;
}

/** Each resolve owns its name bindings, prepared face bytes, and negative lookup results. */
export function createFontEnvironment(
  fonts: readonly (Font | FontProvider)[] = [],
): FontEnvironment {
  const preparation = new WeakMap<Font, PrepareFace>();
  const bindings = new Map<string, Font>();
  const preparedFamilies = new Map<string, readonly FontFace[]>();
  const resolvedSlots = new Set<string>();
  const providerMisses = new Set<string>();

  function applyMatchedSlot(
    candidates: readonly NormalizedCandidate[],
    descriptor: FontStyleDescriptor,
    key: string,
  ): boolean {
    const chosen = matchSlotCandidates(candidates, descriptor);
    if (chosen.length === 0) return false;

    const byDigest = new Map<string, NormalizedCandidate[]>();
    for (const candidate of chosen) {
      const group = byDigest.get(candidate.sha256);
      if (group !== undefined) {
        group.push(candidate);
      } else {
        byDigest.set(candidate.sha256, [candidate]);
      }
    }
    if (byDigest.size > 1) {
      throw new CapabilityError(
        "font-resource-conflict",
        `Multiple font resources provide ${descriptor.family} ${descriptor.weight} ${descriptor.style}`,
        undefined,
        { font: descriptor },
      );
    }

    const [sha256, group] = [...byDigest.entries()][0]!;
    const representative = group[0]!;
    const substitute = group.some((candidate) => candidate.substitute === true);
    const embeddable = group.every(
      (candidate) => candidate.embeddable !== false,
    );
    const ownedBytes = isImmutableBytes(representative.bytes)
      ? representative.bytes
      : new Uint8Array(representative.bytes);
    const face = createSealedFontFace({
      weight: descriptor.weight,
      style: descriptor.style,
      bytes: ownedBytes,
      sha256,
      ...(substitute ? { substitute: true } : {}),
      ...(embeddable ? {} : { embeddable: false }),
    });
    preparedFamilies.set(
      key,
      Object.freeze([...(preparedFamilies.get(key) ?? []), face]),
    );
    return true;
  }

  function resolve(family: string, declared?: Font): Font | undefined {
    if (
      declared &&
      (preparation.has(declared) ||
        declared.substitute ||
        declared.faces?.length)
    ) {
      return declared;
    }
    const key = family.toLowerCase();
    const canResolve = fonts.some(
      (entry) =>
        typeof entry === "function" ||
        normalizeFontFamily(entry.family).toLowerCase() === key,
    );
    if (!canResolve) {
      return declared && declared.family !== family
        ? markSealedFont({ ...declared, family })
        : declared;
    }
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
      if (resolvedSlots.has(slot)) return;
      const descriptor: FontStyleDescriptor = { family, weight, style };
      yield async (signal) => {
        signal?.throwIfAborted();
        for (const [index, entry] of fonts.entries()) {
          if (typeof entry !== "function") {
            const candidates = collectFontCandidates(entry, key);
            if (applyMatchedSlot(candidates, descriptor, key)) {
              resolvedSlots.add(slot);
              return;
            }
            continue;
          }
          const missKey = `${index}\u0000${slot}`;
          if (providerMisses.has(missKey)) continue;
          let result: FontProviderResult;
          try {
            result = await entry(descriptor, signal);
          } catch (error) {
            signal?.throwIfAborted();
            throw new CapabilityError(
              "font-unavailable",
              `Font provider failed for ${family}: ${error instanceof Error ? error.message : String(error)}`,
              undefined,
              { font: descriptor, reason: "system-query-failed" },
            );
          }
          signal?.throwIfAborted();
          const candidates = collectProviderCandidates(result, key, descriptor);
          if (applyMatchedSlot(candidates, descriptor, key)) {
            resolvedSlots.add(slot);
            return;
          }
          providerMisses.add(missKey);
        }
        resolvedSlots.add(slot);
      };
    });
    bindings.set(bindingKey, binding);
    return binding;
  }
  return { resolve, preparation };
}
