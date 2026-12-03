import { CapabilityError } from "#/kernel/diagnostics.ts";
import {
  fontFaceSchema,
  fontSchema,
  type Font,
  type FontFace,
} from "#/kernel/font-schemas.ts";
import {
  bytesSha256,
  createSealedFontFace,
  inspectFontCandidateBytes,
  isImmutableBytes,
  markSealedFont,
  peekFontFaceResource,
  peekSealedFontFaceResource,
  type FontCandidateInspector,
  type InspectedFontCandidate,
} from "#/kernel/font-seal.ts";
import type { ResolveWork } from "#/kernel/resolve-work.ts";
import type { ThemeContext } from "#/kernel/theme.ts";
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
  inspectCandidate?: FontCandidateInspector,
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
  readonly panose?: string | undefined;
  readonly pitchFamily?: number | undefined;
  readonly substitute?: boolean | undefined;
  readonly embeddable?: boolean | undefined;
};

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
      panose: resource.panose,
      pitchFamily: resource.pitchFamily,
      substitute: resource.substitute ?? fontValue.substitute,
      embeddable:
        resource.embeddable === false || fontValue.embeddable === false
          ? false
          : undefined,
    });
  }
  return candidates;
}

function providerResultError(
  descriptor: FontStyleDescriptor,
  message: string,
): CapabilityError {
  return new CapabilityError("font-unavailable", message, undefined, {
    font: descriptor,
    reason: "system-query-failed",
  });
}

function nonEmptyProviderBytesCandidate(
  bytes: Uint8Array,
  descriptor: FontStyleDescriptor,
): NormalizedCandidate {
  if (bytes.byteLength === 0) {
    throw providerResultError(
      descriptor,
      `Font provider returned empty font bytes for ${descriptor.family}`,
    );
  }
  return { bytes, sha256: bytesSha256(bytes) };
}

function collectProviderCandidates(
  result: FontProviderResult,
  requestedKey: string,
  descriptor: FontStyleDescriptor,
): NormalizedCandidate[] {
  if (result === undefined) return [];
  if (result instanceof Uint8Array) {
    return [nonEmptyProviderBytesCandidate(result, descriptor)];
  }
  if (Array.isArray(result)) {
    const candidates: NormalizedCandidate[] = [];
    for (const item of result) {
      if (item instanceof Uint8Array) {
        candidates.push(nonEmptyProviderBytesCandidate(item, descriptor));
        continue;
      }
      const sealed = peekSealedFontFaceResource(item);
      if (
        sealed !== undefined &&
        sealed.bytes instanceof Uint8Array &&
        sealed.bytes.byteLength > 0
      ) {
        candidates.push({
          face: item as FontFace,
          bytes: sealed.bytes,
          sha256: sealed.sha256,
          panose: sealed.panose,
          pitchFamily: sealed.pitchFamily,
          substitute: sealed.substitute,
          embeddable: sealed.embeddable,
        });
        continue;
      }
      let parsedFace: ReturnType<typeof fontFaceSchema.safeParse>;
      try {
        parsedFace = fontFaceSchema.safeParse(item);
      } catch {
        throw providerResultError(
          descriptor,
          `Font provider returned an unsupported face entry for ${descriptor.family}`,
        );
      }
      if (parsedFace.success && parsedFace.data.data instanceof Uint8Array) {
        const rawBytes = parsedFace.data.data;
        candidates.push({
          face: parsedFace.data,
          bytes: rawBytes,
          sha256: bytesSha256(rawBytes),
        });
        continue;
      }
      throw providerResultError(
        descriptor,
        `Font provider returned an unsupported face entry for ${descriptor.family}`,
      );
    }
    return candidates;
  }
  let parsedFont: ReturnType<typeof fontSchema.safeParse>;
  try {
    parsedFont = fontSchema.safeParse(result);
  } catch {
    throw providerResultError(
      descriptor,
      `Font provider returned an unsupported result for ${descriptor.family}`,
    );
  }
  if (parsedFont.success) {
    return collectFontCandidates(parsedFont.data, requestedKey);
  }
  throw providerResultError(
    descriptor,
    `Font provider returned an unsupported result for ${descriptor.family}`,
  );
}

type MatchedCandidate = {
  readonly candidate: NormalizedCandidate;
  readonly inspected: InspectedFontCandidate;
};

function matchSlotCandidates(
  candidates: readonly NormalizedCandidate[],
  descriptor: FontStyleDescriptor,
  inspectCandidate: FontCandidateInspector,
): readonly MatchedCandidate[] {
  const staticMatches: MatchedCandidate[] = [];
  const variableMatches: MatchedCandidate[] = [];
  const unsupportedMatches: MatchedCandidate[] = [];

  for (const candidate of candidates) {
    const { face, bytes, sha256 } = candidate;
    const inspected = inspectCandidate(bytes, sha256);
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
        variableMatches.push({ candidate, inspected });
      }
      continue;
    }
    if (inspected.kind === "static") {
      const effectiveWeight = face?.weight ?? inspected.weightClass;
      const effectiveStyle = face?.style ?? inspected.style;
      if (
        effectiveWeight === descriptor.weight &&
        effectiveStyle === descriptor.style
      ) {
        staticMatches.push({ candidate, inspected });
      }
      continue;
    }
    if (
      (face?.weight ?? descriptor.weight) === descriptor.weight &&
      (face?.style ?? descriptor.style) === descriptor.style
    ) {
      unsupportedMatches.push({ candidate, inspected });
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
    inspectCandidate: FontCandidateInspector,
  ): boolean {
    const chosen = matchSlotCandidates(
      candidates,
      descriptor,
      inspectCandidate,
    );
    if (chosen.length === 0) return false;

    const byDigest = new Map<string, MatchedCandidate[]>();
    for (const entry of chosen) {
      const group = byDigest.get(entry.candidate.sha256);
      if (group !== undefined) {
        group.push(entry);
      } else {
        byDigest.set(entry.candidate.sha256, [entry]);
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
    const substitute = group.some(
      (entry) => entry.candidate.substitute === true,
    );
    const embeddable = group.every(
      (entry) => entry.candidate.embeddable !== false,
    );
    const ownedBytes = isImmutableBytes(representative.candidate.bytes)
      ? representative.candidate.bytes
      : new Uint8Array(representative.candidate.bytes);
    const panose =
      group.find((entry) => entry.candidate.panose !== undefined)?.candidate
        .panose ??
      (representative.inspected.kind !== "unsupported"
        ? representative.inspected.panose
        : undefined);
    const pitchFamily =
      group.find((entry) => entry.candidate.pitchFamily !== undefined)
        ?.candidate.pitchFamily ??
      (representative.inspected.kind !== "unsupported"
        ? representative.inspected.pitchFamily
        : undefined);
    const effectiveWeight =
      representative.inspected.kind === "static"
        ? (representative.candidate.face?.weight ??
          representative.inspected.weightClass)
        : (representative.candidate.face?.weight ?? descriptor.weight);
    const effectiveStyle =
      representative.inspected.kind === "static"
        ? (representative.candidate.face?.style ??
          representative.inspected.style)
        : (representative.candidate.face?.style ?? descriptor.style);
    const face = createSealedFontFace({
      weight: effectiveWeight,
      style: effectiveStyle,
      bytes: ownedBytes,
      sha256,
      ...(panose === undefined ? {} : { panose }),
      ...(pitchFamily === undefined ? {} : { pitchFamily }),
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
    const key = normalizeFontFamily(family).toLowerCase();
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
    preparation.set(
      binding,
      function* (weight, style, inspectCandidate = inspectFontCandidateBytes) {
        const slot = JSON.stringify([key, weight, style]);
        if (resolvedSlots.has(slot)) return;
        const descriptor: FontStyleDescriptor = { family, weight, style };
        yield async (signal) => {
          signal?.throwIfAborted();
          for (const [index, entry] of fonts.entries()) {
            if (typeof entry !== "function") {
              const candidates = collectFontCandidates(entry, key);
              if (
                applyMatchedSlot(candidates, descriptor, key, inspectCandidate)
              ) {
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
            const candidates = collectProviderCandidates(
              result,
              key,
              descriptor,
            );
            if (
              applyMatchedSlot(candidates, descriptor, key, inspectCandidate)
            ) {
              resolvedSlots.add(slot);
              return;
            }
            providerMisses.add(missKey);
          }
          resolvedSlots.add(slot);
        };
      },
    );
    bindings.set(bindingKey, binding);
    return binding;
  }
  return { resolve, preparation };
}
