import {
  deckCorePropsObjectSchema,
  slideCorePropsObjectSchema,
} from "./author-schemas.ts";
import { BuildError, toBuildDiagnostic } from "./diagnostics.ts";
import {
  slideLayoutCorePropsObjectSchema,
  slideMasterCorePropsObjectSchema,
} from "./masters.ts";
import type { SlideCapabilityModule } from "./types.ts";

export type ContainerScope = "deck" | "master" | "layout" | "slide";

export const containerCoreShapes = {
  deck: deckCorePropsObjectSchema.shape,
  master: slideMasterCorePropsObjectSchema.shape,
  layout: slideLayoutCorePropsObjectSchema.shape,
  slide: slideCorePropsObjectSchema.shape,
} satisfies Readonly<Record<ContainerScope, object>>;

/** Author property paths provided by a capability at each container level. */
export type ContainerSlots = Readonly<
  Partial<Record<ContainerScope, readonly string[]>>
>;

/** A capability's identity and slot metadata, available without loading its implementation. */
export type ContainerSlotDeclaration = {
  readonly declaration: string;
  /** Public selector name when it differs from the module declaration. */
  readonly selectionName?: string;
  readonly containerSlots: ContainerSlots;
};

const containerLabels = {
  deck: "Deck",
  master: "SlideMaster",
  layout: "SlideLayout",
  slide: "Slide",
} satisfies Readonly<Record<ContainerScope, string>>;

export function readContainerSlot(
  props: Readonly<Record<string, unknown>>,
  slot: string,
): unknown {
  const separator = slot.indexOf(".");
  if (separator === -1) return props[slot];
  const parent = props[slot.slice(0, separator)];
  return typeof parent === "object" && parent !== null
    ? (parent as Readonly<Record<string, unknown>>)[slot.slice(separator + 1)]
    : undefined;
}

export function createContainerSlotRegistry<
  T extends { readonly containerSlots?: ContainerSlots | undefined },
>(modules: Iterable<T>, catalog: readonly ContainerSlotDeclaration[] = []) {
  const owners = {
    deck: new Map<string, T>(),
    master: new Map<string, T>(),
    layout: new Map<string, T>(),
    slide: new Map<string, T>(),
  };
  const catalogOwners = {
    deck: new Map<string, string>(),
    master: new Map<string, string>(),
    layout: new Map<string, string>(),
    slide: new Map<string, string>(),
  };
  for (const { declaration, selectionName, containerSlots } of catalog) {
    for (const scope of Object.keys(catalogOwners) as ContainerScope[]) {
      for (const slot of containerSlots[scope] ?? []) {
        catalogOwners[scope].set(slot, selectionName ?? declaration);
      }
    }
  }
  for (const module of modules) {
    for (const scope of Object.keys(owners) as ContainerScope[]) {
      for (const slot of module.containerSlots?.[scope] ?? [])
        owners[scope].set(slot, module);
    }
  }
  return {
    owners,
    extractCoreProps(
      scope: ContainerScope,
      props: Readonly<Record<string, unknown>>,
    ): Record<string, unknown> {
      const core = Object.fromEntries(
        Object.entries(props).filter(([key]) =>
          Object.hasOwn(containerCoreShapes[scope], key),
        ),
      );
      const dottedKeys = new Set<string>();
      for (const slot of catalogOwners[scope].keys()) {
        if (slot.includes(".")) dottedKeys.add(slot);
      }
      for (const slot of owners[scope].keys()) {
        if (slot.includes(".")) dottedKeys.add(slot);
      }
      for (const slot of dottedKeys) {
        const separator = slot.indexOf(".");
        const parentKey = slot.slice(0, separator);
        const childKey = slot.slice(separator + 1);
        const parentVal = core[parentKey];
        if (
          typeof parentVal === "object" &&
          parentVal !== null &&
          !Array.isArray(parentVal) &&
          Object.hasOwn(parentVal, childKey)
        ) {
          const copy = { ...(parentVal as Readonly<Record<string, unknown>>) };
          delete copy[childKey];
          core[parentKey] = copy;
        }
      }
      return core;
    },
    collectCapabilityProps(
      scope: ContainerScope,
      props: Readonly<Record<string, unknown>>,
      exclude?: ReadonlySet<string>,
    ): Record<string, unknown> {
      const collected: Record<string, unknown> = {};
      for (const slot of owners[scope].keys()) {
        if (exclude?.has(slot) === true) continue;
        const separator = slot.indexOf(".");
        if (separator === -1) {
          if (Object.hasOwn(props, slot)) {
            collected[slot] = props[slot];
          }
          continue;
        }
        const value = readContainerSlot(props, slot);
        if (value === undefined) continue;
        const parentKey = slot.slice(0, separator);
        const childKey = slot.slice(separator + 1);
        const existing = collected[parentKey];
        collected[parentKey] =
          typeof existing === "object" &&
          existing !== null &&
          !Array.isArray(existing)
            ? {
                ...(existing as Readonly<Record<string, unknown>>),
                [childKey]: value,
              }
            : { [childKey]: value };
      }
      return collected;
    },
    validate(
      scope: ContainerScope,
      path: string,
      props: Readonly<Record<string, unknown>>,
    ): void {
      const scopeOwners = owners[scope];
      const knownOwners = catalogOwners[scope];
      const check = (key: string): void => {
        if (scopeOwners.has(key)) return;
        const label = containerLabels[scope];
        const capability = knownOwners.get(key);
        if (capability !== undefined) {
          if (readContainerSlot(props, key) !== undefined) {
            throw new BuildError([
              toBuildDiagnostic(
                path,
                "missing-capability",
                `No capability module registered for ${label}.${key}`,
                { capability, field: key },
              ),
            ]);
          }
          return;
        }
        throw new BuildError([
          toBuildDiagnostic(
            path,
            "unknown-prop",
            `${label} contains unknown parameter ${key}`,
            { field: key, prop: key, scope: "props" },
          ),
        ]);
      };
      for (const key of Object.keys(props)) {
        if (!Object.hasOwn(containerCoreShapes[scope], key)) check(key);
      }
      for (const key of knownOwners.keys()) {
        if (key.includes(".") && readContainerSlot(props, key) !== undefined)
          check(key);
      }
    },
  };
}

export type ContainerSlotRegistry<
  T extends { readonly containerSlots?: ContainerSlots | undefined } =
    SlideCapabilityModule,
> = ReturnType<typeof createContainerSlotRegistry<T>>;
