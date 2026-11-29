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

export function createContainerSlotRegistry(
  modules: Iterable<SlideCapabilityModule>,
  catalog: readonly ContainerSlotDeclaration[] = [],
) {
  const owners = {
    deck: new Map<string, SlideCapabilityModule>(),
    master: new Map<string, SlideCapabilityModule>(),
    layout: new Map<string, SlideCapabilityModule>(),
    slide: new Map<string, SlideCapabilityModule>(),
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

export type ContainerSlotRegistry = ReturnType<
  typeof createContainerSlotRegistry
>;
