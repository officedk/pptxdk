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
  catalog: readonly ContainerSlots[] = [],
) {
  const owners = {
    deck: new Map<string, SlideCapabilityModule>(),
    master: new Map<string, SlideCapabilityModule>(),
    layout: new Map<string, SlideCapabilityModule>(),
    slide: new Map<string, SlideCapabilityModule>(),
  };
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
      const knownKeys = catalog.flatMap((slots) => slots[scope] ?? []);
      const check = (key: string): void => {
        if (scopeOwners.has(key)) return;
        const label = containerLabels[scope];
        if (
          knownKeys.includes(key) &&
          readContainerSlot(props, key) !== undefined
        ) {
          throw new BuildError([
            toBuildDiagnostic(
              path,
              "missing-capability",
              `No capability module registered for ${label}.${key}`,
              {
                // Style backgrounds report the capability name used by the author-facing diagnostic.
                capability:
                  key === "style.background" ? "slide-background" : key,
                field: key,
              },
            ),
          ]);
        }
        if (knownKeys.includes(key)) return;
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
      for (const key of knownKeys) {
        if (key.includes(".") && readContainerSlot(props, key) !== undefined)
          check(key);
      }
    },
  };
}

export type ContainerSlotRegistry = ReturnType<
  typeof createContainerSlotRegistry
>;
