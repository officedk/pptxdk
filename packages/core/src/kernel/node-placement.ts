export const corePlacements = {
  deck: [{ slot: "root", accepts: ["page", "master", "section"] }],
  section: [{ slot: "section", accepts: ["page"] }],
  slide: [
    {
      slot: "page",
      accepts: ["canvas", "media", "media-box", "page-affiliated"],
    },
  ],
  "#text": [{ slot: "literal", label: "Literal text", accepts: [] }],
} as const;

const extensionPlacement = [
  { slot: "canvas", accepts: ["canvas", "media", "literal"] },
] as const;
type Placement = {
  readonly slot: string;
  readonly accepts: readonly string[];
  readonly label?: string;
};
type Catalog = Readonly<Record<string, readonly Placement[]>>;

/** Unique per SDK installation so two versions can coexist in a TypeScript program. */
export declare const placementCatalog: unique symbol;
declare global {
  interface PptxdkPlacementCatalogs {}
}
type DocumentPlacements = PptxdkPlacementCatalogs extends {
  [placementCatalog]: infer Entries extends Catalog;
}
  ? Entries
  : typeof corePlacements;
type KnownKind = keyof DocumentPlacements;
type Variant<Kind extends string> = Kind extends KnownKind
  ? DocumentPlacements[Kind][number]
  : (typeof extensionPlacement)[number];
type Incoming<Kind extends string> = Variant<Kind>["slot"];
type Accepted<Kind extends string> = Variant<Kind>["accepts"][number];
export type AllowedChild<Parent extends string> = {
  [Child in KnownKind]: Extract<Incoming<Child>, Accepted<Parent>> extends never
    ? never
    : Child;
}[KnownKind];
export type ChildKindAt<
  Parent extends string,
  Child extends string,
> = string extends Parent | Child
  ? Child
  : Child extends string
    ? Extract<Incoming<Child>, Accepted<Parent>> extends never
      ? never
      : Child
    : never;

declare const placementSlot: unique symbol;
/** A context-sensitive container retains only the parent slots compatible with its appended children. */
export type PlacementAt<Parent extends string> = {
  readonly [placementSlot]?: string extends Parent ? string : Accepted<Parent>;
};
type PlacementChild = string | { readonly kind: string };
type ChildSlot<Child extends PlacementChild> = Child extends string
  ? Incoming<Child>
  : Child extends { readonly kind: infer Kind extends string }
    ? typeof placementSlot extends keyof Child
      ? Extract<Incoming<Kind>, Child[typeof placementSlot]>
      : Incoming<Kind>
    : never;

type IncompatibleChild<
  V extends Placement,
  Child extends PlacementChild,
> = Child extends PlacementChild
  ? Extract<ChildSlot<Child>, V["accepts"][number]> extends never
    ? Child
    : never
  : never;
type SlotsForChildren<
  V extends Placement,
  Child extends PlacementChild,
> = V extends Placement
  ? [IncompatibleChild<V, Child>] extends [never]
    ? V["slot"]
    : never
  : never;
export type SlotsAfterAppend<
  Kind extends string,
  Children extends readonly PlacementChild[],
> = SlotsForChildren<Variant<Kind>, Children[number]>;
export type PlacedIn<Slot extends string> = { readonly [placementSlot]?: Slot };

/** A container that still fits all of its slots needs no placement constraint. */
export type PlacementAfterAppend<
  Kind extends string,
  Children extends readonly PlacementChild[],
> = [Incoming<Kind>] extends [SlotsAfterAppend<Kind, Children>]
  ? unknown
  : PlacedIn<SlotsAfterAppend<Kind, Children>>;

function defaultLabel(kind: string): string {
  return kind.replace(
    /(^|-)([a-z])/gu,
    (_match, _separator: string, letter: string) => letter.toUpperCase(),
  );
}

/** Validates a declaration edge using all known authoring slots, including unselected capabilities. */
export function createPlacementValidator(catalog: Catalog) {
  const variants = (kind: string): readonly Placement[] =>
    Object.hasOwn(catalog, kind) ? catalog[kind]! : extensionPlacement;
  const label = (kind: string) =>
    catalog[kind]?.[0]?.label ?? defaultLabel(kind);
  function accepts(parent: Placement, child: string): boolean {
    return variants(child).some(({ slot }) => parent.accepts.includes(slot));
  }
  function parentsFor(child: string): string[] {
    return Object.keys(catalog).filter((kind) =>
      variants(kind).some((position) => accepts(position, child)),
    );
  }
  return (
    parent: string,
    child: string,
    ancestors: readonly string[] = [],
  ): string | undefined => {
    const positions = variants(parent);
    let relevant = positions;
    if (positions.length > 1 && ancestors.length > 0) {
      // Narrow each container before consulting its accepted slots, so nested Boxes
      // retain the page or canvas restriction of their enclosing host.
      let inherited = variants(ancestors[0]!);
      for (const kind of [...ancestors.slice(1), parent]) {
        const outer = inherited;
        inherited = variants(kind).filter(({ slot }) =>
          outer.some(({ accepts }) => accepts.includes(slot)),
        );
      }
      relevant = inherited;
    }
    if (relevant.some((position) => accepts(position, child))) return undefined;
    if (
      relevant.length > 0 &&
      positions.some((position) => accepts(position, child))
    ) {
      const allowed = Object.keys(catalog).filter((kind) =>
        relevant.some((position) => accepts(position, kind)),
      );
      const first = Math.max(
        0,
        ancestors.findLastIndex((kind) => kind !== parent),
      );
      const container = ancestors
        .slice(first)
        .reverse()
        .map(label)
        .join(" in ");
      const message = `${label(child)} is inside ${label(parent)} in ${container}. This slot accepts ${allowed.map(label).join(", ")}.`;
      if (parent !== "box") return message;
      const compatibleSlots = positions
        .filter((position) => accepts(position, child))
        .map(({ slot }) => slot);
      const hosts = parentsFor(child).filter(
        (kind) =>
          kind !== parent &&
          variants(kind).some(
            (position) =>
              accepts(position, child) &&
              compatibleSlots.some((slot) => position.accepts.includes(slot)),
          ),
      );
      if (hosts.length === 0) return message;
      return `${message} Place ${label(child)} under ${hosts.map(label).join(" or ")}, either directly or in ${label(parent)}.`;
    }
    const parents = parentsFor(child);
    if (parents.length === 0)
      return `${label(child)} belongs at the document root.`;
    return `${label(child)} must be a direct child of ${parents.map(label).join(", ")}.`;
  };
}
