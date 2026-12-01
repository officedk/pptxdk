export const corePlacements = {
  deck: [{ slot: "root", accepts: ["page", "master", "section"] }],
  section: [{ slot: "section", accepts: ["page"] }],
  slide: [{ slot: "page", accepts: ["canvas", "media", "page-affiliated"] }],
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
type IncompatibleChild<
  V extends Placement,
  Child extends string,
> = Child extends string
  ? Extract<Incoming<Child>, V["accepts"][number]> extends never
    ? Child
    : never
  : never;
type SlotsForChildren<
  V extends Placement,
  Child extends string,
> = V extends Placement
  ? [IncompatibleChild<V, Child>] extends [never]
    ? V["slot"]
    : never
  : never;
export type SlotsAfterAppend<
  Kind extends string,
  Children extends readonly string[],
> = SlotsForChildren<Variant<Kind>, Children[number]>;
export type PlacedIn<Slot extends string> = { readonly [placementSlot]?: Slot };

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
  return (
    parent: string,
    child: string,
    grandparent?: string,
  ): string | undefined => {
    const positions = variants(parent);
    const relevant =
      grandparent === undefined
        ? positions
        : positions.filter((position) =>
            variants(grandparent).some((ancestor) =>
              ancestor.accepts.includes(position.slot),
            ),
          );
    if (relevant.some((position) => accepts(position, child))) return undefined;
    if (relevant.length > 0 && relevant.length < positions.length) {
      const allowed = Object.keys(catalog).filter((kind) =>
        relevant.some((position) => accepts(position, kind)),
      );
      return `${label(child)} is inside ${label(parent)} in ${label(grandparent!)}. This slot accepts ${allowed.map(label).join(", ")}.`;
    }
    const parents = Object.keys(catalog).filter((kind) =>
      variants(kind).some((position) => accepts(position, child)),
    );
    if (parents.length === 0)
      return `${label(child)} belongs at the document root.`;
    return `${label(child)} must be a direct child of ${parents.map(label).join(", ")}.`;
  };
}
