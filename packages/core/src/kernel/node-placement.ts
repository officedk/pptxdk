const canvasParents = [
  "slide",
  "slide-layout",
  "slide-master",
  "box",
  "group",
  "motion-scope",
  "motion-step",
] as const;
const bodyParents = ["text", "shape", "cell", "notes"] as const;
const inlineParents = [
  ...bodyParents,
  "paragraph",
  "span",
  "sup",
  "sub",
] as const;

/** Direct declaration edges shared by the editable document and source authors. */
const parentsByKind = {
  deck: [],
  section: ["deck"],
  slide: ["deck", "section"],
  "slide-master": ["deck"],
  "slide-layout": ["slide-master"],
  row: ["table"],
  cell: ["row"],
  notes: ["slide"],
  comment: ["slide"],
  placeholder: ["slide"],
  paragraph: [...bodyParents, "motion-step"],
  span: inlineParents,
  sup: inlineParents,
  sub: inlineParents,
  "date-time": inlineParents,
  "slide-number": inlineParents,
  text: canvasParents,
  shape: canvasParents,
  box: canvasParents,
  group: canvasParents,
  line: canvasParents,
  image: canvasParents,
  table: canvasParents,
  chart: canvasParents,
  audio: ["slide", "box"],
  video: ["slide", "box"],
  "motion-scope": canvasParents,
  "motion-step": [...canvasParents, "text", "shape"],
} as const;

type DocumentKind = keyof typeof parentsByKind;
type CanvasParent = (typeof canvasParents)[number];

/** Extension declarations compose on the canvas and may provide their own containers. */
export type AllowedParent<Child extends string> = Child extends DocumentKind
  ? (typeof parentsByKind)[Child][number]
  : CanvasParent;

export type AllowedChild<Parent extends string> = {
  [Child in DocumentKind]: Parent extends AllowedParent<Child> ? Child : never;
}[DocumentKind];

// Custom canvas containers expose the same direct child slot as a Box.
type ParentSlot<Parent extends string> = Parent extends DocumentKind
  ? Parent
  : "box";
export type ChildKindAt<
  Parent extends string,
  Child extends string,
> = string extends Parent | Child
  ? Child
  : Child extends string
    ? ParentSlot<Parent> extends AllowedParent<Child>
      ? Child
      : never
    : never;

function isDocumentKind(kind: string): kind is DocumentKind {
  return Object.hasOwn(parentsByKind, kind);
}

function label(kind: string): string {
  if (kind === "#text") return "Literal text";
  if (kind === "motion-step") return "Step";
  return kind.replace(
    /(^|-)([a-z])/gu,
    (_match, _separator: string, letter: string) => letter.toUpperCase(),
  );
}

/** Returns the placement error for one direct edge. A Step's content slot depends on its own parent. */
export function nodePlacementError(
  parent: string,
  child: string,
  grandparent?: string,
): string | undefined {
  if (parent === "motion-step" && grandparent !== undefined) {
    const inText = grandparent === "text" || grandparent === "shape";
    if (inText && child !== "paragraph")
      return `${label(child)} is in the paragraph slot of Step inside ${label(grandparent)}. Only Paragraph belongs there.`;
    if (!inText && child === "paragraph")
      return "Paragraph belongs in Text, Shape, Cell, Notes, or a Step inside Text or Shape.";
  }
  if (child === "#text") {
    if (
      !isDocumentKind(parent) ||
      inlineParents.some((kind) => kind === parent)
    )
      return undefined;
    return `Literal text belongs in ${inlineParents.map(label).join(", ")}.`;
  }
  if (isDocumentKind(child)) {
    const parents: readonly string[] = parentsByKind[child];
    if (
      parents.includes(parent) ||
      (!isDocumentKind(parent) && parents.includes("box"))
    )
      return undefined;
    if (parents.length === 0) return "Deck belongs at the document root.";
    return `${label(child)} must be a direct child of ${parents.map(label).join(", ")}.`;
  }
  if (
    isDocumentKind(parent) &&
    !canvasParents.some((kind) => kind === parent)
  ) {
    const children = Object.entries(parentsByKind)
      .filter(([, parents]) => parents.some((kind) => kind === parent))
      .map(([kind]) => label(kind));
    return children.length === 0
      ? `${label(parent)} has no child slot for ${label(child)}.`
      : `${label(child)} is inside ${label(parent)}, which accepts ${children.join(", ")}.`;
  }
  return undefined;
}
