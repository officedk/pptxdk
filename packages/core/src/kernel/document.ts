import type {
  AllowedChild,
  ChildKindAt,
  PlacementAt,
  PlacementAfterAppend,
  SlotsAfterAppend,
  PlacedIn,
} from "#/kernel/node-placement.ts";
export { authorIdSchema } from "#/kernel/author-ids.ts";
export type { AuthorId } from "#/kernel/author-ids.ts";
export {
  backgroundRefSchema,
  deckCorePropsSchema,
  linkTargetSchema,
  placeholderSizeSchema,
  sectionPropKeys,
  sectionPropsSchema,
  slideBackgroundSchema,
  slideCorePropsSchema,
  slideDateTimeValueSchema,
  slideFooterValueSchema,
  slideNumberValueSchema,
  slideStyleSchema,
} from "#/kernel/author-schemas.ts";
export type {
  BackgroundRef,
  DeckCoreProps,
  LinkTarget,
  PlaceholderSize,
  SectionProps,
  SlideBackground,
  SlideDateTimeValue,
  SlideFooterValue,
  SlideNumberValue,
  SlideCoreProps,
  SlideStyle,
} from "#/kernel/author-schemas.ts";
import type { SlideCoreStyle, SlideStyle } from "#/kernel/author-schemas.ts";
export {
  dateTimeFooterPlaceholderSpecSchema,
  footerPlaceholderSpecSchema,
  footerPlaceholdersSchema,
  headerFooterSchema,
  type FooterPlaceholderSpec,
  type FooterPlaceholders,
  type HeaderFooter,
} from "#/kernel/masters.ts";
export {
  layoutLengthSchema,
  layoutSpacingSchema,
  layoutStyleSchema,
  paddingStyleSchema,
} from "#/kernel/layout-schemas.ts";
export type {
  LayoutLength,
  LayoutSpacing,
  PaddingStyle,
} from "#/kernel/layout-schemas.ts";
import type {
  DeclarationChild,
  DeclarationNode,
} from "#/kernel/declaration.ts";
import {
  insertDeclarationChild,
  readInternalDeclarationProps,
  registerInternalDeclarationProps,
  removeDeclarationChild,
  replaceDeclarationProps,
} from "#/kernel/document-internals.ts";
import { cloneExternalValue, snapshotValue } from "#/kernel/input-values.ts";
import {
  isSlideLayoutDefinition,
  type SlideLayoutDefinition,
  type SlideLayoutCoreProps,
  type SlideMasterCoreProps,
} from "#/kernel/masters.ts";
import type { PlaceholderMap } from "#/kernel/placeholders.ts";
import type { TextStyle, Theme, ThemeInput } from "#/kernel/theme.ts";
export {
  colorValueSchema,
  fontFaceSchema,
  fontReferenceSchema,
  fontSchema,
  fontSizeSchema,
  lineHeightSchema,
  textStyleSchema,
  themeFontSlotSchema,
  themeInputSchema,
  themeSchema,
} from "#/kernel/theme.ts";
export type {
  ColorValue,
  Font,
  FontFace,
  FontReference,
  FontSize,
  HexColor,
  LineHeight,
  TextStyle,
  Theme,
  ThemeFontSlot,
  ThemeInput,
} from "#/kernel/theme.ts";
import type {
  DeckCoreProps,
  SectionProps,
  SlideCoreProps,
} from "#/kernel/types.ts";

export type DocumentProps = Readonly<Record<string, unknown>>;
export type DocumentStyle = Readonly<Record<string, unknown>>;

export type DocumentUpdate<Props extends object> = {
  [Key in keyof Omit<Props, "children" | "style">]?:
    | Omit<Props, "children" | "style">[Key]
    | undefined;
};

export type StyleUpdate<Style extends object> = {
  [Key in keyof Style]?: Style[Key] | undefined;
};

export type RichTextItem<Parent extends string = string> =
  | string
  | (CommonNode &
      PlacementAt<Parent> & {
        readonly kind: string extends Parent ? string : AllowedChild<Parent>;
      });

type ChildNodeAt<Parent extends string, Child extends string> = CommonNode &
  PlacementAt<Parent> & {
    readonly kind: Child & ChildKindAt<Parent, Child>;
  };

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function declarationChild(item: RichTextItem): DeclarationChild {
  if (typeof item === "string") {
    return Object.freeze({ type: "#text", text: item });
  }
  if (item instanceof CommonNode) return item;
  throw new TypeError(
    "Rich text content must be a string or an editable document node",
  );
}

function requirePatchObject(value: unknown, label: string): void {
  if (!isRecord(value)) {
    throw new TypeError(`${label} must be an object`);
  }
}

function normalizeProps(
  props: Readonly<Record<string, unknown>>,
): Readonly<Record<string, unknown>> {
  const copy: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(props)) {
    if (key === "children" || value === undefined) continue;
    Object.defineProperty(copy, key, {
      configurable: false,
      enumerable: true,
      value: snapshotValue(value),
      writable: false,
    });
  }
  return Object.freeze(copy);
}

export { readInternalDeclarationProps };

/**
 * Common editable document node shared by command authoring and the React handoff.
 *
 * The node exposes a read-only declaration view to the formal build. Author mutations go through
 * `set`, `style`, and structure operations so parent ownership, value isolation, and update timing
 * stay in one place. Declaration getters return fresh isolated values; live nodes keep identity.
 */
export class CommonNode<
  Kind extends string = string,
  Props extends object = DocumentProps,
  Style extends object = DocumentStyle,
> implements DeclarationNode {
  readonly type: string;
  readonly kind: Kind;
  /** Page-affiliated declarations must be direct children of a slide. */
  readonly pageAffiliated: boolean;
  #props: Readonly<Record<string, unknown>>;
  #children: DeclarationChild[] = [];
  #childrenView: readonly DeclarationChild[] = Object.freeze([]);
  #parent: CommonNode | undefined;
  #owner: CommonNode | undefined;

  constructor(
    kind: Kind,
    type: string,
    props: Props = {} as Props,
    options: { readonly pageAffiliated?: boolean } = {},
  ) {
    this.kind = kind;
    this.type = type;
    this.pageAffiliated = options.pageAffiliated === true;
    const initialProps = normalizeProps(
      props as Readonly<Record<string, unknown>>,
    );
    this.#props = initialProps;
    registerInternalDeclarationProps(this, initialProps);
    if (kind === "deck") this.#owner = this;
  }

  /** Isolated declaration values for external inspection; mutating the returned value cannot edit the node. */
  get props(): Readonly<Record<string, unknown>> {
    return cloneExternalValue(this.#props);
  }

  /** Author id declared on this node, ignoring non-string values rejected by the formal build. */
  get id(): string | undefined {
    const value = this.#props["id"];
    return typeof value === "string" && value.trim() !== "" ? value : undefined;
  }

  /** Current parent container, or undefined while detached. */
  get parent(): CommonNode | undefined {
    return this.#parent;
  }

  /** Scoped author query rooted at this node; it searches children and stops at the next named scope. */
  get query(): AuthorQuery<this> {
    return new AuthorQuery<this>(this);
  }

  /** Read-only child declaration view; node entries keep their editable identity. */
  get children(): readonly DeclarationChild[] {
    return this.#childrenView;
  }

  /**
   * Adapter-only complete declaration replacement for one React commit.
   *
   * React commits all current JSX props, so absent fields must disappear instead of surviving from a
   * previous commit as they would under the author-facing single-level update. Values still pass
   * through the same field-level input snapshot as construction.
   */
  [replaceDeclarationProps](props: Readonly<Record<string, unknown>>): void {
    const next = normalizeProps(props);
    this.#props = next;
    registerInternalDeclarationProps(this, next);
  }

  /**
   * Adapter-only insertion or same-document reordering during React reconciliation.
   *
   * React may reposition an attached host instance with `insertBefore`; author `append` remains
   * strict and the adapter reaches this operation explicitly. Text entries are accepted so rich-text
   * containers can be reconciled in place without rebuilding their content.
   */
  [insertDeclarationChild](
    child: DeclarationChild,
    before?: DeclarationChild,
  ): void {
    if (before === child) return;
    if (child instanceof CommonNode) {
      if (child === this) {
        throw new Error("Cannot attach a node inside its own descendant tree");
      }
      if (child.#parent === this) {
        const index = this.#children.indexOf(child);
        if (index !== -1) this.#children.splice(index, 1);
      } else {
        this.assertCanInsert(child, true);
        const previousParent = child.#parent;
        if (previousParent !== undefined) previousParent.#detach(child);
        const owner = this.#owner;
        if (owner !== undefined) child.#assignOwner(owner);
        child.#parent = this;
      }
    } else {
      const index = this.#children.indexOf(child);
      if (index !== -1) this.#children.splice(index, 1);
    }
    const index = before === undefined ? -1 : this.#children.indexOf(before);
    if (index === -1) this.#children.push(child);
    else this.#children.splice(index, 0, child);
    this.#refreshChildren();
  }

  /** Adapter-only removal during React reconciliation; author removal remains `remove()`. */
  [removeDeclarationChild](child: DeclarationChild): void {
    this.#detach(child);
  }

  /** Applies an ordinary property update; `style` and `children` use their dedicated operations. */
  set(patch: DocumentUpdate<Props>): this {
    const record = patch as Readonly<Record<string, unknown>>;
    requirePatchObject(record, "set() patch");
    if ("style" in record || "children" in record) {
      throw new TypeError(
        "set() cannot update style or children; use style() and structural operations",
      );
    }
    const next = { ...this.#props };
    for (const [key, value] of Object.entries(record)) {
      if (value === undefined) delete next[key];
      else next[key] = snapshotValue(value);
    }
    const frozen = Object.freeze(next);
    this.#props = frozen;
    registerInternalDeclarationProps(this, frozen);
    return this;
  }

  /**
   * Updates only the supplied properties. Nested values replace earlier values and undefined removes a local declaration.
   * Layout uses the merged style, so a flex container can update its gap with `style({ gap: 8 })`.
   */
  style(patch: StyleUpdate<Style>): this {
    const record = patch as Readonly<Record<string, unknown>>;
    requirePatchObject(record, "style() patch");
    const current = isRecord(this.#props["style"]) ? this.#props["style"] : {};
    const next = { ...current };
    for (const [key, value] of Object.entries(record)) {
      if (value === undefined) delete next[key];
      else next[key] = snapshotValue(value);
    }
    const frozen = Object.freeze({
      ...this.#props,
      style: Object.freeze(next),
    });
    this.#props = frozen;
    registerInternalDeclarationProps(this, frozen);
    return this;
  }

  /** Detaches this node while retaining its document ownership, mirroring explicit removal semantics. */
  remove(): this {
    const parent = this.#parent;
    if (parent !== undefined) parent.#detach(this);
    return this;
  }

  /** Moves this node to a legal parent in the same document, before a direct sibling if supplied. For example, a Row moves between Tables and a Cell between Rows. */
  moveTo<
    const Parent extends string,
    const Child extends string,
    const Sibling extends string,
  >(
    this: ChildNodeAt<NoInfer<Parent>, Child>,
    parent: CommonNode & {
      readonly kind: Parent;
      append(...children: never[]): CommonNode;
    } & PlacedIn<SlotsAfterAppend<Parent, [NoInfer<Child>]>>,
    before?: ChildNodeAt<NoInfer<Parent>, Sibling>,
  ): this;
  moveTo(parent: CommonNode, before?: CommonNode): this {
    if (!(parent instanceof CommonContainer)) {
      throw new TypeError("moveTo() target must be an editable container");
    }
    if (before !== undefined && before.#parent !== parent) {
      throw new Error(
        "before must be a node that is a direct child of the target container",
      );
    }
    if (before === this) return this;
    parent.assertCanInsert(this, true);
    const previousParent = this.#parent;
    if (previousParent !== undefined) previousParent.#detach(this);
    parent.insertNode(this, before);
    return this;
  }

  #refreshChildren(): void {
    this.#childrenView = Object.freeze([...this.#children]);
  }

  #detach(child: DeclarationChild): void {
    const index = this.#children.indexOf(child);
    if (index === -1) return;
    this.#children.splice(index, 1);
    if (child instanceof CommonNode) child.#parent = undefined;
    this.#refreshChildren();
  }

  #ownerConflict(owner: CommonNode): boolean {
    if (this.#owner !== undefined && this.#owner !== owner) return true;
    return this.#children.some(
      (child) => child instanceof CommonNode && child.#ownerConflict(owner),
    );
  }

  #assignOwner(owner: CommonNode): void {
    if (this.#owner === undefined) this.#owner = owner;
    for (const child of this.#children) {
      if (child instanceof CommonNode) child.#assignOwner(owner);
    }
  }

  protected assertCanInsert(child: CommonNode, allowAttached = false): void {
    if (child === this) {
      throw new Error("Cannot attach a node inside its own descendant tree");
    }
    for (
      let ancestor = this.#parent;
      ancestor !== undefined;
      ancestor = ancestor.#parent
    ) {
      if (ancestor === child) {
        throw new Error("Cannot attach a node inside its own descendant tree");
      }
    }
    if (!allowAttached && child.#parent !== undefined) {
      throw new Error(
        "Node is already attached; use moveTo() for an explicit same-document move",
      );
    }
    const owner = this.#owner;
    if (owner !== undefined && child.#ownerConflict(owner)) {
      throw new Error("Cannot attach a node owned by another document");
    }
  }

  protected insertNode(child: CommonNode, before?: CommonNode): void {
    this.assertCanInsert(child);
    if (before !== undefined && before.#parent !== this) {
      throw new Error(
        "before must be a node that is a direct child of the target container",
      );
    }
    const owner = this.#owner;
    if (owner !== undefined) child.#assignOwner(owner);
    child.#parent = this;
    const index =
      before === undefined
        ? this.#children.length
        : this.#children.indexOf(before);
    this.#children.splice(index, 0, child);
    this.#refreshChildren();
  }

  protected insertRichTextItems(
    items: readonly RichTextItem[],
    replace: boolean,
  ): void {
    const next = items.map((item) => declarationChild(item));
    const seen = new Set<DeclarationChild>();
    for (const child of next) {
      if (seen.has(child)) {
        throw new Error("The same node cannot be attached twice");
      }
      seen.add(child);
      if (child instanceof CommonNode) this.assertCanInsert(child);
    }
    const owner = this.#owner;
    if (replace) {
      for (const child of this.#children) {
        if (child instanceof CommonNode) child.#parent = undefined;
      }
      this.#children = [];
    }
    for (const child of next) {
      if (child instanceof CommonNode) {
        child.#parent = this;
        if (owner !== undefined) child.#assignOwner(owner);
      }
      this.#children.push(child);
    }
    this.#refreshChildren();
  }
}

/** Editable structural container: deck, slide, section, box, and annotation-only containers. */
export class CommonContainer<
  Kind extends string = string,
  Props extends object = DocumentProps,
  Style extends object = DocumentStyle,
> extends CommonNode<Kind, Props, Style> {
  /** Appends detached children in order. Each child must belong directly to this kind of container. */
  append<const Children extends readonly string[]>(
    ...children: {
      readonly [I in keyof Children]: ChildNodeAt<Kind, Children[I]>;
    }
  ): this {
    const seen = new Set<CommonNode>();
    for (const child of children) {
      if (!(child instanceof CommonNode)) {
        throw new TypeError("append() accepts editable document nodes only");
      }
      if (seen.has(child)) {
        throw new Error("The same node cannot be attached twice");
      }
      seen.add(child);
      this.assertCanInsert(child);
    }
    for (const child of children) this.insertNode(child);
    return this;
  }
}

/** A container whose content determines which of its declared parent slots it can occupy. */
export class ContextualContainer<
  Kind extends string,
  Props extends object,
  Style extends object = DocumentStyle,
> extends CommonContainer<Kind, Props, Style> {
  override append<const Current extends this>(this: Current): Current;
  override append<
    const Current extends this,
    const Children extends readonly CommonNode[],
  >(
    this: Current & PlacementAfterAppend<Kind, Children>,
    ...children: Children & {
      readonly [I in keyof Children]: ChildNodeAt<Kind, Children[I]["kind"]>;
    } & ([SlotsAfterAppend<Kind, Children>] extends [never] ? never : unknown)
  ): Current & PlacementAfterAppend<Kind, Children>;
  override append(...children: readonly CommonNode[]): CommonNode {
    return super.append(...children);
  }
}

/** Rich-text container whose children may also be literal text. */
export class RichTextContainer<
  Kind extends string = string,
  Props extends object = DocumentProps,
  Style extends object = DocumentStyle,
> extends CommonContainer<Kind, Props, Style> {
  override append<const Children extends readonly string[]>(
    ...items: {
      readonly [I in keyof Children]: string | ChildNodeAt<Kind, Children[I]>;
    }
  ): this {
    this.insertRichTextItems(items, false);
    return this;
  }

  /** Replaces the text body with strings or child nodes. Paragraphs and inline runs accept inline content. Paragraph Steps belong in Text or Shape. */
  content(...items: readonly RichTextItem<Kind>[]): this {
    this.insertRichTextItems(items, true);
    return this;
  }
}

/** Public type-narrowing predicate used by scoped author queries. */
export type AuthorNodeGuard<Node extends CommonNode> = (
  node: CommonNode,
) => node is Node;

/** Explicit failures raised by scoped author queries instead of returning unchecked nodes. */
export class AuthorQueryError extends Error {
  readonly code: "invalid-id" | "missing-id" | "ambiguous-id" | "type-mismatch";

  constructor(code: AuthorQueryError["code"], message: string) {
    super(message);
    this.code = code;
    this.name = "AuthorQueryError";
  }
}

function assertAuthorId(id: string): void {
  if (typeof id !== "string" || id.trim() === "") {
    throw new AuthorQueryError(
      "invalid-id",
      "Author id must be a non-empty string",
    );
  }
}

function authorIdOf(node: CommonNode): string | undefined {
  const value = node.props["id"];
  return typeof value === "string" && value.trim() !== "" ? value : undefined;
}

function authorPath(node: CommonNode): string {
  const segments: string[] = [];
  for (
    let current: CommonNode | undefined = node;
    current !== undefined;
    current = current.parent
  ) {
    if (current.parent === undefined && current.kind === "deck") {
      segments.unshift("deck");
      continue;
    }
    const id = authorIdOf(current);
    segments.unshift(
      id === undefined ? current.kind : `${current.kind}[${id}]`,
    );
  }
  return segments.join("/");
}

/**
 * Author-facing locator over the live editable document.
 *
 * A query is scoped to one node. Lookups traverse anonymous layout nodes but stop at the next node
 * declaring an author id, so callers descend explicitly through named scopes. Pages always declare
 * their author id and act as the root author scope. Returned `.node` values are the same editable
 * instances the document holds; they are never build observations.
 */
export class AuthorQuery<Node extends CommonNode = CommonNode> {
  readonly #node: Node;

  constructor(node: Node) {
    this.#node = node;
  }

  /** Editable node at this query scope. */
  get node(): Node {
    return this.#node;
  }

  /** Readable path derived from the current parent chain and declared author ids. */
  get path(): string {
    return authorPath(this.#node);
  }

  /** Returns the single editable node named `id` directly in this scope. */
  getNode(id: string): CommonNode {
    assertAuthorId(id);
    return this.#one(id, "getNode").node;
  }

  /** Returns a scoped query handle for the single node named `id`, enabling stepwise lookups. */
  get(id: string): AuthorQuery {
    assertAuthorId(id);
    return this.#one(id, "get");
  }

  /** Lists every node named `id` in this scope; duplicates remain visible to callers before build validation. */
  getAll(id: string): readonly AuthorQuery[] {
    assertAuthorId(id);
    return Object.freeze(
      this.#matches(id).map((match) => new AuthorQuery(match)),
    );
  }

  /**
   * Returns the node named `id` after checking the caller's type predicate.
   *
   * Missing, ambiguous, and type-mismatched results throw `AuthorQueryError` with distinct codes so
   * callers never need an unchecked assertion to reach an editable capability node.
   */
  getAs<Selected extends CommonNode>(
    id: string,
    guard: AuthorNodeGuard<Selected>,
  ): Selected {
    const match = this.#one(id, "getAs").node;
    if (!guard(match)) {
      throw new AuthorQueryError(
        "type-mismatch",
        `Author id ${JSON.stringify(id)} does not match the expected node type`,
      );
    }
    return match;
  }

  #one(id: string, operation: string): AuthorQuery {
    assertAuthorId(id);
    const matches = this.#matches(id);
    if (matches.length === 0) {
      throw new AuthorQueryError(
        "missing-id",
        `No author node found for id ${JSON.stringify(id)} in ${this.path}`,
      );
    }
    if (matches.length > 1) {
      throw new AuthorQueryError(
        "ambiguous-id",
        `Author id ${JSON.stringify(id)} is duplicated in ${this.path}`,
      );
    }
    const [match] = matches;
    if (match === undefined) {
      throw new AuthorQueryError(
        "missing-id",
        `${operation} could not resolve author id ${JSON.stringify(id)}`,
      );
    }
    return new AuthorQuery(match);
  }

  #matches(id: string): readonly CommonNode[] {
    const matches: CommonNode[] = [];
    const visit = (parent: CommonNode): void => {
      for (const child of parent.children) {
        if (!(child instanceof CommonNode)) continue;
        const childId = authorIdOf(child);
        if (childId === id) matches.push(child);
        else if (childId === undefined) visit(child);
      }
    };
    visit(this.#node);
    return matches;
  }
}

/** Editable SlideLayout node owned by a SlideMaster. */
export class SlideLayoutContainer<
  P extends PlaceholderMap = PlaceholderMap,
  Props extends object = SlideLayoutCoreProps<P>,
> extends CommonContainer<"slide-layout", Props, SlideStyle> {
  // Retains the inferred placeholder map type parameter so Slide<layout> can extract P without casts.
  declare readonly "~placeholderMap"?: P;
}

/** Editable Slide node exposing named placeholder lookup alongside slide styling. */
export class SlideContainer<
  Props extends object = SlideCoreProps,
  Style extends object = SlideCoreStyle,
> extends CommonContainer<"slide", Props, Style> {
  /** Finds a bound placeholder node on this slide by its layout placeholder key. */
  placeholder(key: string): CommonNode | undefined {
    for (const child of this.children) {
      if (child instanceof CommonNode && child.props["placeholder"] === key) {
        return child;
      }
    }
    return undefined;
  }
}

/** Editable SlideMaster node owning its SlideLayouts in declaration order. */
export class SlideMasterContainer<
  Props extends object = SlideMasterCoreProps,
  Layout extends CommonNode = SlideLayoutContainer,
> extends CommonContainer<"slide-master", Props, SlideStyle> {
  /** Native theme bound to this master (shared by object identity across masters when reused). */
  get theme(): Theme | ThemeInput | undefined {
    return this.props["theme"] as Theme | ThemeInput | undefined;
  }

  /** Direct SlideLayout children owned by this master in `<p:sldLayoutIdLst>` order. */
  get layouts(): readonly Layout[] {
    return Object.freeze(
      this.children.filter(
        (child): child is Layout =>
          child instanceof CommonNode && child.kind === "slide-layout",
      ),
    );
  }
}

/** Editable Deck root node exposing its explicit SlideMasters. */
export class DeckContainer<
  Props extends object = DeckCoreProps,
  Master extends CommonNode = SlideMasterContainer,
> extends CommonContainer<"deck", Props, TextStyle> {
  /** Direct SlideMaster children owned by this deck in `<p:sldMasterIdLst>` order. */
  get masters(): readonly Master[] {
    return Object.freeze(
      this.children.filter(
        (child): child is Master =>
          child instanceof CommonNode && child.kind === "slide-master",
      ),
    );
  }
}

/** Creates the editable Deck node used by both React host expansion and command authoring. */
export function createDeckNode<
  Props extends object = DeckCoreProps,
  Master extends CommonNode = SlideMasterContainer,
>(props: Props): DeckContainer<Props, Master> {
  return new DeckContainer("deck", "deck", props);
}

/** Creates an editable SlideMaster node used by both React host expansion and command authoring. */
export function createSlideMasterNode<
  Props extends object = SlideMasterCoreProps,
  Layout extends CommonNode = SlideLayoutContainer,
>(props: Props = {} as Props): SlideMasterContainer<Props, Layout> {
  return new SlideMasterContainer("slide-master", "slide-master", props);
}

/** Creates an editable SlideLayout node from inline props or a shared `defineSlideLayout` definition. */
export function createSlideLayoutNode<
  P extends PlaceholderMap = PlaceholderMap,
  Props extends object = SlideLayoutCoreProps<P>,
>(
  propsOrDefinition: Props | SlideLayoutDefinition<P> = {} as Props,
): SlideLayoutContainer<P, Props> {
  if (isSlideLayoutDefinition(propsOrDefinition)) {
    const merged = {
      ...propsOrDefinition.props,
      layout: propsOrDefinition,
    } as unknown as Props;
    return new SlideLayoutContainer<P, Props>(
      "slide-layout",
      "slide-layout",
      merged,
    );
  }
  if (
    isRecord(propsOrDefinition) &&
    isSlideLayoutDefinition(propsOrDefinition["layout"])
  ) {
    const def = propsOrDefinition["layout"];
    const merged = {
      ...def.props,
      ...propsOrDefinition,
    } as unknown as Props;
    return new SlideLayoutContainer<P, Props>(
      "slide-layout",
      "slide-layout",
      merged,
    );
  }
  return new SlideLayoutContainer<P, Props>(
    "slide-layout",
    "slide-layout",
    propsOrDefinition,
  );
}

/** Creates the editable Slide node used by both React host expansion and command authoring. */
export function createSlideNode<
  Props extends object = SlideCoreProps,
  Style extends object = SlideCoreStyle,
>(props: Props): SlideContainer<Props, Style> {
  return new SlideContainer("slide", "slide", props);
}

/** Creates the editable Section node used by both React host expansion and command authoring. */
export function createSectionNode<Props extends object = SectionProps>(
  props: Props,
): CommonContainer<"section", Props> {
  return new CommonContainer("section", "section", props);
}
