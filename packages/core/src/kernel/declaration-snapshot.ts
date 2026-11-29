import {
  type DeclarationChild,
  type DeclarationContainer,
  type DeclarationNode,
  isDeclarationNode,
} from "#/kernel/declaration.ts";
import { readInternalDeclarationProps } from "#/kernel/document-internals.ts";
import { CommonNode } from "#/kernel/document.ts";
import { snapshotValue } from "#/kernel/input-values.ts";
import { isSlideLayoutDefinition } from "#/kernel/masters.ts";

const preparedContainers = new WeakSet<DeclarationContainer>();

export function isCapturedDeclaration(
  value: unknown,
): value is DeclarationContainer {
  return (
    typeof value === "object" &&
    value !== null &&
    preparedContainers.has(value as DeclarationContainer)
  );
}

type Draft = {
  type: string;
  props: Readonly<Record<string, unknown>>;
  children: readonly DeclarationChild[];
  pageAffiliated?: boolean;
};

/** Captures the declaration tree and its explicit layout references before a stage yields. */
export function captureDeclaration(
  input: DeclarationContainer | DeclarationNode,
): DeclarationContainer {
  if (
    typeof input === "object" &&
    input !== null &&
    preparedContainers.has(input)
  )
    return input;
  const known = new Map<DeclarationNode, Draft>();
  const copyChild = (child: DeclarationChild): DeclarationChild => {
    if (!isDeclarationNode(child)) {
      return Object.freeze({ type: "#text", text: child.text });
    }
    const previous = known.get(child);
    if (previous !== undefined) return previous;
    const pageAffiliated = child.pageAffiliated;
    const next: Draft = {
      type: child.type,
      props: {},
      children: [],
      ...(pageAffiliated === undefined ? {} : { pageAffiliated }),
    };
    known.set(child, next);
    next.children = Object.freeze(child.children.map(copyChild));
    return next;
  };
  const children = isDeclarationNode(input)
    ? [copyChild(input)]
    : typeof input === "object" &&
        input !== null &&
        Array.isArray(input.children)
      ? input.children.map(copyChild)
      : [];
  for (const [node, copy] of known) {
    const source = readInternalDeclarationProps(node);
    const layout = copy.type === "slide" ? source["layout"] : undefined;
    let snapshotLayout: DeclarationNode | undefined;
    if (isDeclarationNode(layout) && !isSlideLayoutDefinition(layout)) {
      snapshotLayout = known.get(layout);
      if (snapshotLayout === undefined) {
        const { id, name } = readInternalDeclarationProps(layout);
        snapshotLayout = Object.freeze({
          type: layout.type,
          props: Object.freeze({
            id: snapshotValue(id),
            name: snapshotValue(name),
          }),
          children: Object.freeze([]),
        });
      }
    }
    if (node instanceof CommonNode) {
      copy.props =
        snapshotLayout === undefined
          ? source
          : Object.freeze({ ...source, layout: snapshotLayout });
    } else {
      const props: Record<string, unknown> = Object.create(null);
      for (const key of Object.keys(source)) {
        props[key] =
          key === "layout" && copy.type === "slide"
            ? (snapshotLayout ?? snapshotValue(layout))
            : snapshotValue(source[key]);
      }
      copy.props = Object.freeze(props);
    }
    Object.freeze(copy);
  }
  const prepared = Object.freeze({ children: Object.freeze(children) });
  preparedContainers.add(prepared);
  return prepared;
}
