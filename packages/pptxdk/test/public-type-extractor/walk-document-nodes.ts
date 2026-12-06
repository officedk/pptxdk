import type { CommonNode } from "@officedk/pptxdk";

/** Structural guard for editable nodes nested inside CommonNode children. */
export function isCommonNodeLike(value: unknown): value is CommonNode {
  return (
    typeof value === "object" &&
    value !== null &&
    "type" in value &&
    "props" in value &&
    "children" in value &&
    Array.isArray((value as { readonly children: unknown }).children)
  );
}

/** Visits one editable node tree in document order without recursing into props. */
export function walkDocumentNodes(
  root: CommonNode,
  visit: (node: CommonNode) => void,
): void {
  visit(root);
  for (const child of root.children) {
    if (isCommonNodeLike(child)) walkDocumentNodes(child, visit);
  }
}
