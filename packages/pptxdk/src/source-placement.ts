import { parse } from "@babel/parser";
import babelTraverse, { type NodePath } from "@babel/traverse";
import { BuildError, nodePlacementError, toBuildDiagnostic } from "@pptxdk/core/kernel";

// Only public components that produce a document node have a direct child slot.
// Mount and author components can route children into an entirely different container.
const componentKinds = {
  Audio: "audio",
  Box: "box",
  Cell: "cell",
  Chart: "chart",
  Comment: "comment",
  DateTime: "date-time",
  Deck: "deck",
  Group: "group",
  Image: "image",
  Line: "line",
  MotionScope: "motion-scope",
  Notes: "notes",
  P: "paragraph",
  Placeholder: "placeholder",
  Row: "row",
  Section: "section",
  Shape: "shape",
  Slide: "slide",
  SlideLayout: "slide-layout",
  SlideMaster: "slide-master",
  SlideNumber: "slide-number",
  Span: "span",
  Step: "motion-step",
  Sub: "sub",
  Sup: "sup",
  Table: "table",
  Text: "text",
  Video: "video",
} satisfies Partial<Record<keyof typeof import("./react.ts"), string>>;

function elementKind(path: NodePath | null): string | undefined {
  if (!path?.isJSXElement()) return;
  const name = path.node.openingElement.name;
  let component: string;
  let binding: NodePath | undefined;
  if (name.type === "JSXIdentifier" && !/^[a-z]/u.test(name.name)) {
    binding = path.scope.getBinding(name.name)?.path;
    if (!binding?.isImportSpecifier() || binding.node.importKind === "type") return;
    const imported = binding.node.imported;
    component = imported.type === "Identifier" ? imported.name : imported.value;
  } else if (name.type === "JSXMemberExpression" && name.object.type === "JSXIdentifier") {
    binding = path.scope.getBinding(name.object.name)?.path;
    if (!binding?.isImportNamespaceSpecifier()) return;
    component = name.property.name;
  } else {
    return;
  }
  const declaration = binding.parent;
  if (declaration.type === "ImportDeclaration" &&
      declaration.importKind !== "type" &&
      declaration.source.value === "@officedk/pptxdk/react" &&
      Object.hasOwn(componentKinds, component)) {
    return componentKinds[component as keyof typeof componentKinds];
  }
  return undefined;
}

export class SourcePlacementError extends BuildError {}

/** Check direct JSX children while their original source positions and lexical bindings are available. */
export function validateSourcePlacement(source: string, file: string): void {
  const tree = parse(source, {
    sourceType: "module",
    plugins: ["jsx", "typescript", "decorators-legacy"],
  });
  babelTraverse.default(tree, {
    JSXElement(path) {
      const parent = elementKind(path);
      if (parent === undefined) return;
      const grandparent = elementKind(path.parentPath);
      for (const child of path.get("children")) {
        const kind = elementKind(child) ??
          (child.isJSXText() && child.node.value.trim() !== "" ? "#text" : undefined);
        // Comment stores its plain text as a property, not a document child.
        if (kind === undefined || (parent === "comment" && kind === "#text")) continue;
        const message = nodePlacementError(parent, kind, grandparent);
        const location = child.node.loc?.start;
        if (message !== undefined && location !== undefined) {
          throw new SourcePlacementError([
            toBuildDiagnostic(`${file}:${location.line}:${location.column + 1}`, "invalid-structure", message),
          ]);
        }
      }
    },
  });
}
