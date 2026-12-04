import { parse } from "@babel/parser";
import babelTraverse, { type NodePath } from "@babel/traverse";
import { BuildError, toBuildDiagnostic } from "@pptxdk/core/kernel";
import { nodePlacementError } from "@pptxdk/core/node-placement";

// Mount and author components can forward children to a different document container.
// Only these SDK imports establish a known parent or child in the declaration tree.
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
  if (!path?.isJSXElement()) return undefined;
  const tag = path.get("openingElement").get("name");
  if (tag.isJSXIdentifier() && /^[a-z]/u.test(tag.node.name)) return undefined;
  // Babel follows immutable local aliases and stops at imported or shadowed bindings.
  const name = tag.resolve();
  let component: string;
  let binding: NodePath | undefined;
  if (name.isJSXIdentifier() || name.isIdentifier()) {
    binding = name.scope.getBinding(name.node.name)?.path;
    if (!binding?.isImportSpecifier() || binding.node.importKind === "type")
      return undefined;
    const imported = binding.node.imported;
    component = imported.type === "Identifier" ? imported.name : imported.value;
  } else if (
    name.isJSXMemberExpression() ||
    (name.isMemberExpression() && !name.node.computed)
  ) {
    const object = (name.get("object") as NodePath).resolve();
    const property = name.node.property;
    if (
      !(object.isJSXIdentifier() || object.isIdentifier()) ||
      !(property.type === "Identifier" || property.type === "JSXIdentifier")
    )
      return undefined;
    binding = object.scope.getBinding(object.node.name)?.path;
    if (!binding?.isImportNamespaceSpecifier()) return undefined;
    component = property.name;
  } else {
    return undefined;
  }
  const declaration = binding.parent;
  if (
    declaration.type === "ImportDeclaration" &&
    declaration.importKind !== "type" &&
    declaration.source.value === "@officedk/pptxdk/react" &&
    Object.hasOwn(componentKinds, component)
  ) {
    return componentKinds[component as keyof typeof componentKinds];
  }
  return undefined;
}

export class SourcePlacementError extends BuildError {}

/** Check direct JSX children while their original source positions and lexical bindings are available. */
export function validateSourcePlacement(source: string, file: string): void {
  const tree = parse(source, {
    sourceType: "module",
    plugins: [
      "jsx",
      "typescript",
      "decorators",
      "decoratorAutoAccessors",
      "sourcePhaseImports",
      "deferredImportEvaluation",
      "deprecatedImportAssert",
    ],
  });
  babelTraverse.default(tree, {
    JSXElement(path) {
      const parent = elementKind(path);
      if (parent === undefined) return;
      const ancestors: string[] = [];
      let enclosing: NodePath | null = path.parentPath;
      while (enclosing !== null) {
        if (enclosing.isJSXExpressionContainer()) {
          enclosing = enclosing.parentPath;
          continue;
        }
        const kind = elementKind(enclosing);
        if (kind === undefined) break;
        ancestors.unshift(kind);
        enclosing = enclosing.parentPath;
      }
      for (const slot of path.get("children")) {
        const child = slot.isJSXExpressionContainer()
          ? slot.get("expression")
          : slot;
        const text =
          child.isJSXText() || child.isStringLiteral()
            ? child.node.value.trim() !== ""
            : child.isNumericLiteral() || child.isBigIntLiteral();
        const kind = text ? "#text" : elementKind(child);
        // Comment stores its plain text as a property, not a document child.
        if (kind === undefined || (parent === "comment" && kind === "#text"))
          continue;
        const message = nodePlacementError(parent, kind, ancestors);
        const location = child.node.loc?.start;
        if (message !== undefined && location !== undefined) {
          throw new SourcePlacementError([
            toBuildDiagnostic(
              `${file}:${location.line}:${location.column + 1}`,
              "invalid-structure",
              message,
            ),
          ]);
        }
      }
    },
  });
}
