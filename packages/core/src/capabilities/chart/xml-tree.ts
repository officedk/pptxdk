import { xmlEscape } from "#/kernel/pptx-write/xml.ts";

type XmlAttributes = Readonly<
  Record<string, string | number | boolean | undefined>
>;

type XmlNode = XmlElement | XmlRaw | string;

type Child = XmlNode | undefined | false | null | readonly Child[];

export type XmlRaw = { readonly raw: string };

export type XmlElement = {
  readonly name: string;
  readonly attributes: XmlAttributes;
  readonly children: readonly XmlNode[];
};

function flatten(children: readonly Child[], into: XmlNode[]): XmlNode[] {
  for (const child of children) {
    if (child === undefined || child === false || child === null) continue;
    if (typeof child === "string" || !Array.isArray(child))
      into.push(child as XmlNode);
    else flatten(child, into);
  }
  return into;
}

export function el(
  name: string,
  attributes: XmlAttributes | null = null,
  ...children: Child[]
): XmlElement {
  return {
    name,
    attributes: attributes ?? {},
    children: flatten(children, []),
  };
}

export function raw(value: string | undefined): XmlRaw | undefined {
  return value === undefined ? undefined : { raw: value };
}

function write(node: XmlNode, into: string[]): void {
  if (typeof node === "string") {
    into.push(xmlEscape(node));
    return;
  }
  if ("raw" in node) {
    into.push(node.raw);
    return;
  }
  into.push("<", node.name);
  for (const [key, value] of Object.entries(node.attributes)) {
    if (value === undefined) continue;
    const rendered =
      typeof value === "boolean" ? (value ? "1" : "0") : String(value);
    into.push(" ", key, '="', xmlEscape(rendered), '"');
  }
  if (node.children.length === 0) {
    into.push("/>");
    return;
  }
  into.push(">");
  for (const child of node.children) write(child, into);
  into.push("</", node.name, ">");
}

export function serialize(root: XmlElement): string {
  const into = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'];
  write(root, into);
  return into.join("");
}

export function serializeFragment(root: XmlElement): string {
  const into: string[] = [];
  write(root, into);
  return into.join("");
}
