import type { ThemeContext } from "#/kernel/capability.ts";

import { type XmlElement } from "../xml-tree.ts";

export function assertNever(value: never): never {
  throw new Error(`Unhandled chart model variant: ${JSON.stringify(value)}`);
}

export function grouping(
  stacking: "clustered" | "standard" | "stacked" | "percent",
): string {
  switch (stacking) {
    case "clustered":
      return "clustered";
    case "standard":
      return "standard";
    case "stacked":
      return "stacked";
    case "percent":
      return "percentStacked";
  }
  return assertNever(stacking);
}

export type GroupEmitContext = {
  readonly theme: ThemeContext;
  readonly items: readonly XmlElement[];
  readonly groupLabels: XmlElement | undefined;
};
