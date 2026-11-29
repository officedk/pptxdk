import { createChartNode, type ChartProps } from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";

import { motionElement } from "#/author/motion-elements.ts";
import type { TypedElement } from "#/author/typed-element.ts";

export type { ChartProps } from "@pptxdk/core/document";
export type { TypedElement } from "#/author/typed-element.ts";

/** Declares an object compiled into a native chart by the official capability module. */
export function Chart(props: ChartProps): TypedElement<"chart"> {
  return motionElement("chart", {
    ...props,
    [hostNodeCreator]: createChartNode,
  }) as TypedElement<"chart">;
}
