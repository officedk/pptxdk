import { createChartNode, type ChartProps } from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";

import { motionElement } from "#/author/motion-elements.ts";
import type { TypedElement } from "#/author/typed-element.ts";

export type { ChartProps } from "@pptxdk/core/document";
export type { TypedElement } from "#/author/typed-element.ts";

/** Native chart on the canvas. Supply series and axes as props. Takes no children. */
export function Chart(props: ChartProps): TypedElement<"chart"> {
  return motionElement("chart", {
    ...props,
    [hostNodeCreator]: createChartNode,
  }) as TypedElement<"chart">;
}
