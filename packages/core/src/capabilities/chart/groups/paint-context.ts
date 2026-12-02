import type { Rect } from "#/kernel/capability.ts";
import type { ChartDisplayBlanksAs } from "#chart/chart-types.ts";
import type {
  DataLabelTextContext,
  PlacedDataLabel,
} from "#chart/preview/data-labels.ts";
import type { ChartFillPainter } from "#chart/preview/style.ts";
import type { AxisScale, PlottedPointAnchor } from "#chart/preview/types.ts";

export type GroupPaintContext = DataLabelTextContext & {
  readonly groupIndex: number;
  readonly scales: ReadonlyMap<string, AxisScale>;
  readonly plotRect: Rect;
  readonly displayBlanksAs: ChartDisplayBlanksAs | undefined;
  readonly manualPlot: boolean;
  readonly paintFill: ChartFillPainter;
};

export interface PaintedGroup {
  readonly svg: string;
  readonly anchors: readonly PlottedPointAnchor[];
  readonly sliceLabels?: readonly PlacedDataLabel[];
}
