import type {
  NativeLink,
  NativePlaceholderRef,
  ThemeContext,
} from "#/kernel/capability.ts";
import { namespaces } from "#/kernel/pptx-write/xml.ts";
import { placeholderRefXml, pxToEmu } from "#/kernel/pptx-write/xml.ts";

import { chartLegendPositions } from "./chart-labels.ts";
import type { ParsedChart, ParsedChartGroup } from "./chart-model.ts";
import type {
  ChartFrameLayout,
  ChartLegendEntryConfig,
} from "./chart-types.ts";
import { emitColumn } from "./groups/bar-column/emit.ts";
import { bubbleChartSeries, emitBubble } from "./groups/bubble/emit.ts";
import { type GroupEmitContext } from "./groups/emit-context.ts";
import { visitChartGroup, type FamilyHandlers } from "./groups/families.ts";
import { emitLineArea } from "./groups/line-area/emit.ts";
import { emitOfPie } from "./groups/of-pie/emit.ts";
import { emitPie } from "./groups/pie-doughnut/emit.ts";
import { emitRadar } from "./groups/radar/emit.ts";
import { scatterChartSeries, emitScatter } from "./groups/scatter/emit.ts";
import { emitStock } from "./groups/stock/emit.ts";
import { axes } from "./native-axes.ts";
import { type ChartTextStyleXml } from "./native-labels.ts";
import { categoryChartSeries } from "./native-series.ts";
import { frameShape, transparent } from "./native-style.ts";
import {
  type ChartSeriesCells,
  type ChartCells,
  chartCells,
  type ErrorBarChannelMap,
  errorBarChannels,
} from "./workbook.ts";
import {
  type XmlElement,
  el,
  raw,
  serialize,
  serializeFragment,
} from "./xml-tree.ts";

const chartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";

const drawingNamespace =
  "http://schemas.openxmlformats.org/drawingml/2006/main";

function chartGroup(
  group: ParsedChartGroup,
  groupIndex: number,
  cells: ChartCells,
  textStyles: ChartTextStyleXml,
  channels: ErrorBarChannelMap,
  theme: ThemeContext,
): XmlElement {
  // Keep authored group text defaults at their native level so that series
  // can inherit future edits after import. Series and points emit effective
  // styles for consumers that render those label records independently.
  const groupStyle = textStyles.groupDataLabels?.get(groupIndex);
  const groupLabels =
    groupStyle === undefined ? undefined : el("c:dLbls", null, raw(groupStyle));
  const seriesCell = (seriesIndex: number): ChartSeriesCells => {
    const value = cells.series.get(seriesIndex);
    if (value === undefined) {
      throw new Error(
        `Chart series ${seriesIndex} is missing workbook columns`,
      );
    }
    return value;
  };
  const items =
    group.kind === "bubble"
      ? group.series.map((series) =>
          bubbleChartSeries(
            group,
            series,
            seriesCell(series.seriesIndex),
            groupIndex,
            group.varyColors === true && cells.series.size === 1,
            textStyles,
            channels,
            theme,
          ),
        )
      : group.kind === "scatter"
        ? group.series.map((series) =>
            scatterChartSeries(
              group,
              series,
              seriesCell(series.seriesIndex),
              groupIndex,
              textStyles,
              channels,
              theme,
            ),
          )
        : group.series.map((series) =>
            categoryChartSeries(
              group,
              series,
              seriesCell(series.seriesIndex),
              groupIndex,
              textStyles,
              channels,
              theme,
            ),
          );
  return visitChartGroup(group, { items, groupLabels, theme }, groupWriters);
}

function legendEntries(
  parsed: ParsedChart,
  styles: ChartTextStyleXml,
): XmlElement[] {
  const entries: Record<number, ChartLegendEntryConfig> = {
    ...parsed.legend?.entries,
  };
  const group = parsed.groups[0];
  if (
    group?.kind === "doughnut" &&
    group.data.kind === "independent-categories"
  ) {
    const firstCount = group.series[0]?.categories.length ?? 0;
    const maximumCount = Math.max(
      firstCount,
      ...group.series.map((series) => series.categories.length),
    );
    for (let index = firstCount; index < maximumCount; index++)
      entries[index] = { hidden: true };
  }
  return Object.entries(entries).map(([index, entry]) =>
    el(
      "c:legendEntry",
      null,
      el("c:idx", { val: index }),
      entry.hidden === undefined
        ? raw(styles.legendEntries?.get(Number(index)))
        : el("c:delete", { val: entry.hidden }),
    ),
  );
}

function manualLayout(
  area: ChartFrameLayout,
  box: { readonly width: number; readonly height: number },
  inner = false,
): XmlElement {
  const fraction = (value: number, total: number) =>
    Math.round((value / total) * 1e6) / 1e6;
  return el(
    "c:layout",
    null,
    el(
      "c:manualLayout",
      null,
      inner ? el("c:layoutTarget", { val: "inner" }) : undefined,
      el("c:xMode", { val: "edge" }),
      el("c:yMode", { val: "edge" }),
      el("c:x", { val: fraction(area.left, box.width) }),
      el("c:y", { val: fraction(area.top, box.height) }),
      area.width === undefined
        ? undefined
        : el("c:w", { val: fraction(area.width, box.width) }),
      area.height === undefined
        ? undefined
        : el("c:h", { val: fraction(area.height, box.height) }),
    ),
  );
}

export function chartPartXml(
  parsed: ParsedChart,
  box: { readonly width: number; readonly height: number },
  relatedRelationshipId: string,
  textStyles: ChartTextStyleXml,
  theme: ThemeContext,
): string {
  const chartLang =
    (typeof parsed.style?.lang === "string" ? parsed.style.lang : undefined) ??
    theme.textStyle.lang ??
    "en-US";
  // PowerPoint otherwise plots incomplete bubble observations and closed market days at zero.
  const blanks =
    parsed.displayBlanksAs ??
    (parsed.groups.some(
      (group) => group.kind === "stock" || group.kind === "bubble",
    )
      ? "gap"
      : undefined);
  const cells = chartCells(parsed);
  const channels = errorBarChannels(parsed, cells.nextColumn + 1);
  const title = typeof parsed.title === "object" ? parsed.title : undefined;
  return serialize(
    el(
      "c:chartSpace",
      {
        "xmlns:c": chartNamespace,
        "xmlns:a": drawingNamespace,
        "xmlns:r": namespaces.r,
      },
      el("c:date1904", { val: false }),
      el("c:lang", { val: chartLang }),
      el("c:roundedCorners", { val: false }),
      parsed.colorMapOverride === undefined
        ? undefined
        : el("c:clrMapOvr", parsed.colorMapOverride),
      el(
        "c:chart",
        null,
        textStyles.title === undefined
          ? undefined
          : el(
              "c:title",
              null,
              raw(textStyles.title.text),
              title?.layout === undefined
                ? undefined
                : manualLayout(title.layout, box),
              title?.overlay === undefined
                ? undefined
                : el("c:overlay", { val: title.overlay }),
              frameShape(title, theme),
              raw(textStyles.title.properties),
            ),
        el("c:autoTitleDeleted", { val: parsed.title === undefined }),
        el(
          "c:plotArea",
          null,
          parsed.plotArea?.layout === undefined
            ? el("c:layout")
            : manualLayout(parsed.plotArea.layout, box, true),
          parsed.groups.map((group, groupIndex) =>
            chartGroup(group, groupIndex, cells, textStyles, channels, theme),
          ),
          axes(parsed, cells, textStyles, theme),
          parsed.dataTable === undefined
            ? undefined
            : el(
                "c:dTable",
                null,
                el("c:showHorzBorder", {
                  val: parsed.dataTable.showHorzBorder ?? true,
                }),
                el("c:showVertBorder", {
                  val: parsed.dataTable.showVertBorder ?? true,
                }),
                el("c:showOutline", {
                  val: parsed.dataTable.showOutline ?? true,
                }),
                el("c:showKeys", { val: parsed.dataTable.showKeys ?? true }),
                frameShape({ border: parsed.dataTable.line }, theme),
                raw(textStyles.dataTable),
              ),
          frameShape(parsed.plotArea, theme),
        ),
        parsed.legend === undefined
          ? undefined
          : el(
              "c:legend",
              null,
              el("c:legendPos", {
                val: chartLegendPositions[parsed.legend.position],
              }),
              legendEntries(parsed, textStyles),
              parsed.legend.layout === undefined
                ? undefined
                : manualLayout(parsed.legend.layout, box),
              parsed.legend.overlay === undefined
                ? undefined
                : el("c:overlay", { val: parsed.legend.overlay }),
              frameShape(parsed.legend, theme),
              raw(textStyles.legend),
            ),
        el("c:plotVisOnly", { val: true }),
        blanks === undefined
          ? undefined
          : el("c:dispBlanksAs", { val: blanks }),
      ),
      transparent(),
      raw(textStyles.chart),
      el(
        "c:externalData",
        { "r:id": relatedRelationshipId },
        el("c:autoUpdate", { val: false }),
      ),
    ),
  );
}

export function chartFrameXml(
  id: number,
  name: string,
  box: {
    readonly x: number;
    readonly y: number;
    readonly width: number;
    readonly height: number;
  },
  relationshipId: string,
  link: NativeLink | undefined,
  placeholder?: NativePlaceholderRef,
): string {
  const linkAttributes = {
    ...(link?.relationshipId === undefined
      ? {}
      : { "r:id": link.relationshipId }),
    ...(link?.action === undefined ? {} : { action: link.action }),
  };
  return serializeFragment(
    el(
      "p:graphicFrame",
      null,
      el(
        "p:nvGraphicFramePr",
        null,
        el(
          "p:cNvPr",
          { id, name },
          link === undefined ? undefined : el("a:hlinkClick", linkAttributes),
        ),
        placeholder === undefined
          ? el("p:cNvGraphicFramePr")
          : el(
              "p:cNvGraphicFramePr",
              null,
              el("a:graphicFrameLocks", { noGrp: "1" }),
            ),
        placeholder === undefined
          ? el("p:nvPr")
          : el("p:nvPr", null, raw(placeholderRefXml(placeholder))),
      ),
      el(
        "p:xfrm",
        null,
        el("a:off", { x: pxToEmu(box.x), y: pxToEmu(box.y) }),
        el("a:ext", { cx: pxToEmu(box.width), cy: pxToEmu(box.height) }),
      ),
      el(
        "a:graphic",
        null,
        el(
          "a:graphicData",
          { uri: chartNamespace },
          el("c:chart", {
            "xmlns:c": chartNamespace,
            "xmlns:r": namespaces.r,
            "r:id": relationshipId,
          }),
        ),
      ),
    ),
  );
}

const groupWriters: FamilyHandlers<
  ParsedChartGroup,
  GroupEmitContext,
  XmlElement
> = {
  "bar-column": emitColumn,
  "line-area": emitLineArea,
  "of-pie": emitOfPie,
  "pie-doughnut": emitPie,
  stock: emitStock,
  radar: emitRadar,
  bubble: emitBubble,
  scatter: emitScatter,
};
