import { readFileSync } from "node:fs";

import {
  Box,
  Cell,
  Chart,
  Deck,
  Group,
  Image,
  Mount,
  Placeholder,
  Row,
  Shape,
  Slide,
  SlideLayout,
  SlideMaster,
  Table,
  Text,
  Video,
  darker,
  defaultColorMap,
  defineSlideLayout,
  defineTheme,
  expandFragment,
  font,
  fromVanilla,
  lighter,
  type ChartProps,
  type ColorMapOverride,
  type CommonContainer,
  type CommonNode,
  type ExpandFragmentOptions,
  type FontReference,
  type HexColor,
  type MountProps,
  type NativeColorSlot,
  type SchemeColorName,
  type Theme,
  type ThemeColor,
  type ThemeFontSlot,
  type ThemeInput,
  type ThemeOverride,
  type VanillaSlotResult,
} from "@officedk/pptxdk/react";
import { box, chart, placeholder, shape, text } from "@officedk/pptxdk/vanilla";
import type { ReactElement } from "react";

const sharedPadding = [8, 12] as const;

const consumerLayout = defineSlideLayout({
  id: "consumer-layout",
  name: "Consumer Layout",
  type: "obj",
  placeholders: {
    title: {
      type: "title",
      style: {
        position: "absolute",
        left: 24,
        top: 16,
        width: 592,
        height: 32,
        fontSize: 18,
        fontWeight: 400,
      },
    },
    body: {
      type: "body",
      idx: 1,
      style: {
        position: "absolute",
        left: 24,
        top: 56,
        width: 592,
        height: 260,
        fontSize: 13,
      },
    },
  },
});

function createClosedBadge(props: {
  readonly id: string;
  readonly label: string;
}): CommonNode {
  return shape(props.label, {
    id: props.id,
    style: { height: 28, fontSize: 12 },
  });
}

function createCardShell(props: {
  readonly id: string;
  readonly title: string;
}): VanillaSlotResult<CommonContainer> {
  const slot = box({
    id: `${props.id}-slot`,
    style: { display: "flex", flexDirection: "column", gap: 6 },
  });
  const node = box({
    id: props.id,
    style: {
      display: "flex",
      flexDirection: "column",
      gap: 6,
      padding: sharedPadding,
    },
  }).append(
    shape(props.title, {
      id: `${props.id}-header`,
      style: { height: 24, fontSize: 12 },
    }),
    slot,
  );
  return { node, slot };
}

const ClosedBadge = fromVanilla(createClosedBadge);
const CardShell = fromVanilla(createCardShell);
const OptionalNote = fromVanilla(
  (props?: { readonly tone?: "warm" | "cool" }) =>
    shape(props?.tone ?? "neutral", {
      style: { height: 22, fontSize: 11 },
    }),
);
const DefaultNote = fromVanilla(
  (props: { readonly tone?: "warm" | "cool" } = {}) =>
    shape(props.tone ?? "default", {
      style: { height: 22, fontSize: 11 },
    }),
);

// Statically verify that closed fromVanilla components and closed OOXML theme contracts reject invalid usage.
const rejectClosedChildren = () => (
  <>
    <ClosedBadge id="invalid-closed" label="Disallowed">
      {/* @ts-expect-error closed fromVanilla component must reject JSX children */}
      <Text>disallowed</Text>
    </ClosedBadge>
    {/* @ts-expect-error optional-prop fromVanilla component must reject invalid prop type */}
    <OptionalNote tone={123} />
    {/* @ts-expect-error default-prop fromVanilla component must reject invalid prop type */}
    <DefaultNote tone={123} />
  </>
);
void rejectClosedChildren;

const emptyOnlyLayout = defineSlideLayout({
  placeholders: { diagram: { type: "dgm" }, media: { type: "media" } },
});
const verifyUnpopulatedSlots = () => (
  <>
    <Slide
      id="typed-empty-slots"
      layout={emptyOnlyLayout}
      placeholders={{ diagram: Placeholder({}), media: placeholder() }}
    />
    <Slide id="empty-placeholder-children" layout={emptyOnlyLayout}>
      <Placeholder placeholder="diagram" />
      <Placeholder placeholder="media" />
    </Slide>
    <Slide
      id="video-slot"
      layout={emptyOnlyLayout}
      placeholders={{ media: <Video src={new Uint8Array()} /> }}
    />
    <Slide
      id="invalid-media"
      layout={emptyOnlyLayout}
      // @ts-expect-error A branded Image element cannot fill a media slot
      placeholders={{ media: Image({ src: new Uint8Array() }) }}
    />
    <Slide
      id="invalid-diagram"
      layout={emptyOnlyLayout}
      // @ts-expect-error JSX div cannot fill the unpopulated diagram slot
      placeholders={{ diagram: <div /> }}
    />
  </>
);
void verifyUnpopulatedSlots;

function verifyClosedThemeTypes(): ReactElement {
  // @ts-expect-error misspelled native theme color slot must fail type checking
  defineTheme({ colors: { followHlink: "#112233" } });
  // @ts-expect-error slot-to-slot alias in theme colors must fail type checking
  defineTheme({ colors: { dk1: "accent2" } });
  // @ts-expect-error ThemeShade in theme colors must fail type checking
  defineTheme({ colors: { accent1: lighter("accent2", 0.4) } });
  // @ts-expect-error misspelled theme font slot must fail type checking
  defineTheme({ fonts: { minro: "Aptos" } });
  return (
    <>
      <Slide
        id="bad-ovr"
        themeOverride={{
          colors: {
            // @ts-expect-error misspelled ThemeOverride color slot must fail type checking
            followHlink: "#112233",
          },
        }}
      />
      <Slide
        id="bad-font-ovr"
        themeOverride={{
          fonts: {
            // @ts-expect-error misspelled ThemeOverride font slot must fail type checking
            minro: "Aptos",
          },
        }}
      />
      {/* @ts-expect-error CSS color keyword must fail type checking */}
      <Text style={{ color: "red" }}>x</Text>
      {/* @ts-expect-error custom color token name must fail type checking */}
      <Text style={{ color: "tileAccent" }}>x</Text>
      {/* @ts-expect-error misspelled scheme color name must fail type checking */}
      <Text style={{ color: "acent1" }}>x</Text>
      {/* @ts-expect-error custom background color token name must fail type checking */}
      <Shape style={{ background: "tileAccent" }} />
      {/* @ts-expect-error removed container theme prop on Slide must fail type checking */}
      <Slide id="s" theme={{}} />
      {/* @ts-expect-error removed container theme prop on Box must fail type checking */}
      <Box theme={{}} />
      {/* @ts-expect-error removed container theme prop on Group must fail type checking */}
      <Group theme={{}} />
    </>
  );
}
void verifyClosedThemeTypes;

export async function expandConsumerFragment(
  options?: ExpandFragmentOptions,
): Promise<readonly CommonNode[]> {
  return expandFragment(
    <>
      <Text id="fragment-item-1" style={{ fontSize: 12, fontWeight: 350 }}>
        Fragment item 1
      </Text>
      <Text id="fragment-item-2" style={{ fontSize: 12, fontWeight: 450 }}>
        Fragment item 2
      </Text>
    </>,
    options,
  );
}

export function ReactConsumerDeck(): ReactElement {
  const jostFamily = font("Jost*", [
    { data: readFileSync(new URL("./Jost.ttf", import.meta.url)) },
  ]);
  const primarySlot: NativeColorSlot = "accent1";
  const primaryHex: HexColor = "#1d4ed8";
  const schemeText: SchemeColorName = "tx1";
  const schemeBg: ThemeColor = "bg1";
  const shadeLight: ThemeColor = lighter("accent2", 0.85);
  const shadeDark: ThemeColor = darker("accent1", 0.25);
  const majorSlot: ThemeFontSlot = "major";
  const minorFontRef: FontReference = "minor";

  const consumerThemeInput: ThemeInput = {
    name: "React Consumer",
    colors: {
      dk1: "#111827",
      lt1: "#fff",
      dk2: "#1e293b",
      lt2: "#f8fafc",
      accent1: primaryHex,
      accent2: "#abc",
      accent3: "#0f766e",
      accent4: "#b45309",
      accent5: "#7c3aed",
      accent6: "#be123c",
      hlink: "#2563eb",
      folHlink: "#6d28d9",
    },
    fonts: { major: jostFamily, minor: jostFamily },
  };
  const consumerTheme: Theme = defineTheme(consumerThemeInput);
  const slideThemeOverride: ThemeOverride = {
    colors: { accent1: "#0f766e", accent2: "#abc" },
    fonts: { major: jostFamily, minor: jostFamily },
  };
  const slideColorMapOverride: ColorMapOverride = {
    ...defaultColorMap,
    tx1: primarySlot,
  };

  const adoptedClosed = shape("Adopted closed node", {
    id: "adopted-closed",
    style: {
      height: 24,
      fontSize: 12,
      fontFamily: minorFontRef,
      color: "#123c",
    },
  });
  const adoptedSlot = box({
    id: "adopted-slot-inner",
    style: { display: "flex", flexDirection: "column", gap: 4 },
  });
  const adoptedContainer = box({
    id: "adopted-container",
    style: { display: "flex", flexDirection: "column", gap: 4 },
  }).append(adoptedSlot);
  const closedMountProps: MountProps = { node: adoptedClosed };
  const slottedMountProps: MountProps = {
    node: adoptedContainer,
    slot: adoptedSlot,
  };
  const placeholderBody = text("Imperative placeholder body", {
    id: "placeholder-body",
    style: { fontSize: 13, fontFamily: minorFontRef, color: schemeText },
  });

  return (
    <Deck width={640} height={360} theme={consumerTheme}>
      <SlideMaster id="consumer-master" name="Consumer Master">
        <SlideLayout layout={consumerLayout} />
      </SlideMaster>

      <Slide
        id="react-consumer"
        themeOverride={slideThemeOverride}
        colorMapOverride={slideColorMapOverride}
      >
        <Box
          id="react-container"
          style={{
            position: "absolute",
            left: 24,
            top: 24,
            width: 592,
            height: 312,
            display: "flex",
            flexDirection: "column",
            gap: 6,
            padding: sharedPadding,
            background: schemeBg,
          }}
        >
          <ClosedBadge id="bridged-badge" label="Bridged closed badge" />
          <Box style={{ display: "flex", flexDirection: "row", gap: 6 }}>
            <OptionalNote />
            <DefaultNote tone="warm" />
            <Shape
              id="closed-theme-chip"
              style={{
                height: 22,
                fontSize: 11,
                fontFamily: majorSlot,
                color: schemeText,
                background: shadeLight,
                border: { color: "#1d4ed8cc", width: 1 },
              }}
            >
              Closed theme chip
            </Shape>
          </Box>
          <CardShell id="bridged-shell" title="Bridged slotted shell">
            <Table id="react-summary" columns={["1fr", "1fr"]}>
              <Row>
                <Cell style={{ padding: sharedPadding, color: schemeText }}>
                  Metric
                </Cell>
                <Cell
                  style={{
                    padding: sharedPadding,
                    color: schemeBg,
                    background: shadeDark,
                  }}
                >
                  Value
                </Cell>
              </Row>
            </Table>
            <Chart
              id="react-trend"
              groups={[
                {
                  kind: "column",
                  data: {
                    kind: "shared-categories",
                    categories: ["Apr", "May"],
                  },
                  series: [
                    { name: "Revenue", values: [120, 150], color: "accent2" },
                  ],
                },
              ]}
              style={{ width: "100%", height: 80 }}
            />
          </CardShell>
          <Mount {...closedMountProps} />
          <Mount {...slottedMountProps}>
            <Text
              id="slotted-child"
              style={{ fontSize: 11, fontFamily: minorFontRef }}
            >
              Mounted slot child
            </Text>
          </Mount>
        </Box>
      </Slide>

      <Slide
        id="placeholder-adoption"
        layout={consumerLayout}
        placeholders={{
          title: "Placeholder Slide",
          body: placeholderBody,
        }}
      />
    </Deck>
  );
}

// Either slot receives the same component output after React has expanded the fragment.
export function ComposedTable({
  misplaced = false,
}: {
  readonly misplaced?: boolean;
}) {
  const TableRow = () => (
    <>
      <Row id="totals">
        <Cell>42</Cell>
      </Row>
    </>
  );
  const Summary = () => (
    <Table id="summary-table" columns={[80]}>
      <TableRow />
    </Table>
  );
  // A local component can share a name with an SDK import.
  const Page = ({ Row }: { Row: typeof Summary }) => (
    <Slide id="sales">
      <Row />
    </Slide>
  );
  return (
    <Deck>
      <Page Row={misplaced ? TableRow : Summary} />
    </Deck>
  );
}

export const MisplacedTableRow = () => <ComposedTable misplaced />;

// Type-check both installed authoring entries with the same named axes.
function checkChartAxes(forwarded: ChartProps) {
  chart(forwarded);
  <Chart {...forwarded} />;
  const axes = {
    period: { kind: "category" },
    amount: { kind: "value" },
  } as const;
  const line = {
    kind: "line",
    data: { kind: "shared-categories", categories: ["Q1"] },
    series: [{ name: "Sales", values: [2] }],
    axes: { category: "period", value: "amount" },
  } as const;
  chart({ axes, groups: [line] });
  const calendarAxes = {
    period: { kind: "date" },
    amount: { kind: "value" },
  } as const;
  const prices = {
    kind: "stock",
    data: line.data,
    axes: line.axes,
    high: { name: "High", values: [8] },
    low: { name: "Low", values: [3] },
    close: { name: "Close", values: [5] },
  } as const;
  const candle = {
    ...prices,
    open: { name: "Open", values: [4] },
    upDownBars: true,
    data: { kind: "date-categories", dates: ["2024-02-29"] },
  } as const;
  chart({ axes, groups: [prices], dataTable: true });
  <Chart axes={calendarAxes} groups={[candle]} dataTable />;
  // @ts-expect-error Up/down bars require the open price slot.
  chart({ axes, groups: [{ ...prices, upDownBars: true }] });
  // @ts-expect-error Category strings cannot bind to a stock date axis.
  <Chart axes={calendarAxes} groups={[prices]} />;
  // @ts-expect-error An unbound stock group needs ordinary categories.
  chart({ groups: [{ ...candle, axes: undefined }] });
  const dated = {
    ...line,
    data: { kind: "date-categories", dates: ["2024-02-29"] },
  } as const;
  chart({ axes: calendarAxes, groups: [dated] });
  <Chart axes={calendarAxes} groups={[dated]} />;
  // @ts-expect-error Dates require a named date domain.
  chart({ axes, groups: [dated] });
  // @ts-expect-error Plain category names cannot bind to a date axis.
  <Chart axes={calendarAxes} groups={[line]} />;
  const defaultDate = {
    kind: "line",
    data: dated.data,
    series: line.series,
  } as const;
  // @ts-expect-error Default category axes only accept ordinary category labels.
  chart({ groups: [defaultDate] });
  const dynamicDates: (typeof defaultDate)[] = [defaultDate];
  // @ts-expect-error Dynamically sized date groups also need explicit date axes.
  chart({ groups: dynamicDates });
  const defaultDates = {
    axes: { category: { kind: "date" }, value: { kind: "value" } },
    groups: [defaultDate],
  } as const;
  // @ts-expect-error Dates require explicit references even with conventionally named axes.
  <Chart {...defaultDates} />;
  const invalidIso = {
    ...dated,
    data: { kind: "date-categories", dates: ["March"] },
  } as const;
  // @ts-expect-error Date strings use an ISO calendar date template.
  chart({ axes: calendarAxes, groups: [invalidIso] });
  const pie = { ...line, kind: "pie" } as const;
  const doughnut = { ...line, kind: "doughnut" } as const;
  // @ts-expect-error A circular group cannot carry axis references.
  chart({ groups: [pie] });
  // @ts-expect-error A circular group cannot carry axis references.
  <Chart groups={[doughnut]} />;
  const category = {
    kind: "column",
    data: line.data,
    series: line.series,
  } as const;
  chart({ groups: [category, { ...category, kind: "area" }], dataTable: true });
  <Chart
    axes={calendarAxes}
    groups={[dated]}
    dataTable={{ showKeys: false }}
  />;
  const horizontal = { ...category, kind: "bar" } as const;
  // @ts-expect-error Every group must have a vertical category domain.
  chart({ groups: [category, horizontal], dataTable: true });
  const circular = {
    kind: "pie",
    data: category.data,
    series: category.series,
  } as const;
  // @ts-expect-error A pie has no rectangular table domain.
  <Chart groups={[circular]} dataTable />;
  const defaultAxes = { category: axes.period, value: axes.amount };
  chart({ axes: defaultAxes, groups: [category] });
  <Chart axes={defaultAxes} groups={[category]} />;
  // @ts-expect-error A group must reference non-default axis names explicitly.
  chart({ axes, groups: [category] });
  // @ts-expect-error A group must reference non-default axis names explicitly.
  <Chart axes={axes} groups={[category]} />;
  const scatter = {
    kind: "scatter",
    data: { kind: "xy" },
    series: [{ name: "Samples", x: [1], y: [2] }],
  } as const;
  const stacked = {
    ...category,
    stacking: "stacked",
    seriesLines: true,
  } as const;
  chart({ groups: [stacked] });
  const clustered = { ...category, seriesLines: true } as const;
  // @ts-expect-error Only stacked bars have series connectors.
  <Chart groups={[clustered]} />;
  const area = { ...line, kind: "area", upDownBars: true } as const;
  // @ts-expect-error Areas have drop lines only.
  chart({ axes, groups: [area] });
  const invalidConnector = { ...scatter, dropLines: true } as const;
  // @ts-expect-error Drop lines require a category series.
  chart({ groups: [invalidConnector] });
  const valueAxes = { depth: axes.amount, height: axes.amount };
  const bubble = {
    ...scatter,
    kind: "bubble",
    series: [{ ...scatter.series[0], size: [3] }],
  } as const;
  <Chart groups={[bubble, scatter]} />;
  chart({
    axes: valueAxes,
    groups: [{ ...bubble, axes: { x: "depth", y: "height" } }],
  });
  const wrongBubbleAxes = {
    ...bubble,
    axes: { x: "period", y: "amount" },
  } as const;
  // @ts-expect-error Bubble sizes use two distinct numeric axes.
  <Chart axes={axes} groups={[wrongBubbleAxes]} />;
  // @ts-expect-error A bubble group cannot span blank observations on its own.
  chart({ groups: [bubble], displayBlanksAs: "span" });
  // @ts-expect-error Native data tables require a vertical category chart.
  <Chart groups={[bubble]} dataTable />;
  const markerBubble = {
    ...bubble,
    series: [{ ...bubble.series[0], marker: true }],
  } as const;
  // @ts-expect-error A bubble has a size channel instead of a scatter marker.
  chart({ groups: [markerBubble] });
  const smoothBubble = {
    ...bubble,
    series: [{ ...bubble.series[0], smooth: true }],
  } as const;
  // @ts-expect-error Bubble series cannot smooth a connecting line.
  <Chart groups={[smoothBubble]} />;
  const explodedBubble = {
    ...bubble,
    series: [{ ...bubble.series[0], points: { 0: { explosion: 10 } } }],
  } as const;
  // @ts-expect-error A bubble point cannot explode from a pie center.
  chart({ groups: [explodedBubble] });
  chart({
    axes: valueAxes,
    groups: [{ ...scatter, axes: { x: "depth", y: "height" } }],
  });
  <Chart axes={{ x: axes.amount, y: axes.amount }} groups={[scatter]} />;
  // @ts-expect-error Points require distinct horizontal and vertical value axes.
  chart({
    axes: valueAxes,
    groups: [{ ...scatter, axes: { x: "depth", y: "depth" } }],
  });
  const sameAxis = { ...scatter, axes: { x: "depth", y: "depth" } } as const;
  // @ts-expect-error Points require distinct horizontal and vertical value axes.
  <Chart axes={valueAxes} groups={[sameAxis]} />;
  const wrongRole = {
    ...line,
    axes: { category: "amount", value: "amount" },
  } as const;
  // @ts-expect-error A value axis cannot be the category domain.
  chart({ axes, groups: [wrongRole] });
  const missing = {
    axes,
    groups: [{ ...line, axes: { category: "unknown", value: "amount" } }],
  } as const;
  const impossibleCrossing = {
    axes: { ...axes, amount: { kind: "value", crosses: "min", crossesAt: 2 } },
    groups: [line],
  } as const;
  // @ts-expect-error An axis chooses either a boundary or a numeric crossing.
  <Chart {...impossibleCrossing} />;
  const markerOnly = {
    groups: [
      {
        kind: "scatter",
        data: { kind: "xy" },
        series: [{ name: "Visits", x: [1], y: [4], line: { width: 1 } }],
      },
    ],
  } as const;
  // @ts-expect-error Markers-only scatter series have no connecting line to style.
  <Chart {...markerOnly} />;
  // @ts-expect-error A JSX spread must reference a declared category axis.
  return <Chart {...missing} />;
}
void checkChartAxes;

function checkRadarDeclarations() {
  const data = {
    kind: "shared-categories",
    categories: ["A", "B", "C"],
  } as const;
  const series = [{ name: "Basis", values: [1, 2, 3] }] as const;
  const radar = { kind: "radar", data, series } as const;
  const filled = { ...radar, filled: true } as const;
  const axes = {
    angle: { kind: "category" },
    radius: { kind: "value" },
  } as const;
  const bound = {
    ...radar,
    axes: { category: "angle", value: "radius" },
  } as const;
  chart({ axes, groups: [bound] });
  <Chart groups={[filled, { ...radar, markers: true }]} />;
  // @ts-expect-error Polar and Cartesian groups cannot share a chart.
  chart({ groups: [radar, { ...radar, kind: "line" }] });
  // @ts-expect-error Polar and axisless groups cannot share a chart.
  <Chart groups={[radar, { ...radar, kind: "pie" }]} />;
  const possiblyEmpty: readonly (typeof radar)[] = [radar];
  // @ts-expect-error A polar plot requires at least one radar group.
  chart({ groups: possiblyEmpty });
  // @ts-expect-error Filled radar has no marker channel.
  chart({ groups: [{ ...filled, markers: false }] });
  // @ts-expect-error Filled series cannot override a marker.
  <Chart groups={[{ ...filled, series: [{ ...series[0], marker: false }] }]} />;
  const markedPoint = {
    groups: [
      {
        ...filled,
        series: [{ ...series[0], points: { 1: { marker: true } } }],
      },
    ],
  } as const;
  // @ts-expect-error Filled points cannot override a marker.
  chart(markedPoint);
  // @ts-expect-error Radar series cannot be smoothed.
  chart({ groups: [{ ...radar, series: [{ ...series[0], smooth: true }] }] });
  // @ts-expect-error Radar series cannot carry trendlines.
  <Chart groups={[{ ...radar, series: [{ ...series[0], trendlines: [] }] }]} />;
  const errorBars = {
    groups: [
      {
        ...radar,
        series: [{ ...series[0], errorBars: { type: "standardError" } }],
      },
    ],
  } as const;
  // @ts-expect-error Radar series cannot carry error bars.
  chart(errorBars);
  const misplaced = {
    axes: { ...axes, angle: { kind: "category", position: "top" } },
    groups: [bound],
  } as const;
  // @ts-expect-error Angular categories have no rectangular position.
  chart(misplaced);
  const radialCrossing = {
    axes: { ...axes, radius: { kind: "value", crossBetween: "between" } },
    groups: [bound],
  } as const;
  // @ts-expect-error Radial axes have no crossing category.
  <Chart {...radialCrossing} />;
  // @ts-expect-error Polar axes cannot cross at rectangular edges.
  chart({
    axes: { ...axes, radius: { kind: "value", crosses: "max" } },
    groups: [bound],
  });
  // @ts-expect-error Polar axes cannot declare a numeric rectangular crossing.
  chart({
    axes: { ...axes, radius: { kind: "value", crossesAt: 3 } },
    groups: [bound],
  });
  const reversedRoles = {
    axes: axes,
    groups: [{ ...bound, axes: { category: "radius", value: "angle" } }],
  } as const;
  // @ts-expect-error Group references must resolve to a named angular category and radius.
  <Chart {...reversedRoles} />;
  // @ts-expect-error Radar cannot span missing observations.
  <Chart groups={[radar]} displayBlanksAs="span" />;
  // @ts-expect-error Native data tables require a compatible Cartesian plot.
  chart({ groups: [radar], dataTable: true });
}
void checkRadarDeclarations;

function checkOfPieDeclarations() {
  const data = {
    kind: "shared-categories",
    categories: ["East", "West"],
  } as const;
  const series = [{ name: "Share", values: [2, 1] }] as const;
  const group = { kind: "pieOfPie", data, series } as const;
  chart({ groups: [group] });
  <Chart
    groups={[
      {
        ...group,
        kind: "barOfPie",
        split: { kind: "custom", indices: [1] },
        seriesLines: true,
      },
    ]}
  />;
  // @ts-expect-error A composite pie owns one axisless group.
  chart({ groups: [group, group] });
  // @ts-expect-error An axisless chart cannot declare axes.
  <Chart
    groups={[group]}
    axes={{ category: { kind: "category" }, value: { kind: "value" } }}
  />;
  // @ts-expect-error An axisless chart has no data table.
  chart({ groups: [group], dataTable: true });
  // @ts-expect-error A pie cannot connect gaps.
  <Chart groups={[group]} displayBlanksAs="span" />;
  // @ts-expect-error The secondary plot uses the original series.
  chart({ groups: [{ ...group, series: [series[0], series[0]] }] });
  const marked = {
    ...group,
    series: [{ ...series[0], points: { 0: { marker: true } } }],
  } as const;
  // @ts-expect-error Composite pies have no point markers.
  chart({ groups: [marked] });
  // @ts-expect-error Composite pies have no smoothed segments.
  <Chart groups={[{ ...group, series: [{ ...series[0], smooth: true }] }]} />;
  // @ts-expect-error Composite pies have no trendlines.
  chart({ groups: [{ ...group, series: [{ ...series[0], trendlines: [] }] }] });
  const errors = {
    ...group,
    series: [{ ...series[0], errorBars: { type: "standardError" } }],
  } as const;
  // @ts-expect-error Composite pies have no error bars.
  <Chart groups={[errors]} />;
}
void checkOfPieDeclarations;
