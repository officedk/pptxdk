import {
  box,
  cell,
  chart,
  darker,
  deck,
  defaultColorMap,
  defineTheme,
  group,
  isThemeFontSlot,
  lighter,
  row,
  paragraph,
  span,
  text,
  notes,
  step,
  shape,
  slide,
  table,
  themeFontSlots,
  type ChartFill,
  type ColorMapOverride,
  type FontReference,
  type HexColor,
  type NativeColorSlot,
  type SchemeColorName,
  type Theme,
  type ThemeColor,
  type ThemeFontSlot,
  type ThemeInput,
  type ThemeOverride,
} from "@officedk/pptxdk/vanilla";

const plotFill: ChartFill = {
  type: "linear-gradient",
  angle: 90,
  stops: [
    { position: 0, color: "bg1" },
    { position: 1, color: "accent2" },
  ],
};
const sharedPadding = [8, 12] as const;

const primarySlot: NativeColorSlot = "accent1";
const primaryHex: HexColor = "#1d4ed8";
const schemeText: SchemeColorName = "tx1";
const schemeBg: ThemeColor = "bg1";
const accentShadeLight: ThemeColor = lighter("accent2", 0.85);
const accentShadeDark: ThemeColor = darker("accent1", 0.25);

const consumerThemeInput: ThemeInput = {
  name: "Consumer",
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
};
const consumerTheme: Theme = defineTheme(consumerThemeInput);

const slideThemeOverride: ThemeOverride = {
  colors: { accent1: "#0f766e", accent2: "#abc" },
};
const slideColorMapOverride: ColorMapOverride = {
  ...defaultColorMap,
  tx1: primarySlot,
};

function verifyClosedThemeTypes(): void {
  const majorFontSlot: ThemeFontSlot = themeFontSlots[0];
  const minorFontRef: FontReference = isThemeFontSlot("minor")
    ? "minor"
    : "major";
  text("Heading", { style: { fontFamily: majorFontSlot } });
  cell("Body", { style: { fontFamily: minorFontRef } });
  // @ts-expect-error misspelled native theme color slot must fail type checking
  defineTheme({ colors: { followHlink: "#112233" } });
  // @ts-expect-error slot-to-slot alias in theme colors must fail type checking
  defineTheme({ colors: { dk1: "accent2" } });
  // @ts-expect-error ThemeShade in theme colors must fail type checking
  defineTheme({ colors: { accent1: lighter("accent2", 0.4) } });
  // @ts-expect-error misspelled theme font slot must fail type checking
  defineTheme({ fonts: { minro: "Aptos" } });
  slide({
    id: "bad-ovr",
    themeOverride: {
      colors: {
        // @ts-expect-error misspelled ThemeOverride color slot must fail type checking
        followHlink: "#112233",
      },
    },
  });
  // @ts-expect-error misspelled ThemeOverride font slot must fail type checking
  slide({ id: "bad-font-ovr", themeOverride: { fonts: { minro: "Aptos" } } });
  // @ts-expect-error CSS color keyword must fail type checking
  shape("x", { style: { color: "red" } });
  // @ts-expect-error custom color token name must fail type checking
  shape("x", { style: { color: "tileAccent" } });
  // @ts-expect-error misspelled scheme color name must fail type checking
  shape("x", { style: { color: "acent1" } });
  // @ts-expect-error custom background color token name must fail type checking
  shape("x", { style: { background: "tileAccent" } });
  // @ts-expect-error removed container theme prop on slide must fail type checking
  slide({ id: "s", theme: {} });
  // @ts-expect-error removed container theme prop on box must fail type checking
  box({ theme: {} });
  // @ts-expect-error removed container theme prop on group must fail type checking
  group({ theme: {} });
}
void verifyClosedThemeTypes;

function verifyNodePlacement(): void {
  const page = slide({ id: "page" });
  const grid = table({ columns: [80] });
  const cells = row().append(cell(paragraph("Title")));
  grid.append(cells);
  cells.moveTo(grid);
  page.append(grid, text(step().append(paragraph(span("Item")))));
  page.append(step().append(shape("Canvas")));
  page.append(step().append());
  text(step().append());
  text(step().append(paragraph()).append());
  page.append(step().append(shape()).append());
  // @ts-expect-error An empty append preserves a Step's established canvas placement.
  text(step().append(shape()).append());
  // @ts-expect-error A canvas Step cannot occupy the paragraph slot of Text.
  text(step().append(shape("Canvas")));
  // @ts-expect-error A Step containing Paragraphs cannot occupy a canvas slot.
  page.append(step().append(paragraph("Item")));
  // @ts-expect-error A Step has a single content slot at each placement.
  step().append(shape(), paragraph());
  step().append(paragraph("x")).moveTo(text(""));
  step().append(paragraph("x")).moveTo(shape());
  // @ts-expect-error A canvas Step cannot move into a rich text body.
  step().append(shape()).moveTo(text(""));
  const emptyCanvasStep = step();
  page.append(emptyCanvasStep);
  shape().moveTo(emptyCanvasStep);
  const emptyParagraphStep = step();
  text(emptyParagraphStep);
  paragraph("Item").moveTo(emptyParagraphStep);
  const canvasStep = step().append(shape());
  shape().moveTo(canvasStep);
  // @ts-expect-error A canvas Step cannot become a mixed paragraph and object container.
  paragraph().moveTo(canvasStep);
  // @ts-expect-error Further appends respect the original Step content.
  canvasStep.append(paragraph());
  // @ts-expect-error A Deck owns Slides, Sections, and SlideMasters.
  deck().append(cells);
  // @ts-expect-error A shape owns rich text.
  shape(grid);
  // @ts-expect-error A row belongs directly to a table.
  page.append(row());
  // @ts-expect-error A table owns rows.
  grid.append(cell());
  // @ts-expect-error A cell moves between rows.
  cell().moveTo(grid);
  // @ts-expect-error The insertion anchor under a Table is another Row.
  cells.moveTo(grid, cell());
  // @ts-expect-error A paragraph owns inline runs.
  paragraph([span("before"), row()]);
  // @ts-expect-error A cell accepts paragraphs and runs.
  cell().content(grid);
  // @ts-expect-error An inline span cannot contain a paragraph.
  span().append(paragraph());
  // @ts-expect-error Paragraph animation steps belong to Text or Shape.
  notes(step());
}
void verifyNodePlacement;

export default deck({
  width: 640,
  height: 360,
  theme: consumerTheme,
}).append(
  slide({
    id: "intro",
    themeOverride: slideThemeOverride,
    colorMapOverride: slideColorMapOverride,
  }).append(
    box({
      id: "container",
      style: {
        position: "absolute",
        left: 24,
        top: 24,
        width: 592,
        height: 312,
        display: "flex",
        flexDirection: "column",
        gap: 8,
        padding: sharedPadding,
        background: schemeBg,
      },
    }).append(
      shape("季度报告 · Quarterly report", {
        id: "title",
        style: {
          height: 36,
          color: schemeText,
          background: accentShadeLight,
          border: { color: "#1d4ed8cc", width: 1 },
        },
      }),
      table({
        id: "summary",
        columns: ["1fr", "1fr"],
        style: { width: "100%" },
      }).append(
        row().append(
          cell("Metric", {
            style: {
              padding: sharedPadding,
              color: "#123c",
            },
          }),
          cell("Value", {
            style: {
              padding: sharedPadding,
              color: schemeBg,
              background: accentShadeDark,
            },
          }),
        ),
      ),
      chart({
        id: "trend",
        groups: [
          {
            kind: "column",
            data: { kind: "shared-categories", categories: ["Q1", "Q2"] },
            series: [{ name: "Revenue", values: [120, 150], color: "accent2" }],
          },
        ],
        legend: {
          position: "bottom",
          entries: { 0: { style: { color: "accent1" } } },
        },
        plotArea: { fill: plotFill, border: "none" },
        style: { flex: 1, width: "100%", height: "100%" },
      }),
    ),
  ),
);

export const namedFace = deck().append(
  slide({ id: "named" }).append(
    text("Sample", { id: "label", style: { fontFamily: "Arial", width: 100 } }),
  ),
);
