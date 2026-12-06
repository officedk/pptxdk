/**
 * Fixed-seed composite whole-deck generator.
 *
 * Uses only the 32-bit `mulberry32` PRNG so every seed produces the same authored document on
 * every machine. Each seed crosses master/layout inheritance, sections, flex/grid nesting, rich
 * text, tables, charts, connectors, motion scopes, notes and comments in one build.
 */
import {
  defineSlideLayout,
  fade,
  fadeOut,
  transitions,
  type CommonNode,
} from "@officedk/pptxdk";
import {
  box,
  chart,
  comment,
  createMotionScopeHandle,
  deck,
  line,
  motionScope,
  notes,
  paragraph,
  section,
  shape,
  slide,
  slideLayout,
  slideMaster,
  span,
  step,
  table,
  text,
  cell,
  row,
} from "@officedk/pptxdk/vanilla";

/** Deterministic 32-bit PRNG with no platform or locale dependence. */
export function mulberry32(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let value = state;
    value = Math.imul(value ^ (value >>> 15), value | 1);
    value ^= value + Math.imul(value ^ (value >>> 7), value | 61);
    return ((value ^ (value >>> 14)) >>> 0) / 4_294_967_296;
  };
}

const colors = ["#2563EB", "#059669", "#D97706", "#7C3AED", "#DC2626"] as const;
const accents = [
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
] as const;

function pick<Value>(rng: () => number, values: readonly Value[]): Value {
  return values[Math.floor(rng() * values.length)]!;
}

const contentLayout = defineSlideLayout({
  id: "composite-content",
  name: "Composite Content",
  type: "obj",
  preserve: true,
  placeholders: {
    content: {
      type: "obj",
      idx: 1,
      style: {
        position: "absolute",
        left: 64,
        top: 128,
        width: 512,
        height: 220,
      },
    },
  },
});

const titleLayout = defineSlideLayout({
  id: "composite-title",
  name: "Composite Title",
  type: "title",
  preserve: true,
});

function makeSlide(
  id: string,
  specs: {
    readonly layout: typeof contentLayout | typeof titleLayout | undefined;
    readonly background: string;
  },
  children: readonly CommonNode[],
): CommonNode {
  const node = slide({
    id,
    layout: specs.layout,
    background: specs.background as never,
  } as never);
  if (children.length > 0) node.append(...children);
  return node;
}

/**
 * Builds one deterministic composite deck. The returned document is safe to verify through the
 * same total-function oracle as every generated single-property case.
 */
export function buildCompositeDeck(seed: number): CommonNode {
  const rng = mulberry32(seed);
  const primary = pick(rng, colors);
  const secondary = pick(rng, colors);
  const accent = pick(rng, accents);
  const alignment = pick(rng, ["left", "center", "right"] as const);
  const transition = pick(rng, [
    transitions.fade({ duration: 400 }),
    transitions.strips({ direction: "leftUp", duration: 500 }),
    transitions.push({ from: "left", duration: 600 }),
  ]);

  const scope = createMotionScopeHandle();
  const motionShape = shape({
    id: `composite-hero-${seed}`,
    enter: fade({ duration: 250 }),
    exit: fadeOut({ duration: 200 }),
    geometry: pick(rng, ["rect", "roundRect", "ellipse"] as const),
    style: {
      position: "absolute",
      left: 40,
      top: 40,
      width: 220,
      height: 120,
      background: primary,
    },
  });

  const title = text(undefined, {
    id: `composite-title-text-${seed}`,
    style: {
      position: "absolute",
      left: 40,
      top: 24,
      width: 700,
      height: 64,
      fontSize: 32,
      fontWeight: "bold",
      color: "#0F172A",
      align: alignment,
    },
  }).append(
    paragraph(undefined, { id: `composite-title-p-${seed}` }).append(
      span(`Composite deck ${seed}`, { id: `composite-title-span-${seed}` }),
    ),
  );

  const flex = box({
    id: `composite-flex-${seed}`,
    style: {
      display: "flex",
      flexDirection: "row",
      alignItems: "center",
      justifyContent: "space-between",
      gap: 16,
      position: "absolute",
      left: 40,
      top: 180,
      width: 620,
      height: 180,
      padding: 12,
      background: "#EFF6FF",
    },
  }).append(
    shape({
      id: `composite-flex-a-${seed}`,
      style: { width: 120, height: 90, background: primary },
    }),
    shape({
      id: `composite-flex-b-${seed}`,
      style: { width: 120, height: 90, background: secondary },
    }),
    text(undefined, {
      id: `composite-flex-text-${seed}`,
      style: {
        width: 220,
        height: 120,
        color: "#0F172A",
        align: alignment,
        verticalAlign: "middle",
      },
    }).append(
      paragraph(undefined, { id: `composite-flex-p-${seed}` }).append(
        span("Flex text inside a generated deck", {
          id: `composite-flex-span-${seed}`,
        }),
      ),
    ),
  );

  const grid = box({
    id: `composite-grid-${seed}`,
    style: {
      display: "grid",
      gridTemplateColumns: "200px 200px",
      gridTemplateRows: "90px 90px",
      rowGap: 12,
      columnGap: 12,
      position: "absolute",
      left: 40,
      top: 180,
      width: 440,
      height: 210,
      background: "#F8FAFC",
    },
  }).append(
    shape({
      id: `composite-grid-a-${seed}`,
      style: { width: 120, height: 70, background: primary },
    }),
    shape({
      id: `composite-grid-b-${seed}`,
      style: { width: 120, height: 70, background: secondary },
    }),
    shape({
      id: `composite-grid-c-${seed}`,
      style: { width: 120, height: 70, background: accent },
    }),
  );

  const connector = line({
    id: `composite-line-${seed}`,
    from: { x: 40, y: 400 },
    to: { x: 560, y: 470 },
    routing: "elbow",
    stroke: { color: "#0F172A", width: 2, style: "dashed" },
  });

  const tableNode = table({
    id: `composite-table-${seed}`,
    columns: [160, 160, 120],
    style: {
      position: "absolute",
      left: 40,
      top: 180,
      width: 420,
      fontSize: 12,
    },
  }).append(
    row({ id: `composite-row-a-${seed}`, style: { height: 36 } }).append(
      cell("Metric", { id: `composite-cell-a-${seed}` }),
      cell("Value", { id: `composite-cell-b-${seed}` }),
      cell("Delta", { id: `composite-cell-c-${seed}` }),
    ),
    row({ id: `composite-row-b-${seed}`, style: { height: 36 } }).append(
      cell("Latency", { id: `composite-cell-d-${seed}` }),
      cell("42 ms", { id: `composite-cell-e-${seed}` }),
      cell("-8%", { id: `composite-cell-f-${seed}` }),
    ),
  );

  const chartNode = chart({
    id: `composite-chart-${seed}`,
    legend: { position: "right" },
    displayBlanksAs: "gap",
    style: {
      position: "absolute",
      left: 480,
      top: 180,
      width: 400,
      height: 240,
    },
    groups: [
      {
        kind: pick(rng, ["column", "bar"] as const),
        data: { kind: "shared-categories", categories: ["Q1", "Q2", "Q3"] },
        series: [{ name: "Revenue", values: [12, 18, 24] }],
      },
    ],
  });

  const pageOne = makeSlide(
    `composite-page-1-${seed}`,
    { layout: contentLayout, background: pick(rng, ["#F8FAFC", "#FFFFFF"]) },
    [title, flex, connector],
  );
  const pageTwo = makeSlide(
    `composite-page-2-${seed}`,
    { layout: contentLayout, background: pick(rng, ["#FFFFFF", "#F1F5F9"]) },
    [grid, tableNode],
  );
  const pageThree = makeSlide(
    `composite-page-3-${seed}`,
    { layout: contentLayout, background: "#F8FAFC" },
    [
      chartNode,
      step({ n: 1 }).append(motionScope(scope).append(motionShape)),
      notes("Composite speaker notes", { id: `composite-notes-${seed}` }),
      comment(
        { author: "Generative Verifier", initials: "GV" },
        `Composite seed ${seed}`,
      ),
    ],
  );
  pageThree.set({ transition });

  const master = slideMaster({
    id: `composite-master-${seed}`,
    name: `Composite Master ${seed}`,
    preserve: true,
    style: { align: alignment, fontStyle: "normal" },
  }).append(slideLayout(titleLayout), slideLayout(contentLayout));

  return deck({
    width: 1280,
    height: 720,
    title: `Composite ${seed}`,
    notesHeaderFooter: { pageNumber: true, footer: "Generative verification" },
  }).append(
    master,
    section({ name: `Seed ${seed}` }).append(pageOne, pageTwo, pageThree),
  );
}
