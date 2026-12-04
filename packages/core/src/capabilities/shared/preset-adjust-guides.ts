import type { PresetGeometryName } from "#/kernel/capability.ts";

type AdjustmentGuide = readonly [name: string, formula: `val ${number}`];
type PresetAdjustGuideLists = Readonly<
  Partial<Record<PresetGeometryName, readonly AdjustmentGuide[]>>
>;

/** Ordered ECMA-376 DrawingML preset `av` lists, including fixed companion guides. */
const presetAdjustGuideLists = {
  triangle: [["adj", "val 50000"]],
  parallelogram: [["adj", "val 25000"]],
  trapezoid: [["adj", "val 25000"]],
  nonIsoscelesTrapezoid: [
    ["adj1", "val 25000"],
    ["adj2", "val 25000"],
  ],
  pentagon: [
    ["hf", "val 105146"],
    ["vf", "val 110557"],
  ],
  hexagon: [
    ["adj", "val 25000"],
    ["vf", "val 115470"],
  ],
  heptagon: [
    ["hf", "val 102572"],
    ["vf", "val 105210"],
  ],
  octagon: [["adj", "val 29289"]],
  decagon: [["vf", "val 105146"]],
  star4: [["adj", "val 12500"]],
  star5: [
    ["adj", "val 19098"],
    ["hf", "val 105146"],
    ["vf", "val 110557"],
  ],
  star6: [
    ["adj", "val 28868"],
    ["hf", "val 115470"],
  ],
  star7: [
    ["adj", "val 34601"],
    ["hf", "val 102572"],
    ["vf", "val 105210"],
  ],
  star8: [["adj", "val 37500"]],
  star10: [
    ["adj", "val 42533"],
    ["hf", "val 105146"],
  ],
  star12: [["adj", "val 37500"]],
  star16: [["adj", "val 37500"]],
  star24: [["adj", "val 37500"]],
  star32: [["adj", "val 37500"]],
  roundRect: [["adj", "val 16667"]],
  round1Rect: [["adj", "val 16667"]],
  round2SameRect: [
    ["adj1", "val 16667"],
    ["adj2", "val 0"],
  ],
  round2DiagRect: [
    ["adj1", "val 16667"],
    ["adj2", "val 0"],
  ],
  snipRoundRect: [
    ["adj1", "val 16667"],
    ["adj2", "val 16667"],
  ],
  snip1Rect: [["adj", "val 16667"]],
  snip2SameRect: [
    ["adj1", "val 16667"],
    ["adj2", "val 0"],
  ],
  snip2DiagRect: [
    ["adj1", "val 0"],
    ["adj2", "val 16667"],
  ],
  plaque: [["adj", "val 16667"]],
  teardrop: [["adj", "val 100000"]],
  homePlate: [["adj", "val 50000"]],
  chevron: [["adj", "val 50000"]],
  pie: [
    ["adj1", "val 0"],
    ["adj2", "val 16200000"],
  ],
  blockArc: [
    ["adj1", "val 10800000"],
    ["adj2", "val 0"],
    ["adj3", "val 25000"],
  ],
  donut: [["adj", "val 25000"]],
  noSmoking: [["adj", "val 18750"]],
  rightArrow: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
  ],
  leftArrow: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
  ],
  upArrow: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
  ],
  downArrow: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
  ],
  stripedRightArrow: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
  ],
  notchedRightArrow: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
  ],
  bentUpArrow: [
    ["adj1", "val 25000"],
    ["adj2", "val 25000"],
    ["adj3", "val 25000"],
  ],
  leftRightArrow: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
  ],
  upDownArrow: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
  ],
  leftUpArrow: [
    ["adj1", "val 25000"],
    ["adj2", "val 25000"],
    ["adj3", "val 25000"],
  ],
  leftRightUpArrow: [
    ["adj1", "val 25000"],
    ["adj2", "val 25000"],
    ["adj3", "val 25000"],
  ],
  quadArrow: [
    ["adj1", "val 22500"],
    ["adj2", "val 22500"],
    ["adj3", "val 22500"],
  ],
  leftArrowCallout: [
    ["adj1", "val 25000"],
    ["adj2", "val 25000"],
    ["adj3", "val 25000"],
    ["adj4", "val 64977"],
  ],
  rightArrowCallout: [
    ["adj1", "val 25000"],
    ["adj2", "val 25000"],
    ["adj3", "val 25000"],
    ["adj4", "val 64977"],
  ],
  upArrowCallout: [
    ["adj1", "val 25000"],
    ["adj2", "val 25000"],
    ["adj3", "val 25000"],
    ["adj4", "val 64977"],
  ],
  downArrowCallout: [
    ["adj1", "val 25000"],
    ["adj2", "val 25000"],
    ["adj3", "val 25000"],
    ["adj4", "val 64977"],
  ],
  leftRightArrowCallout: [
    ["adj1", "val 25000"],
    ["adj2", "val 25000"],
    ["adj3", "val 25000"],
    ["adj4", "val 48123"],
  ],
  upDownArrowCallout: [
    ["adj1", "val 25000"],
    ["adj2", "val 25000"],
    ["adj3", "val 25000"],
    ["adj4", "val 48123"],
  ],
  quadArrowCallout: [
    ["adj1", "val 18515"],
    ["adj2", "val 18515"],
    ["adj3", "val 18515"],
    ["adj4", "val 48123"],
  ],
  bentArrow: [
    ["adj1", "val 25000"],
    ["adj2", "val 25000"],
    ["adj3", "val 25000"],
    ["adj4", "val 43750"],
  ],
  uturnArrow: [
    ["adj1", "val 25000"],
    ["adj2", "val 25000"],
    ["adj3", "val 25000"],
    ["adj4", "val 43750"],
    ["adj5", "val 75000"],
  ],
  circularArrow: [
    ["adj1", "val 12500"],
    ["adj2", "val 1142319"],
    ["adj3", "val 20457681"],
    ["adj4", "val 10800000"],
    ["adj5", "val 12500"],
  ],
  leftCircularArrow: [
    ["adj1", "val 12500"],
    ["adj2", "val -1142319"],
    ["adj3", "val 1142319"],
    ["adj4", "val 10800000"],
    ["adj5", "val 12500"],
  ],
  leftRightCircularArrow: [
    ["adj1", "val 12500"],
    ["adj2", "val 1142319"],
    ["adj3", "val 20457681"],
    ["adj4", "val 11942319"],
    ["adj5", "val 12500"],
  ],
  curvedRightArrow: [
    ["adj1", "val 25000"],
    ["adj2", "val 50000"],
    ["adj3", "val 25000"],
  ],
  curvedLeftArrow: [
    ["adj1", "val 25000"],
    ["adj2", "val 50000"],
    ["adj3", "val 25000"],
  ],
  curvedUpArrow: [
    ["adj1", "val 25000"],
    ["adj2", "val 50000"],
    ["adj3", "val 25000"],
  ],
  curvedDownArrow: [
    ["adj1", "val 25000"],
    ["adj2", "val 50000"],
    ["adj3", "val 25000"],
  ],
  swooshArrow: [
    ["adj1", "val 25000"],
    ["adj2", "val 16667"],
  ],
  cube: [["adj", "val 25000"]],
  can: [["adj", "val 25000"]],
  sun: [["adj", "val 25000"]],
  moon: [["adj", "val 50000"]],
  smileyFace: [["adj", "val 4653"]],
  foldedCorner: [["adj", "val 16667"]],
  bevel: [["adj", "val 12500"]],
  frame: [["adj1", "val 12500"]],
  halfFrame: [
    ["adj1", "val 33333"],
    ["adj2", "val 33333"],
  ],
  corner: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
  ],
  diagStripe: [["adj", "val 50000"]],
  chord: [
    ["adj1", "val 2700000"],
    ["adj2", "val 16200000"],
  ],
  arc: [
    ["adj1", "val 16200000"],
    ["adj2", "val 0"],
  ],
  leftBracket: [["adj", "val 8333"]],
  rightBracket: [["adj", "val 8333"]],
  leftBrace: [
    ["adj1", "val 8333"],
    ["adj2", "val 50000"],
  ],
  rightBrace: [
    ["adj1", "val 8333"],
    ["adj2", "val 50000"],
  ],
  bracketPair: [["adj", "val 16667"]],
  bracePair: [["adj", "val 8333"]],
  bentConnector3: [["adj1", "val 50000"]],
  bentConnector4: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
  ],
  bentConnector5: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
    ["adj3", "val 50000"],
  ],
  curvedConnector3: [["adj1", "val 50000"]],
  curvedConnector4: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
  ],
  curvedConnector5: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
    ["adj3", "val 50000"],
  ],
  callout1: [
    ["adj1", "val 18750"],
    ["adj2", "val -8333"],
    ["adj3", "val 112500"],
    ["adj4", "val -38333"],
  ],
  callout2: [
    ["adj1", "val 18750"],
    ["adj2", "val -8333"],
    ["adj3", "val 18750"],
    ["adj4", "val -16667"],
    ["adj5", "val 112500"],
    ["adj6", "val -46667"],
  ],
  callout3: [
    ["adj1", "val 18750"],
    ["adj2", "val -8333"],
    ["adj3", "val 18750"],
    ["adj4", "val -16667"],
    ["adj5", "val 100000"],
    ["adj6", "val -16667"],
    ["adj7", "val 112963"],
    ["adj8", "val -8333"],
  ],
  accentCallout1: [
    ["adj1", "val 18750"],
    ["adj2", "val -8333"],
    ["adj3", "val 112500"],
    ["adj4", "val -38333"],
  ],
  accentCallout2: [
    ["adj1", "val 18750"],
    ["adj2", "val -8333"],
    ["adj3", "val 18750"],
    ["adj4", "val -16667"],
    ["adj5", "val 112500"],
    ["adj6", "val -46667"],
  ],
  accentCallout3: [
    ["adj1", "val 18750"],
    ["adj2", "val -8333"],
    ["adj3", "val 18750"],
    ["adj4", "val -16667"],
    ["adj5", "val 100000"],
    ["adj6", "val -16667"],
    ["adj7", "val 112963"],
    ["adj8", "val -8333"],
  ],
  borderCallout1: [
    ["adj1", "val 18750"],
    ["adj2", "val -8333"],
    ["adj3", "val 112500"],
    ["adj4", "val -38333"],
  ],
  borderCallout2: [
    ["adj1", "val 18750"],
    ["adj2", "val -8333"],
    ["adj3", "val 18750"],
    ["adj4", "val -16667"],
    ["adj5", "val 112500"],
    ["adj6", "val -46667"],
  ],
  borderCallout3: [
    ["adj1", "val 18750"],
    ["adj2", "val -8333"],
    ["adj3", "val 18750"],
    ["adj4", "val -16667"],
    ["adj5", "val 100000"],
    ["adj6", "val -16667"],
    ["adj7", "val 112963"],
    ["adj8", "val -8333"],
  ],
  accentBorderCallout1: [
    ["adj1", "val 18750"],
    ["adj2", "val -8333"],
    ["adj3", "val 112500"],
    ["adj4", "val -38333"],
  ],
  accentBorderCallout2: [
    ["adj1", "val 18750"],
    ["adj2", "val -8333"],
    ["adj3", "val 18750"],
    ["adj4", "val -16667"],
    ["adj5", "val 112500"],
    ["adj6", "val -46667"],
  ],
  accentBorderCallout3: [
    ["adj1", "val 18750"],
    ["adj2", "val -8333"],
    ["adj3", "val 18750"],
    ["adj4", "val -16667"],
    ["adj5", "val 100000"],
    ["adj6", "val -16667"],
    ["adj7", "val 112963"],
    ["adj8", "val -8333"],
  ],
  wedgeRectCallout: [
    ["adj1", "val -20833"],
    ["adj2", "val 62500"],
  ],
  wedgeRoundRectCallout: [
    ["adj1", "val -20833"],
    ["adj2", "val 62500"],
    ["adj3", "val 16667"],
  ],
  wedgeEllipseCallout: [
    ["adj1", "val -20833"],
    ["adj2", "val 62500"],
  ],
  cloudCallout: [
    ["adj1", "val -20833"],
    ["adj2", "val 62500"],
  ],
  ribbon: [
    ["adj1", "val 16667"],
    ["adj2", "val 50000"],
  ],
  ribbon2: [
    ["adj1", "val 16667"],
    ["adj2", "val 50000"],
  ],
  ellipseRibbon: [
    ["adj1", "val 25000"],
    ["adj2", "val 50000"],
    ["adj3", "val 12500"],
  ],
  ellipseRibbon2: [
    ["adj1", "val 25000"],
    ["adj2", "val 50000"],
    ["adj3", "val 12500"],
  ],
  leftRightRibbon: [
    ["adj1", "val 50000"],
    ["adj2", "val 50000"],
    ["adj3", "val 16667"],
  ],
  verticalScroll: [["adj", "val 12500"]],
  horizontalScroll: [["adj", "val 12500"]],
  wave: [
    ["adj1", "val 12500"],
    ["adj2", "val 0"],
  ],
  doubleWave: [
    ["adj1", "val 6250"],
    ["adj2", "val 0"],
  ],
  plus: [["adj", "val 25000"]],
  gear6: [
    ["adj1", "val 15000"],
    ["adj2", "val 3526"],
  ],
  gear9: [
    ["adj1", "val 10000"],
    ["adj2", "val 1763"],
  ],
  mathPlus: [["adj1", "val 23520"]],
  mathMinus: [["adj1", "val 23520"]],
  mathMultiply: [["adj1", "val 23520"]],
  mathDivide: [
    ["adj1", "val 23520"],
    ["adj2", "val 5880"],
    ["adj3", "val 11760"],
  ],
  mathEqual: [
    ["adj1", "val 23520"],
    ["adj2", "val 11760"],
  ],
  mathNotEqual: [
    ["adj1", "val 23520"],
    ["adj2", "val 6600000"],
    ["adj3", "val 11760"],
  ],
} as const satisfies PresetAdjustGuideLists;

type AdjustGuideLists = typeof presetAdjustGuideLists;
type AdjustableGuideKey<Name extends PresetGeometryName> = Extract<
  AdjustGuideLists[Extract<Name, keyof AdjustGuideLists>][number][0],
  "adj" | `adj${number}`
>;

/** The optional overrides available for a DrawingML preset's adjustment handles. */
export type PresetGeometryAdjust<Name extends PresetGeometryName> =
  PresetGeometryName extends Name
    ? Readonly<Record<string, number>>
    : [AdjustableGuideKey<Name>] extends [never]
      ? undefined
      : Readonly<Partial<Record<AdjustableGuideKey<Name>, number>>>;

const adjustGuideLists: PresetAdjustGuideLists = presetAdjustGuideLists;

export function presetAdjustGuides(
  name: PresetGeometryName,
): readonly AdjustmentGuide[] {
  return adjustGuideLists[name] ?? [];
}
