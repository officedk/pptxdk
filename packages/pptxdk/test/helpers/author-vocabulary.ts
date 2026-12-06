import type { LayoutContentPlaceholderRole } from "@officedk/pptxdk";
import type { ArrowType } from "@officedk/pptxdk/vanilla";

/** Complete arrowhead catalog checked against the published `ArrowType` union at typecheck time. */
const arrowHeads: Readonly<Record<ArrowType, true>> = {
  none: true,
  triangle: true,
  stealth: true,
  arrow: true,
  diamond: true,
  oval: true,
};

/**
 * Roles a slide layout may declare. `hdr` is excluded here because it is only legal on
 * `SlideMaster.placeholders` (notes and handout masters), not on slide layouts.
 */
const layoutRoles: Readonly<Record<LayoutContentPlaceholderRole, true>> = {
  title: true,
  ctrTitle: true,
  subTitle: true,
  body: true,
  dt: true,
  ftr: true,
  pic: true,
  clipArt: true,
  tbl: true,
  chart: true,
  content: true,
  obj: true,
  sldNum: true,
  dgm: true,
  media: true,
};

export const arrowTypes = Object.keys(arrowHeads) as readonly ArrowType[];
export const layoutPlaceholderRoles = Object.keys(
  layoutRoles,
) as readonly LayoutContentPlaceholderRole[];
