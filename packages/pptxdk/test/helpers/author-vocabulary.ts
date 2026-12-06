import type {
  LayoutContentPlaceholderRole,
  MasterPlaceholderRole,
} from "@officedk/pptxdk";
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

/**
 * Roles a slide master may declare. Desktop Microsoft PowerPoint refuses to open
 * `slideMaster*.xml` parts containing any other `<p:ph type>` or an omitted `type`.
 */
const masterRoles: Readonly<Record<MasterPlaceholderRole, true>> = {
  title: true,
  body: true,
  dt: true,
  sldNum: true,
  ftr: true,
  hdr: true,
};

export const arrowTypes = Object.keys(arrowHeads) as readonly ArrowType[];
export const layoutPlaceholderRoles = Object.keys(
  layoutRoles,
) as readonly LayoutContentPlaceholderRole[];
export const masterPlaceholderRoles = Object.keys(
  masterRoles,
) as readonly MasterPlaceholderRole[];
