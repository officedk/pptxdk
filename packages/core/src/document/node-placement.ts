import { audioPlacements } from "#/capabilities/audio/placement-declaration.ts";
import { boxPlacements } from "#/capabilities/box/placement-declaration.ts";
import { chartPlacements } from "#/capabilities/chart/placement-declaration.ts";
import { commentPlacements } from "#/capabilities/comment/placement-declaration.ts";
import { groupPlacements } from "#/capabilities/group/placement-declaration.ts";
import { imagePlacements } from "#/capabilities/image/placement-declaration.ts";
import { linePlacements } from "#/capabilities/line/placement-declaration.ts";
import { mastersPlacements } from "#/capabilities/masters/placement-declaration.ts";
import { motionPlacements } from "#/capabilities/motion/placement-declaration.ts";
import { notesPlacements } from "#/capabilities/notes/placement-declaration.ts";
import { placeholderPlacements } from "#/capabilities/placeholder/placement-declaration.ts";
import { shapePlacements } from "#/capabilities/shape/placement-declaration.ts";
import { tablePlacements } from "#/capabilities/table/placement-declaration.ts";
import { textPlacements } from "#/capabilities/text/placement-declaration.ts";
import { videoPlacements } from "#/capabilities/video/placement-declaration.ts";
import {
  createPlacementValidator,
  corePlacements,
  type placementCatalog,
} from "#/kernel/node-placement.ts";

const placements = {
  ...corePlacements,
  ...mastersPlacements,
  ...tablePlacements,
  ...textPlacements,
  ...shapePlacements,
  ...notesPlacements,
  ...commentPlacements,
  ...placeholderPlacements,
  ...boxPlacements,
  ...groupPlacements,
  ...motionPlacements,
  ...linePlacements,
  ...imagePlacements,
  ...chartPlacements,
  ...audioPlacements,
  ...videoPlacements,
};

export type OfficialNodeKind = keyof typeof placements;
declare global {
  interface PptxdkPlacementCatalogs {
    [placementCatalog]: typeof placements;
  }
}

export const nodePlacementError = createPlacementValidator(placements);
