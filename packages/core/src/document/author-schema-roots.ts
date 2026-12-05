import type { z } from "zod";

import { boxDeclarationPropsSchema } from "#/capabilities/box/box-declaration.ts";
import {
  chartGroupAuthorSchemas,
  chartPropsSchema,
} from "#/capabilities/chart/chart-schemas.ts";
import { commentDeclarationPropsSchema } from "#/capabilities/comment/comment-declaration.ts";
import { printHeaderFooterSchema } from "#/capabilities/footer-placeholder/print-header-footer-schema.ts";
import { groupDeclarationPropsSchema } from "#/capabilities/group/group-declaration.ts";
import { lineDeclarationPropsSchema } from "#/capabilities/line/line-declaration.ts";
import { notesDeclarationPropsSchema } from "#/capabilities/notes/notes-schemas.ts";
import { placeholderDeclarationPropsSchema } from "#/capabilities/placeholder/placeholder-schemas.ts";
import { imageDeclarationPropsSchema } from "#/capabilities/shared/image-schemas.ts";
import {
  audioDeclarationPropsSchema,
  videoDeclarationPropsSchema,
} from "#/capabilities/shared/media-schemas.ts";
import {
  motionPropsSchema,
  motionScopeAuthorPropsSchema,
  motionStepAuthorPropsSchema,
  ownerMotionSchema,
} from "#/capabilities/shared/motion-schemas.ts";
import { shapeDeclarationPropsSchema } from "#/capabilities/shared/shape-declaration.ts";
import {
  dateTimeAuthorPropsSchema,
  paragraphAuthorPropsSchema,
  spanAuthorPropsSchema,
  textAuthorPropsSchema,
} from "#/capabilities/shared/text-schemas.ts";
import {
  cellDeclarationPropsSchema,
  rowDeclarationPropsSchema,
  tableDeclarationPropsSchema,
} from "#/capabilities/table/table-schemas.ts";
import { transitionSchema } from "#/capabilities/transition/transition-api.ts";
import { officialCapabilityNames } from "#/document/stages.ts";
import {
  deckCorePropsObjectSchema,
  slideBackgroundSchema,
  slideCorePropsObjectSchema,
  slideDateTimeValueSchema,
  slideFooterValueSchema,
  slideNumberValueSchema,
} from "#/kernel/author-schemas.ts";
import {
  footerPlaceholdersSchema,
  slideLayoutTypeSchema,
  slideMasterCoreDataPropsObjectSchema,
} from "#/kernel/masters.ts";
import { placeholderMapSchema } from "#/kernel/placeholders.ts";
import {
  colorMapOverrideSchema,
  colorMapSchema,
  themeOverrideSchema,
} from "#/kernel/theme.ts";

/** Official capability name whose scenarios must exercise this schema root. */
export type OfficialCapabilityName = (typeof officialCapabilityNames)[number];

/**
 * Author schema root exposed to the schema value coverage check.
 *
 * A root schema is enumerated from `path` inside the author declaration properties. The path is
 * written without a declaration kind so the same shared style vocabulary is compared once across
 * every declaration that embeds it. Record entries use `*` and arrays use `[]`.
 */
export type AuthorSchemaRoot = {
  readonly capability: OfficialCapabilityName;
  /** Property path inside authored declaration properties where `schema` starts. */
  readonly path: string;
  readonly schema: z.ZodType;
};

type RootSpec = Omit<AuthorSchemaRoot, "capability">;

// Container slots and transparent declarations are rooted where their author properties live.
// Shared core properties are rooted once under the capability that writes them instead of through
// the complete slide schema, so enabling one capability never pulls in another capability's slots.
const rootsByCapability = {
  audio: [{ path: "", schema: audioDeclarationPropsSchema }],
  box: [{ path: "", schema: boxDeclarationPropsSchema }],
  chart: [
    { path: "", schema: chartPropsSchema },
    ...chartGroupAuthorSchemas.map((schema) => ({
      path: "groups[]",
      schema,
    })),
  ],
  comment: [{ path: "", schema: commentDeclarationPropsSchema }],
  "footer-placeholder": [
    { path: "notesHeaderFooter", schema: printHeaderFooterSchema },
    { path: "footerPlaceholders", schema: footerPlaceholdersSchema },
    { path: "footer", schema: slideFooterValueSchema },
    { path: "dateTime", schema: slideDateTimeValueSchema },
    { path: "slideNumber", schema: slideNumberValueSchema },
  ],
  group: [{ path: "", schema: groupDeclarationPropsSchema }],
  image: [{ path: "", schema: imageDeclarationPropsSchema }],
  line: [{ path: "", schema: lineDeclarationPropsSchema }],
  masters: [
    { path: "type", schema: slideLayoutTypeSchema },
    { path: "colorMap", schema: colorMapSchema },
    { path: "colorMapOverride", schema: colorMapOverrideSchema },
    { path: "themeOverride", schema: themeOverrideSchema },
    { path: "theme", schema: deckCorePropsObjectSchema.shape.theme },
    { path: "layout", schema: slideCorePropsObjectSchema.shape.layout },
  ],
  motion: [
    { path: "", schema: motionPropsSchema },
    { path: "motion", schema: ownerMotionSchema },
    { path: "", schema: motionScopeAuthorPropsSchema },
    { path: "", schema: motionStepAuthorPropsSchema },
  ],
  notes: [{ path: "", schema: notesDeclarationPropsSchema }],
  placeholder: [
    { path: "", schema: placeholderDeclarationPropsSchema },
    { path: "placeholders", schema: placeholderMapSchema },
  ],
  shape: [{ path: "", schema: shapeDeclarationPropsSchema }],
  "slide-background": [{ path: "background", schema: slideBackgroundSchema }],
  table: [
    { path: "", schema: tableDeclarationPropsSchema },
    { path: "", schema: rowDeclarationPropsSchema },
    { path: "", schema: cellDeclarationPropsSchema },
  ],
  text: [
    { path: "", schema: textAuthorPropsSchema },
    { path: "", schema: paragraphAuthorPropsSchema },
    { path: "", schema: spanAuthorPropsSchema },
    { path: "", schema: dateTimeAuthorPropsSchema },
    {
      path: "textStyles",
      schema: slideMasterCoreDataPropsObjectSchema.shape.textStyles,
    },
  ],
  transition: [{ path: "transition", schema: transitionSchema }],
  video: [{ path: "", schema: videoDeclarationPropsSchema }],
} satisfies Record<OfficialCapabilityName, readonly RootSpec[]>;

/**
 * Every author schema root, grouped by the capability whose scenarios must exercise it.
 * The schema value coverage check imports this registry through the package's public
 * `./author-schema-roots` export.
 */
export const authorSchemaRoots: readonly AuthorSchemaRoot[] = Object.freeze(
  officialCapabilityNames.flatMap((capability) =>
    rootsByCapability[capability].map((root) => ({
      capability,
      ...root,
    })),
  ),
);
