import {
  blockRichTextChildKinds,
  createRichTextCodegenHandler,
} from "#/capabilities/shared/rich-text-codegen.ts";
import { defineObjectCodegen } from "#/kernel/codegen.ts";

import { notesAllowedPropKeys } from "./notes-schemas.ts";

/**
 * Source codegen contribution for page-affiliated `notes` (`notes()` / `<Notes>`) declarations.
 *
 * Registered via `declarations.notes` so the codegen stage resolves `Notes` child nodes inside
 * `Slide` while preserving all rich-text children and speaker-note styles.
 */
export const notesCodegen = defineObjectCodegen({
  declarations: {
    notes: createRichTextCodegenHandler({
      vanillaFactory: "notes",
      reactComponent: "Notes",
      allowedPropKeys: notesAllowedPropKeys,
      allowedChildKinds: blockRichTextChildKinds,
      supportObjectExtras: false,
    }),
  },
});
