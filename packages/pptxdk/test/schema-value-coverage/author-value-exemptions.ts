import type { AuthorValueExemption } from "./author-value-coverage.ts";

/**
 * Author schema fields that never reach written output. Every entry must explain why the field is
 * invisible in the PPTX; entries whose path disappears from the author schemas fail the check.
 */
export const authorValueExemptions: readonly AuthorValueExemption[] = [];
