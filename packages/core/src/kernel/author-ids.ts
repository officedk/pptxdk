import { z } from "zod";

import {
  componentLabel,
  isDeclarationNode,
  type DeclarationNode,
} from "#/kernel/declaration.ts";
import { BuildError } from "#/kernel/diagnostics.ts";
import { readInternalDeclarationProps } from "#/kernel/document-internals.ts";

export type AuthorId = string;

/** Non-empty trimmed author identifier unique within its naming scope. */
export const authorIdSchema: z.ZodType<AuthorId> = z
  .string()
  .refine((value) => value.trim() !== "", {
    message: "id must be a non-empty string",
  });

/**
 * Reads a declared author id, rejecting present but invalid values.
 *
 * Anonymous nodes omit the id. Present values must be non-empty strings; the formal build reports
 * them once through the same path as other declaration errors.
 */
export function readAuthorId(
  value: unknown,
  path: string,
): AuthorId | undefined {
  if (value === undefined) return undefined;
  const parsed = authorIdSchema.safeParse(value);
  if (!parsed.success) {
    throw new BuildError([
      {
        code: "invalid-prop",
        path,
        field: "id",
        expected: "non-empty string",
        message: "id must be a non-empty string",
      },
    ]);
  }
  return parsed.data;
}

/**
 * Validates author ids on one page using the same scopes the author query traverses.
 *
 * A node's own id belongs to its parent scope; its descendants belong to a new scope only when the
 * node declares an id. Anonymous layout nodes therefore stay transparent, while each page is the
 * root author scope.
 */
export function validateAuthorIdScopes(
  node: DeclarationNode,
  path: string,
  scope: Set<string>,
): void {
  node.children.forEach((child, index) => {
    if (!isDeclarationNode(child)) return;
    const childPath = `${path}/${componentLabel(child, index)}`;
    const id = readAuthorId(
      readInternalDeclarationProps(child)["id"],
      childPath,
    );
    if (id !== undefined) {
      if (scope.has(id)) {
        throw new BuildError([
          {
            code: "duplicate-id",
            path: childPath,
            field: "id",
            identifier: id,
            message: `Duplicate author id ${JSON.stringify(id)} in the same scope`,
          },
        ]);
      }
      scope.add(id);
    }
    validateAuthorIdScopes(
      child,
      childPath,
      id === undefined ? scope : new Set(),
    );
  });
}
