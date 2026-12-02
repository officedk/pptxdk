import path from "node:path";

import type { DiagnosticLocation, RuleContext } from "@boringparts/verule";
import type { Node } from "typescript-7/unstable/ast";
import { API, type Project } from "typescript-7/unstable/sync";

export function location(node: Node): DiagnosticLocation {
  const file = node.getSourceFile();
  const start = node.getStart(file);
  const end = node.getEnd();
  const first = file.getLineAndCharacterOfPosition(start);
  const last = file.getLineAndCharacterOfPosition(end);
  return {
    file: path.relative(process.cwd(), file.fileName).split(path.sep).join("/"),
    line: first.line + 1,
    column: first.character + 1,
    endLine: last.line + 1,
    endColumn: last.character + 1,
    start: Buffer.byteLength(file.text.slice(0, start)),
    end: Buffer.byteLength(file.text.slice(0, end)),
  };
}

/** Open the same project as the Verule CLI for queries that need module export tables or AST parent links. */
export function withCompilerProject(
  ctx: RuleContext,
  inspect: (project: Project) => void,
) {
  const api = new API({ cwd: process.cwd() });
  try {
    using snapshot = api.updateSnapshot({
      openProjects: [path.resolve(ctx.project.configFile)],
    });
    const project = snapshot.getProject(path.resolve(ctx.project.configFile));
    if (!project) throw new Error(`Unable to open ${ctx.project.configFile}.`);
    inspect(project);
  } finally {
    api.close();
  }
}
