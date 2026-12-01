import { execFile } from "node:child_process";
import { readFile } from "node:fs/promises";
import { promisify } from "node:util";

import {
  normalizeFontFamily,
  type FontStyleDescriptor,
} from "@pptxdk/core/kernel";
import { matchSystemFontFace } from "@pptxdk/core/system-fonts";

const run = promisify(execFile);

export async function queryLinuxFonts(
  face: FontStyleDescriptor,
  signal?: AbortSignal,
): Promise<readonly Uint8Array[]> {
  // fc-list enumerates installed faces. Escape Fontconfig's family pattern syntax.
  const family = normalizeFontFamily(face.family).replace(/[\\,:-]/gu, "\\$&");
  const { stdout, stderr } = await run(
    "fc-list",
    ["--format", "%{index}\t%{file|shescape}\n", "--", family],
    { signal, encoding: "latin1" },
  );
  if (stderr.includes("Fontconfig error:")) throw new Error(stderr.trim());

  const matches: Uint8Array[] = [];
  // Fontconfig quotes paths with embedded whitespace or quotes. Decode its shell
  // quoting as data and preserve the original Linux filename bytes.
  for (const [, index, quoted] of stdout.matchAll(
    /(\d+)\t'((?:[^']|'\\'')*)'\n/gu,
  )) {
    const path = Buffer.from(quoted!.replaceAll("'\\''", "'"), "latin1");
    const bytes = await readFile(path, { signal });
    const match = matchSystemFontFace(bytes, Number(index), face);
    if (match) matches.push(match);
  }
  return matches;
}
