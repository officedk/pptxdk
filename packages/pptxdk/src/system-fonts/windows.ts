import { execFile } from "node:child_process";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

import {
  normalizeFontFamily,
  type FontStyleDescriptor,
} from "@pptxdk/core/kernel";
import { matchSystemFontFace } from "@pptxdk/core/system-fonts";
import { z } from "zod";

const candidatesSchema = z.array(
  z.object({
    Path: z.string(),
    Index: z.int().nonnegative(),
    Win32Family: z.boolean(),
  }),
);
const query = [
  "$ErrorActionPreference = 'Stop'",
  "[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)",
  "Add-Type -LiteralPath $env:PPTXDK_DIRECTWRITE_SOURCE",
  "ConvertTo-Json -Compress -InputObject @([DirectWrite]::Find($env:PPTXDK_FONT_FAMILY, $env:PPTXDK_FONT_WEIGHT, ($env:PPTXDK_FONT_STYLE -eq 'italic')))",
].join("; ");

/** Reads exact static faces from the local DirectWrite font set. */
export async function queryWindowsFonts(
  face: FontStyleDescriptor,
  signal?: AbortSignal,
): Promise<readonly Uint8Array[]> {
  const systemRoot = process.env.SystemRoot;
  if (!systemRoot) throw new Error("Windows system directory is unavailable");
  const powershell = join(
    systemRoot,
    "System32",
    "WindowsPowerShell",
    "v1.0",
    "powershell.exe",
  );
  const { stdout } = await promisify(execFile)(
    powershell,
    ["-NoProfile", "-NonInteractive", "-Command", query],
    {
      signal,
      windowsHide: true,
      encoding: "utf8",
      env: {
        ...process.env,
        PPTXDK_DIRECTWRITE_SOURCE: fileURLToPath(
          import.meta.resolve("#directwrite"),
        ),
        PPTXDK_FONT_FAMILY: normalizeFontFamily(face.family),
        PPTXDK_FONT_WEIGHT: String(face.weight),
        PPTXDK_FONT_STYLE: face.style,
      },
    },
  );
  const candidates = candidatesSchema.parse(JSON.parse(stdout));
  // Arial Narrow has Win32 family "Arial Narrow" and typographic family "Arial".
  // Prefer an exact Win32 family, then try faces grouped under a typographic name.
  const seen = new Set<string>();
  for (const win32Family of [true, false]) {
    const matches: Uint8Array[] = [];
    for (const candidate of candidates) {
      if (candidate.Win32Family !== win32Family) continue;
      const key = JSON.stringify([candidate.Path, candidate.Index]);
      if (seen.has(key)) continue;
      seen.add(key);
      const bytes = await readFile(candidate.Path, { signal });
      const match = matchSystemFontFace(bytes, candidate.Index, face);
      if (match) matches.push(match);
    }
    if (matches.length) return matches;
  }
  return [];
}
