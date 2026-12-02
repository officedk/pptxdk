import { execFile } from "node:child_process";
import { readFile } from "node:fs/promises";
import { promisify } from "node:util";

import {
  normalizeFontFamily,
  type FontStyleDescriptor,
} from "@pptxdk/core/kernel";
import {
  matchSystemFontFace,
  preferredSystemFontFaces,
  type SystemFontMatch,
} from "@pptxdk/core/system-fonts";
import { create } from "fontkit";
import { z } from "zod";

const exec = promisify(execFile);
const descriptorsSchema = z.array(
  z.object({ path: z.string(), postscriptName: z.string() }),
);

// macOS ships osascript. Bind Core Text's CF objects as Objective-C objects so
// the bridge can use Foundation collections and file URLs without a native addon.
const coreTextScript = `
ObjC.import("CoreText");
ObjC.bindFunction("CTFontDescriptorCreateWithAttributes", ["id", ["id"]]);
ObjC.bindFunction("CTFontDescriptorCopyAttribute", ["id", ["id", "id"]]);
ObjC.bindFunction("CTFontDescriptorCreateMatchingFontDescriptors", ["id", ["id", "id"]]);
ObjC.bindFunction("CFBundleGetBundleWithIdentifier", ["void *", ["id"]]);
ObjC.bindFunction("CFBundleGetDataPointerForName", ["id *", ["void *", "id"]]);

function run(argv) {
  const bundle = $.CFBundleGetBundleWithIdentifier($("com.apple.CoreText"));
  const key = name => $.CFBundleGetDataPointerForName(bundle, $(name))[0];
  const familyKey = key("kCTFontFamilyNameAttribute");
  const urlKey = key("kCTFontURLAttribute");
  const nameKey = key("kCTFontNameAttribute");
  const attributes = $.NSDictionary.dictionaryWithObjectForKey($(argv[0]), familyKey);
  const request = $.CTFontDescriptorCreateWithAttributes(attributes);
  const matches = $.CTFontDescriptorCreateMatchingFontDescriptors(request, $.NSSet.setWithObject(familyKey));
  if (!matches || matches.isNil()) return "[]";
  const descriptors = [];
  for (let index = 0; index < matches.count; index++) {
    const descriptor = matches.objectAtIndex(index);
    const url = $.CTFontDescriptorCopyAttribute(descriptor, urlKey);
    if (!url || url.isNil() || !url.isFileURL) continue;
    const postscriptName = ObjC.unwrap($.CTFontDescriptorCopyAttribute(descriptor, nameKey));
    if (postscriptName) descriptors.push({ path: ObjC.unwrap(url.path), postscriptName });
  }
  return JSON.stringify(descriptors);
}
`;

async function discoverDescriptors(family: string, signal?: AbortSignal) {
  const { stdout } = await exec(
    "/usr/bin/osascript",
    ["-l", "JavaScript", "-e", coreTextScript, "--", family],
    { signal },
  );
  return descriptorsSchema.parse(JSON.parse(stdout));
}

/** Resolves installed Core Text descriptors against the on-disk font faces. */
export async function queryMacSystemFonts(
  requested: FontStyleDescriptor,
  signal?: AbortSignal,
  discover = discoverDescriptors,
): Promise<readonly Uint8Array[]> {
  const descriptors = await discover(
    normalizeFontFamily(requested.family),
    signal,
  );
  const matches: SystemFontMatch[] = [];
  for (const [path, candidates] of Map.groupBy(
    descriptors,
    (descriptor) => descriptor.path,
  )) {
    const file = await readFile(path, { signal });
    const names = new Set(
      candidates.map((descriptor) => descriptor.postscriptName),
    );
    // Descriptor order can include named variable instances and is not a TTC index.
    let container: ReturnType<typeof create>;
    try {
      container = create(file);
    } catch {
      // Installed resources can also use formats outside the SDK's SFNT contract.
      continue;
    }
    const faces = "fonts" in container ? container.fonts : [container];
    for (const [index, member] of faces.entries()) {
      const face = matchSystemFontFace(file, index, requested);
      if (face && (face.variable || names.has(member.postscriptName)))
        matches.push(face);
    }
  }
  return preferredSystemFontFaces(matches);
}
