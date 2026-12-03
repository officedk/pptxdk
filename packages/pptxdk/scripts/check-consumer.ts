import assert from "node:assert/strict";
import { execFileSync, spawnSync } from "node:child_process";
import {
  cp,
  copyFile,
  mkdir,
  mkdtemp,
  readdir,
  readFile,
  rm,
  writeFile,
} from "node:fs/promises";
import {
  createServer,
  type IncomingMessage,
  type ServerResponse,
} from "node:http";
import { createRequire } from "node:module";
import { tmpdir } from "node:os";
import { delimiter, dirname, extname, join, resolve } from "node:path";

import { validatePptx } from "@pptxdk/validation";
import { unzipSync } from "fflate";
import { chromium } from "playwright";
import {
  getTokenAtPosition,
  isObjectLiteralExpression,
} from "typescript-7/unstable/ast";
import {
  API,
  type Symbol as TypeScriptSymbol,
} from "typescript-7/unstable/sync";
import { z } from "zod";

import { buildTestTtc } from "../test/acceptance/sfnt-test-helpers.ts";

async function collectDtsFiles(directory: string): Promise<readonly string[]> {
  const entries = await readdir(directory, { withFileTypes: true });
  const files: string[] = [];
  for (const entry of entries) {
    const fullPath = join(directory, entry.name);
    if (entry.isDirectory()) {
      files.push(...(await collectDtsFiles(fullPath)));
    } else if (entry.name.endsWith(".d.ts")) {
      files.push(fullPath);
    }
  }
  return files.toSorted();
}

const spec = process.argv[2];
assert(spec, "Expected an npm tarball or package spec");
const require = createRequire(import.meta.url);
const version = (name: string): string =>
  z.object({ version: z.string() }).parse(require(name + "/package.json"))
    .version;
async function checkConsumer(consumer: string, node: string, spec: string) {
  // npm, its install scripts, and the installed CLI all select Node through PATH.
  const env = {
    ...process.env,
    PATH: [dirname(node), process.env.PATH].join(delimiter),
  };
  const run = (bin: string, args: string[]) =>
    execFileSync(bin, args, { cwd: consumer, env, stdio: "inherit" });
  await cp(new URL("./consumer/", import.meta.url), consumer, {
    recursive: true,
  });
  await copyFile(
    new URL("../test/assets/fonts/Jost-400-Book.ttf", import.meta.url),
    join(consumer, "Jost.ttf"),
  );
  await copyFile(
    new URL(
      "../test/assets/fonts/ZCOOLXiaoWei_400Regular.ttf",
      import.meta.url,
    ),
    join(consumer, "XiaoWei.ttf"),
  );
  // Resolve the consumer toolchain versions from the locked SDK development installation.
  await writeFile(
    join(consumer, "package.json"),
    JSON.stringify({
      private: true,
      type: "module",
      devDependencies: {
        "@types/node": version("@types/node"),
        "@types/react": version("@types/react"),
        fflate: version("fflate"),
      },
    }),
  );
  run("npm", [
    "install",
    "--engine-strict",
    "--no-audit",
    "--no-fund",
    "--registry=https://registry.npmjs.org",
    spec,
  ]);
  const registryIntegrity = process.argv[3];
  if (registryIntegrity) {
    // Confirm that resolving latest during installation selected the inspected tarball.
    const lockfile: unknown = JSON.parse(
      await readFile(join(consumer, "package-lock.json"), "utf8"),
    );
    assert.partialDeepStrictEqual(lockfile, {
      packages: {
        "node_modules/@officedk/pptxdk": { integrity: registryIntegrity },
      },
    });
    run("npm", [
      "audit",
      "signatures",
      "--omit=dev",
      "--registry=https://registry.npmjs.org",
    ]);
  }
  const installedPackage = join(consumer, "node_modules/@officedk/pptxdk");
  const manifest: unknown = JSON.parse(
    await readFile(join(installedPackage, "package.json"), "utf8"),
  );
  assert.partialDeepStrictEqual(manifest, {
    name: "@officedk/pptxdk",
    license: "MIT",
  });
  assert.match(
    await readFile(join(installedPackage, "LICENSE"), "utf8"),
    /MIT License[\s\S]+Copyright \(c\) 2026 officedk/u,
  );
  const packageReadme = await readFile(
    join(installedPackage, "README.md"),
    "utf8",
  );
  assert(
    packageReadme.trim().length > 0,
    "Packed @officedk/pptxdk README.md must not be empty",
  );
  assert.doesNotMatch(
    packageReadme,
    /(?:\]\(|(?:src|href)=["'])(?:\.\.?\/)*(?:resources\/|README_ZH_CN\.md\b|examples(?:\/|[)"'#]))/u,
    "Packed @officedk/pptxdk README.md must use absolute repository URLs instead of repo-root relative paths",
  );
  const dtsFiles = await collectDtsFiles(join(installedPackage, "dist"));
  assert(dtsFiles.length > 0, "Expected packed .d.ts files under dist/");
  const dtsChunks: string[] = [];
  for (const file of dtsFiles) {
    const content = await readFile(file, "utf8");
    assert.doesNotMatch(
      content,
      /\b(?:fontkit|harfbuzzjs)\b/u,
      `Unexpected internal font library reference leaked in ${file}`,
    );
    assert.doesNotMatch(
      content,
      /\bZodObject<|\bZodReadonly<|\bZodDiscriminatedUnion<|z\.infer</u,
      `Unexpected expanded Zod AST or z.infer leaked in ${file}`,
    );
    dtsChunks.push(content);
  }
  const combinedDts = dtsChunks.join("\n");
  for (const [label, pattern] of [
    [
      "GradientStop.position JSDoc",
      /Normalized stop position in the closed interval `\[0, 1\]`/u,
    ],
    [
      "ChartProps.groups example JSDoc",
      /groups:\s*\[\s*\*\s*\{\s*\*\s*kind: "column"/u,
    ],
    ["ChartPlotArea / plotArea px JSDoc", /top-left corner/u],
    [
      "FontSize unit JSDoc",
      /Positive numbers default to pixels \(`px`\) converted at `96 dpi`/u,
    ],
    ["Image src / SVG JSDoc", /\.svg` files are not\s+\*\s*supported/u],
    ["LayoutStyle.flex JSDoc", /minWidth: "auto"/u],
    [
      "FontFace metadata inference & Name ID 1 JSDoc",
      /When `data` is a static single-font binary and `weight` or `style` is omitted[\s\S]*?native Unicode legacy family name \(`Name ID 1`\)/u,
    ],
    [
      "FontFace.data JSDoc",
      /Content measurement and static preview accept[\s\S]*?static TrueType[\s\S]*?\(`glyf`\)/u,
    ],
    [
      "DeckProps pixel dimensions JSDoc",
      /canvas `width` and `height` are in CSS pixels \(`1280 × 720` default\)/u,
    ],
    [
      "DeckProps default width JSDoc",
      /defaults to `1280` \(16:9 widescreen\) when omitted/u,
    ],
    ["SectionProps section JSDoc", /native `p14:sectionLst` section/u],
    [
      "SectionProps extension JSDoc",
      /Office 2010 `p14:sectionLst` presentation extension/u,
    ],
  ] as const) {
    assert.match(combinedDts, pattern, `Missing ${label} in packed .d.ts`);
  }
  const reactDts = await readFile(
    join(installedPackage, "dist/react.d.ts"),
    "utf8",
  );
  for (const [label, pattern] of [
    [
      "Mount flat declaration",
      /export declare function Mount\(props: MountProps\): ReactNode;/u,
    ],
    ["MountProps flat type", /type MountProps =/u],
    ["MountProps export", /\btype MountProps\b/u],
    [
      "fromVanilla flat declaration",
      /export declare function fromVanilla<[\s\S]*?>\(/u,
    ],
    [
      "VanillaSlotResult flat type",
      /type VanillaSlotResult<Node extends CommonNode = CommonNode, Slot extends CommonContainer = CommonContainer> =/u,
    ],
    ["VanillaSlotResult export", /\btype VanillaSlotResult\b/u],
    [
      "expandFragment flat declaration",
      /export declare function expandFragment\(element: ReactNode, options\?: ExpandFragmentOptions\): Promise<readonly CommonNode\[\]>;/u,
    ],
    [
      "ExpandFragmentOptions flat type",
      /type ExpandFragmentOptions = ExpandDocumentOptions;/u,
    ],
    ["ExpandFragmentOptions export", /\btype ExpandFragmentOptions\b/u],
  ] as const) {
    assert.match(reactDts, pattern, `Missing ${label} in dist/react.d.ts`);
  }
  for (const [label, pattern] of [
    ["HexColor flat type", /type HexColor = `#\$\{string\}`;/u],
    [
      "ThemeColor flat type",
      /type ThemeColor = SchemeColorName \| HexColor \| ThemeShade;/u,
    ],
    [
      "ThemeFontSlot flat type",
      /declare const themeFontSlots: readonly \["major", "minor"\];\s*type ThemeFontSlot = \(typeof themeFontSlots\)\[number\];/u,
    ],
    [
      "FontReference flat type",
      /type FontReference = ThemeFontSlot \| \(string & \{\}\) \| Font;/u,
    ],
  ] as const) {
    assert.match(combinedDts, pattern, `Missing ${label} in packed .d.ts`);
  }
  // Read the documentation TypeScript resolves at actual calls in the installed consumer.
  const api = new API({ cwd: consumer });
  try {
    const commandFile = join(consumer, "deck.ts");
    const reactFile = join(consumer, "react-components.tsx");
    const optionsFile = join(consumer, "default-fonts.ts");
    using snapshot = api.updateSnapshot({
      openFiles: [commandFile, reactFile, optionsFile],
    });
    const project = snapshot.getDefaultProjectForFile(commandFile);
    assert(project);
    for (const [file, call, docs] of [
      [commandFile, "slide({", /Placeholder.*SlideLayout/iu],
      [commandFile, "box({", /Video.*Audio/iu],
      [commandFile, "table({", /direct.*Row/iu],
      [commandFile, "row().append", /Table.*Cell/iu],
      [commandFile, "cell(paragraph", /Row.*paragraph/iu],
      [commandFile, "paragraph(", /inline/iu],
      [reactFile, "<Table id=", /direct.*Row/iu],
      [reactFile, "<Row>", /Table.*Cell/iu],
      [reactFile, "<Cell style=", /Row.*paragraph/iu],
      [reactFile, "<SlideMaster id=", /Deck.*SlideLayout/iu],
    ] as const) {
      const source = await readFile(file, "utf8");
      const position = source.indexOf(call);
      assert(position >= 0, call);
      const offset = position + (call.startsWith("<") ? 1 : 0);
      const symbol: TypeScriptSymbol | undefined =
        project.checker.getSymbolAtPosition(file, offset);
      assert(symbol, call);
      const declaration = project.checker.getAliasedSymbol(symbol);
      assert.match(
        declaration.getDocumentationComment(project.checker),
        docs,
        call,
      );
    }
    for (const [file, entry] of [
      [commandFile, "vanilla"],
      [reactFile, "react"],
    ] as const) {
      const source = await readFile(file, "utf8");
      const moduleName = `@officedk/pptxdk/${entry}`;
      const position = source.indexOf(moduleName);
      assert(position >= 0, moduleName);
      const module = project.checker.getSymbolAtPosition(file, position);
      assert(module, moduleName);
      const exports = project.checker.getExportsOfModule(module);
      for (const [vanilla, react] of [
        ["ShapeAuthorProps", "ShapeProps"],
        ["BoxAuthorProps", "BoxProps"],
        ["GroupAuthorProps", "GroupProps"],
        ["PlaceholderAuthorProps", "PlaceholderProps"],
        ["TextAuthorProps", "TextProps"],
        ["LineAuthorProps", "LineProps"],
        ["ImageAuthorProps", "ImageProps"],
        ["TableAuthorProps", "TableProps"],
        ["ChartAuthorProps", "ChartProps"],
        ["VideoDeclarationProps", "VideoProps"],
        ["MorphScope", "MorphScope"],
      ] as const) {
        const name = entry === "react" ? react : vanilla;
        const symbol = exports.find((value) => value.name === name);
        assert(symbol, name);
        const props = project.checker.getDeclaredTypeOfSymbol(
          project.checker.getAliasedSymbol(symbol),
        );
        const fields =
          name === "MorphScope"
            ? ["handle"]
            : react === "BoxProps"
              ? ["morphKey"]
              : ["name", "morphKey"];
        for (const field of fields) {
          const label = `${moduleName} ${name}.${field}`;
          const property = project.checker.getPropertyOfType(props, field);
          assert(property, label);
          const docs = property.getDocumentationComment(project.checker);
          assert.match(docs, /<p:cNvPr name>/u, label);
          if (field === "name") assert.match(docs, /morphKey/u, label);
          else assert.match(docs, /!!/u, label);
        }
      }
    }
    const commandSource = await readFile(commandFile, "utf8");
    const gapOffset = commandSource.indexOf("gap: 8");
    assert(gapOffset >= 0);
    const sourceFile = project.program.getSourceFile(commandFile);
    assert(sourceFile);
    const styleLiteral = getTokenAtPosition(sourceFile, gapOffset).parent
      .parent;
    assert(isObjectLiteralExpression(styleLiteral));
    const boxStyle = project.checker.getContextualType(styleLiteral);
    assert(boxStyle);
    const styleType = project.checker.getNonNullableType(boxStyle);
    assert(styleType);
    const gap = project.checker.getPropertyOfType(styleType, "gap");
    assert(gap);
    assert.match(gap.getDocumentationComment(project.checker), /flex.*grid/iu);
    const optionSource = await readFile(optionsFile, "utf8");
    const position = optionSource.indexOf("options.useSystemFonts");
    assert(position >= 0);
    const optionSymbol = project.checker.getSymbolAtPosition(
      optionsFile,
      position + "options.".length,
    );
    assert(optionSymbol);
    assert.match(
      optionSymbol.getDocumentationComment(project.checker),
      /exact installed font faces.*Defaults to false/su,
    );
  } finally {
    api.close();
  }
  run(node, ["verify.ts"]);
  if (process.platform === "win32") run(node, ["windows-fonts.ts"]);
  execFileSync(node, ["default-fonts.ts"], {
    cwd: consumer,
    stdio: "inherit",
    env: {
      ...process.env,
      PATH: "",
      FONTCONFIG_FILE: join(consumer, "unavailable.conf"),
    },
  });
  if (process.platform === "linux") {
    if (spawnSync("fc-list", ["--version"]).status === 0) {
      await writeFile(
        join(consumer, "Jost.ttc"),
        buildTestTtc([
          await readFile(
            new URL("../test/assets/fonts/Jost-700-Bold.ttf", import.meta.url),
          ),
          await readFile(join(consumer, "Jost.ttf")),
        ]),
      );
      run(node, ["linux-fonts.ts"]);
    } else {
      process.stdout.write(
        "Skipping installed Linux font checks: fc-list unavailable\n",
      );
    }
  }
  run(node, ["extension.ts"]);
  for (const scenario of ["import", "empty", "text"])
    run(node, ["root-isolation.ts", scenario]);
  run(node, ["selection.ts"]);
  for (const capability of ["text", "group", "footer-placeholder"]) {
    run(node, ["capability-isolation.ts", capability]);
  }
  const cli = join(consumer, "node_modules", ".bin", "pptxdk");
  run(cli, [
    "preview",
    "deck.ts",
    "--use-system-fonts",
    "--out-dir",
    "installed-preview",
    "--pages",
    "1",
  ]);
  for (const [target, entry] of [
    ["vanilla", "deck.ts"],
    ["react", "deck.tsx"],
  ] as const) {
    run(cli, ["codegen", "sdk.pptx", "--target", target, "--out-dir", target]);
    run(cli, [
      "build",
      join(target, entry),
      "--use-system-fonts",
      "--out",
      target + ".pptx",
    ]);
    const pptx = await readFile(join(consumer, target + ".pptx"));
    assert.equal(
      pptx.readUInt32LE(),
      0x04034b50,
      "Expected a PPTX ZIP archive",
    );
  }
  run(join(import.meta.dirname, "../node_modules/.bin/tsc"), [
    "--project",
    "tsconfig.json",
    "--pretty",
    "false",
  ]);
}

const staticMimeTypes: Readonly<Record<string, string>> = {
  ".html": "text/html; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".mjs": "application/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".svg": "image/svg+xml",
  ".ttf": "font/ttf",
  ".woff2": "font/woff2",
  ".wasm": "application/wasm",
};

async function startStaticDistServer(distDir: string): Promise<{
  readonly url: string;
  readonly close: () => Promise<void>;
}> {
  const root = resolve(distDir);
  const server = createServer(
    async (req: IncomingMessage, res: ServerResponse) => {
      try {
        const rawPath = new URL(req.url ?? "/", "http://127.0.0.1").pathname;
        const relPath = decodeURIComponent(rawPath).replace(/^\/+/u, "");
        const target = resolve(root, relPath === "" ? "index.html" : relPath);
        if (target !== root && !target.startsWith(`${root}/`)) {
          res.statusCode = 403;
          res.end("Forbidden");
          return;
        }
        const bytes = await readFile(target);
        res.statusCode = 200;
        res.setHeader(
          "Content-Type",
          staticMimeTypes[extname(target)] ?? "application/octet-stream",
        );
        res.end(bytes);
      } catch {
        res.statusCode = 404;
        res.end("Not found");
      }
    },
  );
  await new Promise<void>((resolveListen, rejectListen) => {
    server.once("error", rejectListen);
    server.listen(0, "127.0.0.1", () => resolveListen());
  });
  const address = server.address();
  assert(
    address !== null && typeof address === "object",
    "Expected local HTTP server address",
  );
  return {
    url: `http://127.0.0.1:${String(address.port)}`,
    close: () =>
      new Promise<void>((resolveClose, rejectClose) => {
        server.close((error) => {
          if (error) rejectClose(error);
          else resolveClose();
        });
      }),
  };
}

type ViteBrowserOutput = {
  readonly cases: Readonly<
    Record<
      "directReact" | "directVanilla" | "generatedReact" | "generatedVanilla",
      {
        readonly pptx: readonly number[];
        readonly svg: string;
        readonly svgRenderedSize: {
          readonly width: number;
          readonly height: number;
        };
      }
    >
  >;
  readonly directCodegenFiles: readonly string[];
};

async function checkViteWebConsumer(
  viteConsumer: string,
  node: string,
  spec: string,
): Promise<void> {
  const env = {
    ...process.env,
    PATH: [dirname(node), process.env.PATH].join(delimiter),
  };
  const run = (bin: string, args: string[]) =>
    execFileSync(bin, args, { cwd: viteConsumer, env, stdio: "inherit" });

  await mkdir(join(viteConsumer, "src"), { recursive: true });
  await copyFile(
    new URL("../test/assets/fonts/Jost-400-Book.ttf", import.meta.url),
    join(viteConsumer, "src/jost.ttf"),
  );
  await writeFile(
    join(viteConsumer, "package.json"),
    JSON.stringify({ private: true, type: "module" }),
  );
  run("npm", [
    "install",
    "--engine-strict",
    "--no-audit",
    "--no-fund",
    "--registry=https://registry.npmjs.org",
    spec,
  ]);

  // Generate both react and vanilla web-runtime projects containing an embedded PNG and embedded TTF.
  const seedScript = `
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { build, codegen, font, importPptx } from "@officedk/pptxdk";
import { deck, image, slide, text } from "@officedk/pptxdk/vanilla";

const jostBytes = new Uint8Array(readFileSync("src/jost.ttf"));
const pngBytes = new Uint8Array(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
    "base64",
  ),
);
const jostFont = font("Jost*", [{ data: jostBytes }]);
const sourceDoc = deck({
  width: 640,
  height: 360,
  theme: { fonts: { major: jostFont, minor: jostFont } },
}).append(
  slide({ id: "web-generated" }).append(
    text("Generated Web Deck", {
      id: "title",
      style: {
        position: "absolute",
        left: 32,
        top: 32,
        width: 360,
        height: 48,
        fontFamily: jostFont,
        fontSize: 28,
      },
    }),
    image({
      id: "logo",
      src: pngBytes,
      style: { position: "absolute", left: 32, top: 110, width: 96, height: 96 },
    }),
  ),
);
const built = await build(sourceDoc, { embedFonts: "subset" });
const { document: imported } = await importPptx(built.pptx);
for (const [target, dir] of [
  ["react", "src/generated-react"],
  ["vanilla", "src/generated-vanilla"],
]) {
  const result = codegen(imported, { target, runtime: "web" });
  for (const [relPath, content] of Object.entries(result.files)) {
    const outPath = join(dir, relPath);
    mkdirSync(dirname(outPath), { recursive: true });
    writeFileSync(outPath, content);
  }
}
`;
  run(node, ["--input-type=module", "--eval", seedScript]);

  await writeFile(
    join(viteConsumer, "vite.config.mjs"),
    `export default {
  worker: { format: "es" },
  build: {
    outDir: "dist",
    emptyOutDir: true,
  },
};
`,
  );
  await writeFile(
    join(viteConsumer, "index.html"),
    `<!doctype html>
<html lang="en">
  <head>
    <meta charset="utf-8" />
    <title>pptxdk packed vite consumer</title>
  </head>
  <body>
    <div id="status">running</div>
    <script type="module" src="/src/main.tsx"></script>
  </body>
</html>
`,
  );
  await writeFile(
    join(viteConsumer, "src/main.tsx"),
    `import { build, codegen, importPptx, type FontProvider } from "@officedk/pptxdk";
import { preview } from "@officedk/pptxdk/preview";
import { Box, Deck, Image, Slide, Text } from "@officedk/pptxdk/react";
import { box, deck, image, slide, text } from "@officedk/pptxdk/vanilla";
import GeneratedReactDeck from "./generated-react/deck.tsx";
import generatedVanillaDeck from "./generated-vanilla/deck.ts";

const pngBase64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const rawBinary = atob(pngBase64);
const pngBytes = new Uint8Array(rawBinary.length);
for (let i = 0; i < rawBinary.length; i += 1) {
  pngBytes[i] = rawBinary.charCodeAt(i);
}

const jostUrl = new URL("./jost.ttf", import.meta.url).href;
const httpFonts: FontProvider = async (descriptor, signal) => {
  if (descriptor.family !== "Jost*" || descriptor.weight !== 400 || descriptor.style !== "normal") {
    return undefined;
  }
  const response = await fetch(jostUrl, signal === undefined ? undefined : { signal });
  if (!response.ok) {
    throw new Error("Font fetch failed: " + String(response.status));
  }
  return new Uint8Array(await response.arrayBuffer());
};

async function measureSvg(svg: string): Promise<{ width: number; height: number }> {
  const url = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml" }));
  try {
    return await new Promise((resolveSize, rejectSize) => {
      const img = new globalThis.Image();
      img.onload = () => resolveSize({ width: img.naturalWidth, height: img.naturalHeight });
      img.onerror = () => rejectSize(new Error("SVG failed to render in Chromium"));
      img.src = url;
    });
  } finally {
    URL.revokeObjectURL(url);
  }
}

async function runCase(input: unknown, fonts?: readonly FontProvider[]) {
  const options = fonts === undefined ? {} : { fonts };
  const built = await build(input as never, { ...options, embedFonts: "subset" });
  const previewed = await preview(input as never, options);
  const page = previewed.pages[0];
  if (!page || page.errors.length > 0 || typeof page.svg !== "string" || "png" in page) {
    throw new Error("Unexpected preview failure: " + JSON.stringify(page?.errors ?? []));
  }
  return {
    pptx: Array.from(built.pptx),
    svg: page.svg,
    svgRenderedSize: await measureSvg(page.svg),
  };
}

async function main() {
  const directReact = (
    <Deck width={640} height={360}>
      <Slide id="direct-react">
        <Box style={{ position: "absolute", left: 32, top: 32, display: "flex", flexDirection: "column", gap: 12 }}>
          <Text id="title" style={{ fontFamily: "Jost*", fontSize: 28, width: 320 }}>
            Vite React Direct
          </Text>
          <Image id="badge" src={pngBytes} style={{ width: 80, height: 80 }} />
        </Box>
      </Slide>
    </Deck>
  );
  const directVanilla = deck({ width: 640, height: 360 }).append(
    slide({ id: "direct-vanilla" }).append(
      box({ style: { position: "absolute", left: 32, top: 32, display: "flex", flexDirection: "column", gap: 12 } }).append(
        text("Vite Vanilla Direct", { id: "title", style: { fontFamily: "Jost*", fontSize: 28, width: 320 } }),
        image({ id: "badge", src: pngBytes, style: { width: 80, height: 80 } }),
      ),
    ),
  );

  const directReactOutcome = await runCase(directReact, [httpFonts]);
  const directVanillaOutcome = await runCase(directVanilla, [httpFonts]);
  const generatedReactOutcome = await runCase(<GeneratedReactDeck />);
  const generatedVanillaOutcome = await runCase(generatedVanillaDeck);

  const imported = await importPptx(new Uint8Array(directReactOutcome.pptx));
  const generatedFromBrowser = codegen(imported.document, {
    target: "react",
    runtime: "web",
  });

  return {
    cases: {
      directReact: directReactOutcome,
      directVanilla: directVanillaOutcome,
      generatedReact: generatedReactOutcome,
      generatedVanilla: generatedVanillaOutcome,
    },
    directCodegenFiles: Object.keys(generatedFromBrowser.files).toSorted(),
  };
}

declare global {
  interface Window {
    __pptxdkViteResult?: Promise<unknown>;
  }
}
window.__pptxdkViteResult = main();
`,
  );

  const viteBin = join(import.meta.dirname, "../node_modules/vite/bin/vite.js");
  run(node, [viteBin, "build"]);

  const server = await startStaticDistServer(join(viteConsumer, "dist"));
  const browser = await chromium.launch();
  try {
    const page = await browser.newPage();
    const browserErrors: string[] = [];
    page.on("pageerror", (error) => {
      browserErrors.push(`pageerror: ${error.message}`);
    });
    page.on("console", (message) => {
      if (message.type() === "error") {
        browserErrors.push(`console.error: ${message.text()}`);
      }
    });
    await page.goto(`${server.url}/index.html`, { waitUntil: "networkidle" });
    const output = (await page.evaluate(async () => {
      const pending = (window as { __pptxdkViteResult?: Promise<unknown> })
        .__pptxdkViteResult;
      if (!pending) {
        throw new Error(
          "Vite consumer app did not initialize __pptxdkViteResult",
        );
      }
      return pending;
    })) as ViteBrowserOutput;
    assert.deepEqual(
      browserErrors,
      [],
      `Unexpected browser console/page errors:\n${browserErrors.join("\n")}`,
    );

    assert(output.directCodegenFiles.includes("deck.tsx"));
    assert(output.directCodegenFiles.includes("assets.ts"));

    for (const [label, expectedTitle] of [
      ["directReact", "Vite React Direct"],
      ["directVanilla", "Vite Vanilla Direct"],
      ["generatedReact", "Generated Web Deck"],
      ["generatedVanilla", "Generated Web Deck"],
    ] as const) {
      const outcome = output.cases[label];
      assert.deepEqual(outcome.svgRenderedSize, { width: 640, height: 360 });
      assert(outcome.svg.includes("<svg"), `${label}: missing <svg`);
      assert(outcome.svg.includes("<path"), `${label}: missing glyph <path`);
      assert(
        outcome.svg.includes("data:image/png;base64,"),
        `${label}: missing inlined bitmap data URI`,
      );

      const pptxBytes = new Uint8Array(outcome.pptx);
      const validation = await validatePptx(pptxBytes);
      assert.deepEqual(
        validation.errors,
        [],
        `${label} OOXML validation failed: ${JSON.stringify(validation.errors)}`,
      );
      assert.equal(validation.slides.length, 1, `${label}: slide count`);
      const objects = validation.slides[0]?.objects ?? [];
      assert(
        objects.some((obj) => obj.text?.text === expectedTitle),
        `${label}: expected text ${JSON.stringify(expectedTitle)}`,
      );
      assert(
        objects.some((obj) => obj.kind === "image"),
        `${label}: expected image object`,
      );
      const zipEntries = Object.keys(unzipSync(pptxBytes));
      assert(
        zipEntries.some((entry) => entry.endsWith(".fntdata")),
        `${label}: expected embedded .fntdata font`,
      );
      assert(
        zipEntries.some((entry) => entry.startsWith("ppt/media/")),
        `${label}: expected embedded ppt/media image`,
      );
    }
  } finally {
    await browser.close();
    await server.close();
  }
}

// Install the minimum supported runtime independently of the workspace Node.
const minimumVersion = "24.11.0";
const minimumNode = execFileSync(
  "pnpm",
  [
    "--reporter=silent",
    "--package=node@runtime:" + minimumVersion,
    "dlx",
    "node",
    "-p",
    "process.execPath",
  ],
  { encoding: "utf8" },
).trim();
for (const [node, expected] of [
  [process.execPath, process.version],
  [minimumNode, "v" + minimumVersion],
] as const) {
  const version = execFileSync(node, ["--version"], {
    encoding: "utf8",
  }).trim();
  assert.equal(version, expected);
  process.stdout.write(`Checking ${spec} with Node ${version}\n`);
  const consumer = await mkdtemp(join(tmpdir(), "pptxdk-npm-consumer-"));
  const viteConsumer = await mkdtemp(join(tmpdir(), "pptxdk-vite-consumer-"));
  try {
    await checkConsumer(consumer, node, spec);
    await checkViteWebConsumer(viteConsumer, node, spec);
  } finally {
    await rm(consumer, { recursive: true, force: true });
    await rm(viteConsumer, { recursive: true, force: true });
  }
}
