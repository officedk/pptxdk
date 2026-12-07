# @officedk/pptxdk

## 0.4.0

### Highlights

- **Portable Web core & `./node` host boundary**: Run `@officedk/pptxdk`, `./react`, `./vanilla`, `./capabilities`, and `./preview` strictly on standard Web APIs (`Uint8Array`, `AbortSignal`, async WASM prewarming, WOFF/WOFF2 font parsing, and pure-JS PNG/JPEG normalization) across modern browsers, Web Workers, and Node.js `>= 24.11.0`, verified by headless Chromium and Vite consumer gates.
- **Self-contained SVG preview & configurable Node PNG rendering**: Emit self-contained `svg` markup (with `<path>` glyph outlines and inline normalized bitmaps) from `preview()` and `paint()`; provide `@resvg/resvg-js` PNG rasterization with configurable `dpi` (`--dpi` in CLI) via `previewPng`, `paintPng`, and `previewFromSource` in `@officedk/pptxdk/node`.
- **Unified `FontProvider` & Node convenience presets**: Accept `fonts?: readonly (Font | FontProvider)[]` across `resolve`, `build`, and `preview` for uniform in-memory, network, bundled, and OS font resolution; export `bundledFonts`, `systemFonts`, and Node-preset `build`, `resolve`, `previewPng`, and `paintPng` helpers from `@officedk/pptxdk/node`.
- **Platform-neutral `codegen` with `assets.ts` sidecar**: Keep generated `deck.ts` / `deck.tsx` platform-independent and emit embedded binary assets through a sibling `./assets.ts` module supporting `runtime?: "node" | "web"` (`--runtime` in CLI).
- **Cross-engine round-trip & OOXML contract hardening**: Preserve dual-script font slots, master East Asian theme font references, DrawingML text insets, independent and grouped table frames, preset geometry guide lists and adjustments, chart overlay defaults, and omitted error-bar end caps; target whole objects on container animations and paint empty shape text bodies without requiring font resources.
- **Wild-corpus import compatibility & static preview performance**: Calibrate central-directory offsets for prefixed or concatenated ZIP archives, index sibling XML XPaths in linear time, sanitize fixed placeholder slot styles from the same forbidden-key source of truth enforced by `resolve`, resolve pseudo-bold/bold-italic embedded font slot collisions, allow `glyf` TrueType fonts carrying `EBDT`/`EBLC` monochrome bitmap tables (such as Windows `Calibri`) in `paint` and `embedFonts`, add a bounded content-digest raster cache with table-driven CRC32 / fast PNG encoding, and raise JPEG preview decoding thresholds to 2048 MB / 100 MP for high-resolution photography.

### Breaking Changes

- Removed `pages[index].png` from cross-runtime `preview()` and `paint()` results in favor of `pages[index].svg`; use `previewPng`, `paintPng`, or `previewFromSource` from `@officedk/pptxdk/node` (or `pptxdk preview` in the CLI) for PNG output.
- Removed local file-path and `URL` string inputs from `Image.src`, `Video.src`, `Audio.src`, `ImageBackground.src`, and `FontFace.data`; pass `Uint8Array` bytes (or `{ externalUrl }` for linked media).
- Replaced `useSystemFonts` on cross-runtime `ResolveOptions`, `BuildOptions`, and `PreviewOptions` with `fonts?: readonly (Font | FontProvider)[]`; `useSystemFonts` remains available on `@officedk/pptxdk/node` entrypoints and `--use-system-fonts` in the CLI.
- `codegen()` emits an `assets.ts` sidecar alongside `deck.ts` / `deck.tsx` when the document embeds binary assets, controlled by `runtime?: "node" | "web"` (default `"node"`).
- Restricted `SlideMaster` placeholders to desktop PowerPoint's six supported master roles (`body`, `dt`, `ftr`, `hdr`, `sldNum`, `title`), restricted `<Video>` and `<Audio>` placement to slide hosts, removed owner animation target ranges in favor of whole-object targets, omitted `verticalAlign` and `textWrap` from `PlaceholderLevelStyle`, and rejected non-`MotionScope` timing props on static nodes with `BuildError`.

## 0.3.1

### Highlights

- **Full 2D ECMA-376 classic chart coverage**: Add `bubble`, `radar` (standard, markers, and filled polar overlays), `stock` (HLC and OHLC with named `{ open?, high, low, close }` slots and volume/moving-average combos), and composite `pieOfPie` / `barOfPie` charts (`split`, `secondPlotSize`, `gapWidth`, `seriesLines`, and `summarySlice`) with full resolve, emit, static preview, import, and vanilla/React codegen parity.
- **Native date axes, data tables, analysis overlays & chart gradients**: Add native `date` axes (`"YYYY-MM-DD"` `date-categories`, `baseUnit`, calendar intervals, and Excel 1900 serial conversion with workbook fallback), single-slot `dataTable`, group-level `upDownBars`, `hiLowLines`, `dropLines`, and `seriesLines`, `displayUnits` and `crossBetween`, text `rotation`, and `ChartFill` linear/radial gradients across frames, series, points, and up-down bars.
- **Compile-time chart constraints & single-slot frame consolidation**: Split `ChartProps` into axisless circular, polar radar, and Cartesian coordinate unions with inferred `Axes` generic validation across `<Chart>` and `chart(...)`; consolidate `legend`, `plotArea`, and `title` into orthogonal single-slot configs (with optional-size and edge-mode `manualLayout` import); isolate out-of-scope 3D, `surfaceChart`, `bubble3D`, `cx:chartSpace`, `c14:invertSolidFillFmt`, and multi-level category mechanisms into structured import diagnostics.
- **Variable TrueType fonts, MicroType Express EOT & archive import**: Instance variable TrueType faces into static fonts for layout, preview, and embedding with cross-platform system variable font matching; restore MicroType Express embedded fonts and localized EOT output; switch PPTX archive import to synchronous handling for large decks; preserve Morph labels and public property documentation.
- **Release reliability & README showcase**: Wait for npm registry propagation during publish and poll registry metadata and provenance after release; refresh repository and package READMEs with the expanded 2D chart montage and package badges.

### API Changes

- Removed top-level `legendStyle`, bare-rectangle `plotArea`, and the broad shared `ChartSeries` type in favor of single-slot `legend`, `plotArea: { layout?, fill?, border? }`, and kind-specific series and point types.

## 0.3.0

### Highlights

- **Bundled offline fonts & default theme**: Ship static `Noto Sans SC` (Regular 400 and Bold 700, OFL 1.1) and default theme `major` / `minor` fonts to `Noto Sans SC` with East Asian slot inheritance, enabling offline CJK and Latin layout, static preview, and font embedding out of the box.
- **On-demand system font lookup**: Add optional `useSystemFonts` (`--use-system-fonts` in CLI) across `resolve`, `build`, `preview`, `@officedk/pptxdk/node` source entries, and `createResolver` to query exact installed font faces via Linux Fontconfig, Windows DirectWrite, and macOS Core Text while honoring `embeddable: false` and reporting structured conflict and availability diagnostics.
- **Unified builds & lazy capability selection**: Unify full and selective builds on root `build`, `resolve`, `preview`, and `/node` entries via optional `capabilities`, expose async `selectCapabilities()` with reusable `createResolver`, `createImporter`, and `createCodegen` factories in `@officedk/pptxdk/capabilities`, and defer capability loading until selected.
- **Placement constraints, layout styles & editor docs**: Enforce OOXML parent-child placement across Vanilla APIs, TSX compilation, and React expansion; require `display: "flex"` or `"grid"` for initial container `gap` / `rowGap` / `columnGap` while preserving incremental `style()` updates; publish comprehensive JSDoc across `.d.ts` declarations; resolve only selected chart local-theme font faces.
- **Verified Node.js `>= 24.11.0` support & package README**: Declare and verify consumer support from Node.js `24.11.0`, include `README.md` in the published npm package, and add bilingual repository READMEs with packed end-to-end verification.

### Breaking Changes

- Removed the `@officedk/pptxdk/build` subpath export and static capability object/array exports (`documentCapabilities`, `*Capability`); pass optional `capabilities` to root `build` / `resolve` or load modules lazily through `selectCapabilities()` in `@officedk/pptxdk/capabilities`.
- Changed default theme `major` and `minor` fonts from `Aptos` / `Aptos Display` to `Noto Sans SC`; decks relying on implicit theme font defaults may reflow when rebuilt.
- Rejected `gap`, `rowGap`, and `columnGap` on initial block containers without `display: "flex"` or `"grid"`, and rejected invalid direct parent-child node placement during authoring and TSX compilation.
- Removed the separate VitePress handbook site in favor of the repository and package READMEs.

## 0.2.2

### Patch Changes

- Publish the VitePress handbook on GitHub Pages.

## 0.2.1

- Improve PPTX chart import and roundtrips for grouped charts, local themes, embedded fonts, and per-point data labels. Pie and doughnut leader lines now work with labels enabled on individual points.
- Preserve paragraph indents, list inheritance, and explicit underline or strikethrough clears when importing and rebuilding text. Validate paragraph and run styles consistently during resolution and source generation.
- Improve roundtrips for media, comments, print headers and footers, and text effects. Build diagnostics include structured paths to invalid author properties.
- Consolidate the engine into the core package and verify the installed SDK through both the vanilla and React authoring paths.

### API Changes

- Await `importPptx`, `resolve`, and `emit` when calling the SDK stages directly. Source generation with `codegen` remains synchronous.
- Set point label colors with `points[index].dataLabels.style.color`. The `labelColor` shortcut has been removed.
- Update build error handling to use the structured diagnostic fields. Use `code`, `path`, and `field` for chart label property errors.

## 0.2.0

### Highlights

- **1D `Line` & connector capability**: Added `<Line>` / `line()` supporting flow dividers, arrow heads, straight/elbow/curved routing, and `from`/`to` object anchor bindings with full import, codegen, and preview parity.
- **Typography & font collections**: Added `fromFontCollection()` for `.ttc`/`.otc` collections, orthogonal `eastAsianFontFamily` and theme East Asian slots (`majorEastAsian` / `minorEastAsian`), proportional `lineHeight`, inline `<Sup>` / `<Sub>` and `baselineShift`, list indent parity, `1..1000` numeric font weights, static CFF shaping, and zero-copy sealed font bytes.
- **Motion ergonomics**: Added `appear`, exit effects (`disappear`, `fadeOut`, `flyOut`, `wipeOut`, `zoomOut`, `floatOut`, `spinOut`, `collapse`), `onStep` cross-step lifecycles, direct leaf `startAt` cues, and single-textbox `<P>` paragraph stepping.
- **Tables, charts, React interop & CLI**: Added cascading table/row/cell `align` and four-side borders, secondary value axis title rotation parity, `Mount` / `fromVanilla` / `expandFragment` React interop, `resolveFromSource` in `@officedk/pptxdk/node`, and structured CLI diagnostics.
- **Hardened PPTX import & static preview**: Enforced strong `importPptx` postconditions (out-of-spec placeholder unbinding, DrawingML bounds sanitization, `dsp:drawing` SmartArt recovery to `Group`, `<a:fmtScheme>` baseline completion), guarded preview SVG rasterization against degenerate geometry, and deduplicated repeated per-page raster images via `PaintContext.registerRasterResource`.

### Breaking Changes

- Unified layout and visual props onto single-track `style`, removed legacy author prop shims, closed the native OOXML `defineTheme()` contract (removing `ThemeScope`), and moved line arrow heads from `Shape.style.border` to `<Line>` / `line()`.
- Replaced legacy query/warning/observation surfaces with direct `Locator` APIs, `Resolved*` geometry snapshots (removing `*Observation` suffixes), and typed `BuildDiagnostic`, `PreviewError`, `PreviewPlaceholder`, and `CodegenDiagnostic` unions.

## 0.1.0

The first public release includes the SDK and the `pptxdk` command in one package. Author presentations with vanilla JavaScript or React, build editable PPTX files, preview slides, and generate source from existing presentations.
