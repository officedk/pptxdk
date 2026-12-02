# @officedk/pptxdk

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
