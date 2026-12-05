# External PPTX Acceptance Fixtures

These `.pptx` files are the repository's complete external fixture corpus for import acceptance.
Every file is checked in exactly once, under this directory, and is consumed only by the external
fixture scenarios in the acceptance runner.

| Directory / file                          | Origin                                                                                                                            | Purpose                                                                                                                                   |
| ----------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------- |
| `native-23-absent/*.pptx`                 | Captured from Microsoft PowerPoint 16.0 and WPS Presentation 14.0 (first-party reference decks)                                   | Empty chart series, explicit missing values, zero values, workbook mismatches, and rebound data ranges. See `native-23-absent/README.md`. |
| `brand-master-inheritance-override.pptx`  | Created with Microsoft PowerPoint x64 16.0.17932.21140 (first-party reference deck)                                               | Brand master inheritance, explicit equal-value overrides, idle layouts, and shared master objects. See the authoring steps below.         |
| `layout-header-placeholder-recovery.pptx` | Generated from a minimal `pptxdk` deck, then edited to declare `p:ph type="hdr"` on its slide layout (first-party reference deck) | Layout header placeholder recovery to `obj` with one structured diagnostic, and clean rebuild validation.                                 |
| `prs-slide-masters.pptx`                  | python-pptx upstream test data (MIT)                                                                                              | Zero-slide deck with two masters and idle layouts.                                                                                        |
| `WithMaster.pptx`                         | Apache POI upstream test data (Apache-2.0)                                                                                        | Shared layout object, master background, and footer inheritance.                                                                          |
| `layouts.pptx`                            | Apache POI upstream test data (Apache-2.0)                                                                                        | Idle layouts, layout/master inheritance sentinel, and footer placeholders.                                                                |
| `placeholder-layout-color.pptx`           | Apache POI upstream test data (Apache-2.0)                                                                                        | Layout-level color and size inheritance.                                                                                                  |
| `SmartArt.pptx`                           | Apache POI upstream test data (Apache-2.0)                                                                                        | SmartArt fallback into a native group.                                                                                                    |
| `themes.pptx`                             | Apache POI upstream test data (Apache-2.0)                                                                                        | Seven distinct theme parts, inverted color maps, and theme overrides.                                                                     |
| `prs-notes.pptx`                          | python-pptx upstream test data (MIT)                                                                                              | Standard notes master plus a custom notes-master object loss.                                                                             |
| `strict-anchorModified.pptx`              | Open XML SDK upstream test data (MIT)                                                                                             | ISO/IEC 29500 Strict baseline rejection.                                                                                                  |
| `ph-populated-placeholders.pptx`          | python-pptx upstream test data (MIT)                                                                                              | Populated placeholder bindings across picture, clip art, table, chart, text, and SmartArt.                                                |
| `ph-unpopulated-placeholders.pptx`        | python-pptx upstream test data (MIT)                                                                                              | Unpopulated placeholder types and placeholder shape properties.                                                                           |

Upstream files are unmodified. Third-party sources and licenses are listed in
`THIRD_PARTY_NOTICES.md`. The native chart decks, the brand deck, and the layout header recovery deck are first-party
reference files created for these tests.

## `brand-master-inheritance-override.pptx` authoring steps

1. Created a 16:9 presentation (`720 x 405 pt` / `960 x 540 px` at 96 dpi) in Microsoft PowerPoint
   `16.0.17932.21140` with `Arial` major/minor theme fonts and `#1D4ED8` accent1.
2. Configured `Brand Master` with a solid `#F8FAFC` background and a non-placeholder shared textbox
   `BrandBadge` (`"ACME BRAND"`).
3. Retained two preserved custom layouts on `Brand Master`:
   - `Brand Hero` (`type="title"`, initially configured with `28pt` title and `16pt` subtitle
     placeholders).
   - `Brand Idle Content` (`type="obj"`, `26pt` title and `16pt` content placeholders,
     intentionally unused by initial slides).
4. Added Slide 1 (`Inherited Brand Slide`, layout `Brand Hero`) with title `"Inherited Brand Title"`
   without setting a local title font size, plus footer `"Confidential Brand Deck"` and slide
   number.
5. Added Slide 2 (`Explicit Override Slide`, layout `Brand Hero`) with title `"Locked Brand Title"`
   and explicitly set title font size to `32pt`, plus footer `"Confidential Brand Deck"` and slide
   number.
6. Raised `Brand Hero` title placeholder font size from `28pt` to `32pt` and saved, so both slides
   start at effective `32pt` while Slide 1 omits local `sz` and Slide 2 retains explicit
   `sz="3200"`.

Native app parity was verified in Microsoft PowerPoint `16.0.17932.21140` and WPS Presentation
`12.2.0.23196`.

## Usage contract

The external fixture scenarios import each file, generate `vanilla` and `react` sources (typechecked
in the shared batch), rebuild and validate the PPTX, then re-import the rebuilt file and assert
roundtrip equivalence. Each scenario declares its expected import diagnostics; fixture-specific
assertions cover the behaviour listed in the table above.
