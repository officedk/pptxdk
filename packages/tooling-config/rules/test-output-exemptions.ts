import type { VerificationExemption } from "./verification-files.ts";

/**
 * Modules that must call the public build or emit stage even though they are not the capability
 * scenario runner. Each entry proves a responsibility of its own layer and does not inspect the
 * generated PPTX content; file-level exceptions keep the production exit visible to reviewers.
 */
export const testOutputExemptions: readonly VerificationExemption[] = [
  {
    file: "packages/pptxdk/test/generative/stage-options.test.ts",
    reason:
      "Stage option surface gate: routes every extracted public Options type through its real public entry point; generated PPTX and PNG bytes are only checked for stage behavior, never inspected.",
  },
  {
    file: "packages/pptxdk/test/generative/oracle-runner.ts",
    reason:
      "Generative property oracle runner: executes the total-function binary contract (emit, validatePptx, paint, and pure-file roundtrip) and byte-diff perturbation checks without inspecting business XML semantics.",
  },
  {
    file: "packages/pptxdk/scripts/check-external-corpus.ts",
    reason:
      "External corpus gate: imports, re-resolves, emits, paints, and validates corpus decks to prove compatibility; it verifies shipped bytes only through validatePptx and stage reports.",
  },
  {
    file: "packages/pptxdk/test/acceptance/acceptance-runner.ts",
    reason:
      "Capability scenario runner: the single test module that builds, emits, validates, paints, round-trips, and generates source for every capability scenario.",
  },
  {
    file: "packages/pptxdk/test/acceptance/value-exemption-emit.ts",
    reason:
      "Runner-layer support: emits comparison packages for the value coverage check that proves 'does not affect output' exemptions.",
  },
  {
    file: "packages/pptxdk/test/cli/cli.test.ts",
    reason:
      "CLI behavior: proves process arguments, exit codes, and structured output; generated PPTX content is not inspected.",
  },
  {
    file: "packages/pptxdk/test/cli/scenarios.test.ts",
    reason:
      "CLI behavior: proves the scenario command line through the real CLI writer without inspecting PPTX content.",
  },
  {
    file: "packages/pptxdk/test/cli/codegen-error.test.ts",
    reason:
      "CLI error mapping: constructs input for codegen failure paths and does not inspect the produced package.",
  },
  {
    file: "packages/pptxdk/test/browser/chromium-scenarios.ts",
    reason:
      "Chromium gate: browser host behavior, worker limits, fonts, and cancellation require real build and emit calls; shipped bytes are not inspected.",
  },
  {
    file: "packages/pptxdk/test/browser/chromium-host.test.tsx",
    reason:
      "Chromium gate: proves the browser host build path and worker transport; shipped bytes are not inspected.",
  },
  {
    file: "packages/pptxdk/scripts/consumer/verify.ts",
    reason:
      "Packaged consumer acceptance: builds and previews both installed authoring entries; generated PPTX bytes are only checked for non-empty output.",
  },
  {
    file: "packages/pptxdk/scripts/consumer/default-fonts.ts",
    reason:
      "Packaged consumer acceptance: proves bundled font resolution and host rasterization from the packed artifact; generated PPTX content is not inspected.",
  },
  {
    file: "packages/pptxdk/scripts/consumer/extension.ts",
    reason:
      "Packaged consumer acceptance: proves the packed artifact's extension and codegen entry behavior; emitted bytes are only checked for non-empty output.",
  },
  {
    file: "packages/pptxdk/scripts/consumer/root-isolation.ts",
    reason:
      "Packaged consumer acceptance: proves the packed artifact's root entry isolation and on-demand loading; generated content is not inspected.",
  },
  {
    file: "packages/pptxdk/scripts/consumer/selection.ts",
    reason:
      "Packaged consumer acceptance: proves capability selection and trimmed build behavior from the packed artifact without inspecting PPTX content.",
  },
  {
    file: "packages/pptxdk/scripts/consumer/windows-fonts.ts",
    reason:
      "Packaged consumer acceptance: proves installed Windows system-font discovery and non-embeddable rejection from the packed artifact; PPTX content is not inspected.",
  },
  {
    file: "examples/aether-link/test/aether-link.test.tsx",
    reason:
      "Whole example deck: the deliverable is the composed deck, so the test must build it; capability content is verified elsewhere.",
  },
  {
    file: "examples/deepseek-systems/test/deepseek-systems.test.tsx",
    reason:
      "Whole example deck: the deliverable is the composed deck, so the test must build it; capability content is verified elsewhere.",
  },
  {
    file: "packages/pptxdk/test/async-build.test.tsx",
    reason:
      "Async public stage contract: cancellation, React commit ordering, and resource cleanup are observed through build and a single emit fixture; PPTX content is not inspected.",
  },
  {
    file: "packages/pptxdk/test/resolve-emit-paint.test.tsx",
    reason:
      "Public resolve, emit, and paint contract: target validation, font embedding gates, and stage boundaries are observable only through the real stages; PPTX content is not inspected.",
  },
  {
    file: "packages/pptxdk/test/stage-schemas.test.ts",
    reason:
      "Public stage option schemas: emit is called only to exercise option validation and typed rejection paths; PPTX content is not inspected.",
  },
  {
    file: "packages/pptxdk/test/typed-stage-errors.test.tsx",
    reason:
      "Public typed stage errors: emit failures, diagnostics, and entry parity require the real emit stage; PPTX content is not inspected.",
  },
  {
    file: "packages/pptxdk/test/direct-locators-and-geometry.test.tsx",
    reason:
      "Public locator contract: BuildResult resources and EmitResult shape are part of the public API surface; PPTX content is not inspected.",
  },
  {
    file: "packages/pptxdk/test/node-source.test.ts",
    reason:
      "Node source entry contract: buildFromSource report parity and source-load failures are public behavior; PPTX content is not inspected.",
  },
  {
    file: "packages/pptxdk/test/conditional-corpus.test.ts",
    reason:
      "Conditional corpus input: builds one valid deck to feed the external corpus command, whose own report verifies the corpus.",
  },
  {
    file: "packages/pptxdk/test/module-isolation.test.ts",
    reason:
      "Module isolation gate: produces a sample package for child-process import isolation checks; its content is not inspected.",
  },
];
