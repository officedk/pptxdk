import {
  assertCondition,
  runAbortSignalScenario,
  runBitmapsSvgPreviewScenario,
  runHttpFontProviderScenario,
  runImportCodegenWebScenario,
  runMissingFontDiagnosticScenario,
  runVariableFontScenario,
  type WorkerRequest,
  type WorkerResponse,
  type WorkerScenarioName,
} from "./chromium-scenarios.ts";

async function runWorkerScenario(
  scenario: WorkerScenarioName,
): Promise<unknown> {
  assertCondition(
    typeof WorkerGlobalScope !== "undefined" &&
      self instanceof WorkerGlobalScope &&
      !("document" in globalThis),
    "Expected test scenario to execute inside a real DedicatedWorkerGlobalScope",
  );

  switch (scenario) {
    case "variable-font":
      return runVariableFontScenario();
    case "bitmaps-svg":
      return runBitmapsSvgPreviewScenario();
    case "http-font-provider":
      return runHttpFontProviderScenario();
    case "missing-font":
      return runMissingFontDiagnosticScenario();
    case "import-codegen-web":
      return runImportCodegenWebScenario();
    case "abort-signal":
      await runAbortSignalScenario();
      return { aborted: true };
  }
  const exhaustive: never = scenario;
  throw new Error(`Unsupported worker scenario: ${String(exhaustive)}`);
}

self.addEventListener("message", (event: MessageEvent<WorkerRequest>) => {
  const { id, scenario } = event.data;
  void runWorkerScenario(scenario).then(
    (result) => {
      try {
        const response: WorkerResponse = { id, ok: true, result };
        self.postMessage(response);
      } catch (postError) {
        const message =
          postError instanceof Error
            ? (postError.stack ?? postError.message)
            : String(postError);
        self.postMessage({ id, ok: false, error: message });
      }
    },
    (error: unknown) => {
      const message =
        error instanceof Error ? (error.stack ?? error.message) : String(error);
      const response: WorkerResponse = { id, ok: false, error: message };
      self.postMessage(response);
    },
  );
});

// Notify the main thread once top-level module evaluation and listener registration complete.
self.postMessage({ id: 0, ok: true, result: "ready" } satisfies WorkerResponse);
