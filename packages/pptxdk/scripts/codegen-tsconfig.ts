import type { CodegenRuntime } from "@officedk/pptxdk";

/**
 * Builds the canonical strict `tsconfig.json` used to typecheck generated `vanilla`
 * (`deck.ts`) and `react` (`deck.tsx`) outputs across acceptance tests, helper checks,
 * and the external corpus runner.
 */
export function createGeneratedSourceTsconfig(runtime: CodegenRuntime): string {
  const runtimeOptions =
    runtime === "web"
      ? {
          lib: ["es2024", "dom"],
          types: [] as string[],
          module: "esnext",
          moduleResolution: "bundler",
        }
      : {
          module: "nodenext",
          moduleResolution: "nodenext",
          types: ["node"],
        };
  return JSON.stringify({
    compilerOptions: {
      target: "es2024",
      ...runtimeOptions,
      allowImportingTsExtensions: true,
      jsx: "react-jsx",
      jsxImportSource: "react",
      strict: true,
      exactOptionalPropertyTypes: true,
      noUncheckedIndexedAccess: true,
      verbatimModuleSyntax: true,
      noEmit: true,
      skipLibCheck: false,
    },
    include: ["cases/**/*.ts", "cases/**/*.tsx"],
  });
}
