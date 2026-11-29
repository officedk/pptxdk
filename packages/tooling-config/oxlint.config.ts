import { fileURLToPath } from "node:url";

import { defineConfig, type OxlintOverride } from "oxlint";

const coreGroups = [
  "./packages/core/src",
  "packages/core/src",
  "**/packages/core/src",
];
const coreFiles = (scope: string) =>
  coreGroups.map((root) => `${root}/${scope}/**`);

const validation = {
  group: ["@pptxdk/validation", "@pptxdk/validation/**"],
  message: "File validation is for testing only.",
};

const foreignCoreEntry = {
  group: ["@pptxdk/core", "@pptxdk/core/**", "#/index.ts"],
  message: "Use an import from the allowed core layer.",
};

const upwardPath = {
  regex: String.raw`(^|/)\.\.(/|$)`,
  message:
    "Use a package-local alias for dependencies outside the current directory.",
};

const stagePaths = ["emit", "import", "codegen"];
const coreLayers = [...stagePaths, "capabilities", "document"];
const layerImport = (layers: readonly string[]) => ({
  group: layers.map((layer) => `#/${layer}/**`),
  message: "Core engine layers must depend only on the layers below them.",
});

const capabilityPaths = {
  group: ["#/capabilities/**", "!#/capabilities/shared/**", "#chart/**"],
  message: "Use shared capability services for cross-capability dependencies.",
};

const adapterPackages = {
  group: [
    "@pptxdk/preview",
    "@pptxdk/preview/**",
    "@pptxdk/react",
    "@pptxdk/react/**",
    "@officedk/pptxdk",
    "@officedk/pptxdk/**",
    "react",
    "react/**",
  ],
  message:
    "Core production code cannot depend on the SDK or renderer adapters.",
};

type Pattern =
  | { group: string[]; message: string }
  | { regex: string; message: string };

function layerRules(files: string[], patterns: Pattern[]): OxlintOverride {
  return {
    files,
    rules: {
      "no-restricted-imports": [
        "error",
        {
          patterns: [
            validation,
            foreignCoreEntry,
            upwardPath,
            adapterPackages,
            ...patterns,
          ],
        },
      ],
      "pptxdk/quote-static-import": "error",
      "typescript/no-require-imports": "error",
      "typescript/consistent-type-imports": [
        "error",
        { disallowTypeAnnotations: true },
      ],
    },
  };
}

export default defineConfig({
  categories: { correctness: "error", suspicious: "warn" },
  rules: {
    "typescript/consistent-return": "error",
  },
  jsPlugins: [
    fileURLToPath(
      new URL("./scripts/oxlint/static-imports.ts", import.meta.url),
    ),
  ],
  overrides: [
    { files: ["**/src/index.ts"], rules: { "unicorn/no-empty-file": "off" } },
    {
      files: ["**/src/**"],
      rules: {
        "no-restricted-imports": ["error", { patterns: [validation] }],
        "pptxdk/quote-static-import": "error",
        "typescript/no-require-imports": "error",
      },
    },
    layerRules(
      coreGroups.map((root) => `${root}/index.ts`),
      [],
    ),
    layerRules(coreFiles("document"), []),
    layerRules(coreFiles("kernel"), [
      layerImport(coreLayers),
      {
        group: ["#chart/**"],
        message: "The chart alias is for the chart capability only.",
      },
    ]),
    ...stagePaths.map((stage) =>
      layerRules(coreFiles(stage), [
        layerImport(coreLayers.filter((layer) => layer !== stage)),
        {
          group: ["#chart/**"],
          message: "The chart alias is for the chart capability only.",
        },
      ]),
    ),
    layerRules(coreFiles("capabilities"), [
      layerImport([...stagePaths, "document"]),
      capabilityPaths,
    ]),
    layerRules(coreFiles("capabilities/chart"), [
      layerImport([...stagePaths, "document"]),
      {
        ...capabilityPaths,
        group: ["#/capabilities/**", "!#/capabilities/shared/**"],
      },
    ]),
    {
      files: ["**/src/**/test/**"],
      rules: {
        "no-restricted-imports": "off",
        "pptxdk/quote-static-import": "off",
        "typescript/no-require-imports": "off",
        "typescript/consistent-type-imports": "off",
      },
    },
  ],
});
