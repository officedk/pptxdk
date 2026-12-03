import { defineConfig } from "oxlint";

export default defineConfig({
  categories: { correctness: "error", suspicious: "warn" },
  rules: {
    "typescript/switch-exhaustiveness-check": [
      "error",
      {
        allowDefaultCaseForExhaustiveSwitch: false,
        considerDefaultExhaustiveForUnions: false,
      },
    ],
    "unicorn/no-useless-switch-case": "error",
    "typescript/consistent-return": "error",
  },
  overrides: [
    { files: ["**/src/index.ts"], rules: { "unicorn/no-empty-file": "off" } },
    {
      files: ["**/src/**"],
      rules: { "typescript/no-require-imports": "error" },
    },
    {
      files: ["**/packages/core/src/**"],
      rules: {
        "typescript/consistent-type-imports": [
          "error",
          { disallowTypeAnnotations: true },
        ],
      },
    },
    {
      files: ["**/src/**/test/**"],
      rules: {
        "typescript/no-require-imports": "off",
        "typescript/consistent-type-imports": "off",
      },
    },
    {
      files: [
        "**/packages/core/src/**",
        "**/packages/react/src/**",
        "**/packages/preview/src/**",
        "**/packages/pptxdk/src/**",
      ],
      excludeFiles: [
        "**/src/**/test/**",
        "**/src/**/fixtures/**",
        "**/packages/pptxdk/src/node.ts",
        "**/packages/pptxdk/src/cli.ts",
        "**/packages/pptxdk/src/cli-commands.ts",
        "**/packages/pptxdk/src/bundled-fonts.ts",
        "**/packages/pptxdk/src/system-fonts.ts",
        "**/packages/pptxdk/src/system-fonts/**",
        "**/packages/pptxdk/src/source-placement.ts",
      ],
      plugins: ["eslint", "typescript", "unicorn", "oxc", "import"],
      rules: {
        "import/no-nodejs-modules": "error",
        "eslint/no-restricted-globals": ["error", "Buffer", "process"],
      },
    },
  ],
});
