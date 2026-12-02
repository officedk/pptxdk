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
  ],
});
