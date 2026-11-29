// Minimal ambient stub for harfbuzzjs/dist/index.d.mts, which references EmscriptenModule without depending on @types/emscripten.
declare global {
  interface EmscriptenModule {}
}

// oxlint-disable-next-line unicorn/require-module-specifiers -- Keeps this .d.ts file a module so declare global is valid.
export {};
