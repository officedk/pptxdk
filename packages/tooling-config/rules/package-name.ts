/** Normalize a DefinitelyTyped package name such as `@types/scope__pkg` to its runtime package name. */
export function runtimePackage(name: string): string {
  // DefinitelyTyped encodes a scoped dependency as @types/scope__package.
  return name.startsWith("@types/")
    ? name.slice(7).replace(/^([^/]+?)__/u, "@$1/")
    : name;
}
