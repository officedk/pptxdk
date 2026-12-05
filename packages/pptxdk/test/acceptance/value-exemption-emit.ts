import { emit, type EmitOptions, type Resolution } from "@officedk/pptxdk";

/**
 * Runner-layer support for the value coverage check. Emits a resolution and returns only the
 * package bytes so the coverage checker can compare two author variants without introducing a
 * second BuildResult or EmitResult exit in test code.
 */
export async function emitVerificationPackage(
  resolution: Resolution,
  options?: EmitOptions,
): Promise<Uint8Array> {
  const result = await emit(resolution, options);
  return result.pptx;
}
