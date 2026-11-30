export const EMU_PER_PX = 9525;

/** Converts DrawingML English Metric Units (EMU) to logical pixels (96 DPI). */
export function emuToPx(emu: number): number {
  return emu / EMU_PER_PX;
}

export function pxToEmu(value: number): number {
  return Math.round(value * EMU_PER_PX);
}
