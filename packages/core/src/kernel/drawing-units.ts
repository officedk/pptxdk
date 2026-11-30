export const EMU_PER_PX = 9525;

/** Converts DrawingML English Metric Units (EMU) to logical pixels (96 DPI). */
export function emuToPx(emu: number): number {
  return emu / EMU_PER_PX;
}

export function pxToEmu(value: number): number {
  return Math.round(value * EMU_PER_PX);
}

/** Rounds paragraph margins and indents to the nearest EMU, with ties away from zero. */
export function paragraphIndentToEmu(px: number): number {
  return Math.sign(px) * pxToEmu(Math.abs(px));
}
