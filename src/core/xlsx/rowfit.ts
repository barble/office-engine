/** How tall a row that says no height grows to show its turned text: the grid (`XlsxView`) and the printed pages share it. */

/** the tallest a row grows to show its text (Excel's limit: 409 pt) */
export const MAX_FIT_ROW = 545

/**
 * Height in px a row needs to show a line of text turned by `rot` degrees (255: stacked, a letter per line): the
 * text's `width` px and `chars` characters, in a font of `size` px (the line is 1.2 of it).
 */
export function rotatedRowHeight(width: number, chars: number, size: number, rot: number): number {
  const line = size * 1.2
  if (rot === 255) return Math.ceil(chars * line) + 3
  const a = (Math.min(90, Math.abs(rot)) * Math.PI) / 180
  return Math.ceil(width * Math.sin(a) + line * Math.cos(a)) + 3
}
