const FONT_STEPS = [12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

export function stepFontSize(size: number, grow: boolean, maximum: number): number {
  if (grow && size < 12) return Math.min(size + 1, 12);
  if (grow) return FONT_STEPS.find((step) => step > size) ?? Math.min(maximum, size + 10);
  if (size > 72) return Math.max(72, size - 10);
  return FONT_STEPS.findLast((step) => step < size) ?? Math.max(1, size - 1);
}
