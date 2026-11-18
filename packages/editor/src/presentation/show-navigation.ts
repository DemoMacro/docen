import type { SlideOptions } from "@docen/pptx";

export function visibleSlideAt(
  slides: readonly SlideOptions[],
  from: number,
  to: number,
  index: number,
  direction: 1 | -1,
): number | undefined {
  const start = Math.max(0, from);
  const end = Math.min(slides.length - 1, to);
  const requested = Math.max(start, Math.min(end, index));
  for (let current = requested; current >= start && current <= end; current += direction) {
    if (slides[current]?.hidden !== true) return current;
  }
  for (
    let current = requested - direction;
    current >= start && current <= end;
    current -= direction
  ) {
    if (slides[current]?.hidden !== true) return current;
  }
  return undefined;
}

export function hasVisibleSlideAfter(
  slides: readonly SlideOptions[],
  index: number,
  end: number,
): boolean {
  for (let current = index + 1; current <= Math.min(end, slides.length - 1); current++) {
    if (slides[current]?.hidden !== true) return true;
  }
  return false;
}
