export function logicalScrollOffset(
  physicalOffset: number,
  physicalExtent: number,
  physicalViewport: number,
  logicalExtent: number,
  logicalViewport: number,
): number {
  const physicalRange = Math.max(0, physicalExtent - physicalViewport);
  const logicalRange = Math.max(0, logicalExtent - logicalViewport);
  if (physicalRange === 0 || logicalRange === 0) return 0;
  return (Math.min(physicalRange, Math.max(0, physicalOffset)) / physicalRange) * logicalRange;
}

export function physicalScrollOffset(
  logicalOffset: number,
  physicalExtent: number,
  physicalViewport: number,
  logicalExtent: number,
  logicalViewport: number,
): number {
  const physicalRange = Math.max(0, physicalExtent - physicalViewport);
  const logicalRange = Math.max(0, logicalExtent - logicalViewport);
  if (physicalRange === 0 || logicalRange === 0) return 0;
  return (Math.min(logicalRange, Math.max(0, logicalOffset)) / logicalRange) * physicalRange;
}
