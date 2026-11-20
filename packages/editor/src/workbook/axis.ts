export interface AxisOverride {
  start: number;
  end: number;
  size: number;
}

interface AxisSegment extends AxisOverride {
  offset: number;
}

interface AxisMetrics {
  sizeAt(index: number): number;
  offsetAt(index: number): number;
  total: number;
}

function pushOverride(heap: number[], index: number): void {
  let position = heap.length;
  heap.push(index);
  while (position > 0) {
    const parent = Math.floor((position - 1) / 2);
    if (heap[parent]! < index) break;
    heap[position] = heap[parent]!;
    position = parent;
  }
  heap[position] = index;
}

function popOverride(heap: number[]): void {
  const last = heap.pop();
  if (heap.length === 0 || last === undefined) return;
  let position = 0;
  while (true) {
    const left = position * 2 + 1;
    if (left >= heap.length) break;
    const right = left + 1;
    const child = right < heap.length && heap[right]! < heap[left]! ? right : left;
    if (heap[child]! > last) break;
    heap[position] = heap[child]!;
    position = child;
  }
  heap[position] = last;
}

export function createAxisMetrics(
  max: number,
  defaultSize: number,
  overrides: readonly AxisOverride[],
): AxisMetrics {
  if (overrides.every((override) => override.start === override.end)) {
    const points = [...overrides].sort((left, right) => left.start - right.start);
    const deltas = [0];
    for (const point of points) deltas.push(deltas.at(-1)! + point.size - defaultSize);
    const pointIndexAt = (index: number): number => {
      let low = 0;
      let high = points.length;
      while (low < high) {
        const middle = Math.floor((low + high) / 2);
        if (points[middle]!.start < index) low = middle + 1;
        else high = middle;
      }
      return low;
    };
    return {
      sizeAt(index) {
        if (index < 1) return 0;
        const pointIndex = pointIndexAt(index);
        const point = points[pointIndex];
        return point?.start === index ? point.size : defaultSize;
      },
      offsetAt(index) {
        if (index <= 1) return 0;
        if (index > max + 1) return max * defaultSize + deltas.at(-1)!;
        const pointIndex = pointIndexAt(index);
        return (index - 1) * defaultSize + deltas[pointIndex]!;
      },
      total: max * defaultSize + deltas.at(-1)!,
    };
  }

  const boundaries = new Set<number>([1, max + 1]);
  const starts = new Map<number, number[]>();
  for (const [index, override] of overrides.entries()) {
    boundaries.add(override.start);
    boundaries.add(override.end + 1);
    const atStart = starts.get(override.start) ?? [];
    atStart.push(index);
    starts.set(override.start, atStart);
  }
  const points = [...boundaries].sort((left, right) => left - right);
  const segments: AxisSegment[] = [];
  const active: number[] = [];
  let offset = 0;
  for (let index = 0; index < points.length - 1; index += 1) {
    const start = points[index]!;
    const end = points[index + 1]! - 1;
    for (const overrideIndex of starts.get(start) ?? []) pushOverride(active, overrideIndex);
    while (active.length > 0 && overrides[active[0]!]!.end < start) popOverride(active);
    const override = active.length > 0 ? overrides[active[0]!] : undefined;
    const size = override?.size ?? defaultSize;
    segments.push({ start, end, size, offset });
    offset += (end - start + 1) * size;
  }
  const segmentAt = (index: number): AxisSegment => {
    let low = 0;
    let high = segments.length - 1;
    while (low <= high) {
      const middle = Math.floor((low + high) / 2);
      const segment = segments[middle]!;
      if (index < segment.start) high = middle - 1;
      else if (index > segment.end) low = middle + 1;
      else return segment;
    }
    return index < 1 ? segments[0]! : segments[segments.length - 1]!;
  };
  return {
    sizeAt(index) {
      return index < 1 ? 0 : index > max ? defaultSize : segmentAt(index).size;
    },
    offsetAt(index) {
      if (index <= 1) return 0;
      if (index > max) return offset;
      const segment = segmentAt(index);
      return segment.offset + (index - segment.start) * segment.size;
    },
    total: offset,
  };
}
