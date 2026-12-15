/** A bounded least-recently-used map. A read promotes its entry; an insert
 *  evicts from the front until the entries' total weight fits the budget. */
export class LruCache<K, V> {
  private readonly entries = new Map<K, { value: V; weight: number }>();
  private weight = 0;

  constructor(private readonly budget: number) {}

  get(key: K): V | undefined {
    const entry = this.entries.get(key);
    if (entry === undefined) return undefined;
    this.entries.delete(key);
    this.entries.set(key, entry);
    return entry.value;
  }

  set(key: K, value: V, weight = 1): void {
    const previous = this.entries.get(key);
    if (previous) this.weight -= previous.weight;
    this.entries.delete(key);
    // An entry that cannot fit alone is never stored: keeping it would
    // evict everything else and then itself.
    if (weight > this.budget) return;
    this.entries.set(key, { value, weight });
    this.weight += weight;
    for (const [oldest, evicted] of this.entries) {
      if (this.weight <= this.budget) break;
      this.entries.delete(oldest);
      this.weight -= evicted.weight;
    }
  }

  clear(): void {
    this.entries.clear();
    this.weight = 0;
  }
}
