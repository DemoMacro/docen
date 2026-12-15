import { describe, expect, it } from "vitest";

import { LruCache } from "./lru";

describe("LruCache", () => {
  it("evicts the least recently used entry once the budget is spent", () => {
    const cache = new LruCache<string, number>(3);
    cache.set("a", 1);
    cache.set("b", 2);
    cache.set("c", 3);
    expect(cache.get("a")).toBe(1);
    cache.set("d", 4);
    expect(cache.get("b")).toBeUndefined();
    expect([cache.get("a"), cache.get("c"), cache.get("d")]).toEqual([1, 3, 4]);
  });

  it("weighs entries so the total stays under the budget", () => {
    const cache = new LruCache<string, string>(10);
    cache.set("a", "aaaa", 4);
    cache.set("b", "bbbbbb", 6);
    cache.set("c", "cc", 2);
    expect(cache.get("a")).toBeUndefined();
    expect([cache.get("b"), cache.get("c")]).toEqual(["bbbbbb", "cc"]);
  });

  it("drops an entry heavier than the whole budget", () => {
    const cache = new LruCache<string, string>(10);
    cache.set("a", "a", 1);
    cache.set("huge", "huge", 11);
    expect(cache.get("huge")).toBeUndefined();
    expect(cache.get("a")).toBe("a");
  });

  it("replaces a key without counting its weight twice", () => {
    const cache = new LruCache<string, string>(10);
    cache.set("a", "aaaa", 4);
    cache.set("a", "aa", 2);
    cache.set("b", "bbbbbb", 6);
    cache.set("c", "cc", 2);
    expect([cache.get("a"), cache.get("b"), cache.get("c")]).toEqual(["aa", "bbbbbb", "cc"]);
  });

  it("clears every entry", () => {
    const cache = new LruCache<string, number>(10);
    cache.set("a", 1);
    cache.clear();
    cache.set("b", 2, 10);
    expect([cache.get("a"), cache.get("b")]).toEqual([undefined, 2]);
  });
});
