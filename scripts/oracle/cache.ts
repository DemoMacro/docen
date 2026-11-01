import { createHash } from "node:crypto";

export type CacheValue = string | Uint8Array;

export function cacheFingerprint(scope: string, values: readonly CacheValue[]): string {
  const hash = createHash("sha256").update(`${scope}\0`);
  for (const value of values) hash.update(value);
  return hash.digest("hex");
}
