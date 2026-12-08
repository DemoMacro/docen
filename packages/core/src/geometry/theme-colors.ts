import type { ColorSchemeOptions } from "@office-open/core/theme";

export type ThemeColors = Partial<Record<Exclude<keyof ColorSchemeOptions, "name">, string>>;

export const SCHEME_SLOTS = [
  "dark1",
  "light1",
  "dark2",
  "light2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
] as const satisfies readonly (keyof ThemeColors)[];

export function schemeTokenOf(
  token: string,
  theme: ThemeColors | undefined,
  fallback: string,
): string {
  const slot = token
    .replace(/^(dk1|tx1)$/i, "dark1")
    .replace(/^(lt1|bg1)$/i, "light1")
    .replace(/^(dk2|tx2)$/i, "dark2")
    .replace(/^(lt2|bg2)$/i, "light2");
  return (theme?.[slot as keyof ThemeColors] ?? fallback).replace("#", "").toUpperCase();
}
