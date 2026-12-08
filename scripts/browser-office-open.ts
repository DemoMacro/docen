export const officeOpenPackages = [
  "@office-open/core",
  "@office-open/docx",
  "@office-open/formula",
  "@office-open/pptx",
  "@office-open/xlsx",
  "office-open",
] as const;

export function browserOfficeOpenSource(code: string, id: string): string | undefined {
  if (!id.includes("office-open")) return undefined;
  const nativeZlibImport =
    /await import\(\[\s*["']node["']\s*,\s*["']zlib["']\s*\]\.join\(["']:["']\)\)/g;
  const browserCode = code.replace(nativeZlibImport, "await Promise.resolve({})");
  return browserCode === code ? undefined : browserCode;
}

export function browserOfficeOpenPlugin(): {
  name: string;
  transform(code: string, id: string): string | undefined;
} {
  return {
    name: "docen-browser-office-open",
    transform: browserOfficeOpenSource,
  };
}
