import { isEncryptedContainer, parseArchive } from "@office-open/core/opc";

export type OracleFormat = "docx" | "pptx";

export type OraclePackageStatus =
  | "valid"
  | "encrypted"
  | "invalid-zip"
  | "invalid-cfb"
  | "truncated-xml"
  | "invalid-package";

export interface OraclePackageReview {
  status: Exclude<OraclePackageStatus, "valid"> | "valid";
  reason?: string;
  primaryPart?: string;
}

const FALLBACK_PARTS = {
  docx: "word/document.xml",
  pptx: "ppt/presentation.xml",
} as const;

const PRIMARY_PART_ROOTS = {
  docx: "document",
  pptx: "presentation",
} as const;

export function classifyPackageFailure(
  error: unknown,
): Exclude<OraclePackageStatus, "valid" | "encrypted"> {
  const message = String(error).toLowerCase();
  if (message.includes("crc")) return "invalid-zip";
  if (message.includes("invalid zip data") || message.includes("end of central directory"))
    return "invalid-zip";
  if (message.includes("literal/lengths") || message.includes("invalid stored block"))
    return "invalid-zip";
  if (message.includes("cfb") || message.includes("compound file")) return "invalid-cfb";
  if (message.includes("unexpected end") || message.includes("unterminated"))
    return "truncated-xml";
  return "invalid-package";
}

function primaryPackagePart(
  archive: ReturnType<typeof parseArchive>,
  format: OracleFormat,
): string {
  const relationships = archive.get("_rels/.rels");
  for (const relationship of relationships?.elements ?? []) {
    if (relationship.name !== "Relationship") continue;
    if (!String(relationship.attributes?.Type ?? "").endsWith("/officeDocument")) continue;
    if (relationship.attributes?.TargetMode === "External") continue;
    const target = String(relationship.attributes?.Target ?? "");
    if (!target) continue;
    const resolved = target.startsWith("/") ? target.slice(1) : target.replaceAll("\\", "/");
    if (archive.get(resolved)) return resolved;
  }
  const fallback = FALLBACK_PARTS[format];
  if (archive.get(fallback)) return fallback;
  throw new Error(`${fallback} package primary part not found`);
}

function validatePrimaryPackagePart(
  archive: ReturnType<typeof parseArchive>,
  format: OracleFormat,
): string {
  const decoder = new TextDecoder();
  for (const partPath of archive.keys()) {
    if (!/\.xml$|\.rels$/i.test(partPath)) continue;
    const raw = archive.getRaw(partPath);
    if (raw !== undefined && /<!DOCTYPE/i.test(decoder.decode(raw.slice(0, 1024)))) {
      throw new Error(`${partPath} must not contain a DOCTYPE declaration`);
    }
    const root = archive.get(partPath);
    if (!root) throw new Error(`${partPath} package part has no XML root`);
    if (partPath.toLowerCase().endsWith(".rels")) {
      if (root.name !== "Relationships") {
        throw new Error(`${partPath} relationships part has an invalid root`);
      }
      for (const relationship of root.elements ?? []) {
        if (relationship.name !== "Relationship") continue;
        for (const attribute of ["Id", "Type", "Target"] as const) {
          if (!relationship.attributes?.[attribute]) {
            throw new Error(`${partPath} relationship is missing ${attribute}`);
          }
        }
      }
    }
  }
  const partPath = primaryPackagePart(archive, format);
  const rootName = archive.get(partPath)?.name?.split(":").pop();
  if (rootName !== PRIMARY_PART_ROOTS[format]) {
    throw new Error(`${partPath} primary part is not a ${format} document`);
  }
  return partPath;
}

export function reviewOraclePackage(source: Uint8Array, format: OracleFormat): OraclePackageReview {
  if (isEncryptedContainer(source)) return { status: "encrypted" };
  try {
    return {
      status: "valid",
      primaryPart: validatePrimaryPackagePart(parseArchive(source), format),
    };
  } catch (error) {
    return {
      status: classifyPackageFailure(error),
      reason: String(error).slice(0, 240),
    };
  }
}
