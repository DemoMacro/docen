import SSF from "ssf";

export function builtInNumberFormat(id: number): string | undefined {
  return SSF.get_table()[id];
}

export function formatCellValue(
  value: number | boolean | Date,
  format?: string,
  date1904 = false,
): string {
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (value instanceof Date && !Number.isFinite(value.getTime())) return "#VALUE!";
  if (!format || format === "General")
    return value instanceof Date ? value.toISOString().slice(0, 10) : String(value);
  let serial = value;
  if (value instanceof Date) {
    const timestamp = value.getTime();
    const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 31);
    serial = (timestamp - epoch) / 86_400_000;
    if (!date1904 && timestamp >= Date.UTC(1900, 2, 1)) serial++;
  }
  try {
    return SSF.format(format, serial, { date1904 });
  } catch {
    return String(serial);
  }
}
