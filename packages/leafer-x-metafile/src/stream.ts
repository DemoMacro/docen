/** A decoded WMF wrapper: the standard stream and its record offset. */
export interface WmfStream {
  view: DataView;
  recordsStart: number;
}

/** Decode either a placeable WMF or its bare 18-byte standard stream. */
export function wmfStream(bytes: Uint8Array): WmfStream | undefined {
  if (bytes.length < 18) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(0, true) === 0x9ac6cdd7) {
    if (bytes.length < 26) return undefined;
    if (view.getUint16(22, true) !== 1 || view.getUint16(24, true) !== 9) return undefined;
    return { view, recordsStart: 40 };
  }
  if (view.getUint16(0, true) !== 1 || view.getUint16(2, true) !== 9) return undefined;
  return { view, recordsStart: 18 };
}
