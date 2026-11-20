import type { MetafileMember, SourceCrop } from "../member";
import { carrierDrafts } from "./carrier";
import { finalize } from "./finalize";
import { embeddedEmfStream, isEmfStream } from "./stream";

/**
 * Replay a dual-mode WMF's embedded EMF+ stream into drawing members sized to
 * the display box. Returns undefined when there is nothing to replay: no
 * usable stream, no drawable output, or degenerate geometry.
 *
 * The Office exporter emits an object definition immediately before each call
 * that uses it, so draws take paint state from the most recently defined
 * brush/pen while the record's ObjectId selects the path being drawn (slot ids
 * pair up exactly that way across the corpus).
 */
export function emfPlusMembers(
  bytes: Uint8Array,
  boxW: number,
  boxH: number,
  crop?: SourceCrop,
): MetafileMember[] | undefined {
  const embedded = embeddedEmfStream(bytes);
  const direct = !embedded && isEmfStream(bytes);
  const emf = embedded ?? (direct ? bytes : undefined);
  if (!emf) return undefined;
  const drafts = carrierDrafts(emf, undefined, 0);
  if (!drafts.length) return undefined;
  // Standalone EMF GDI records use device coordinates from rclBounds. WMFC
  // carriers use rclFrame for the embedded EMF+ device mapping.
  let frame: { x: number; y: number; w: number; h: number } | undefined;
  if (emf.length >= 40) {
    const v = new DataView(emf.buffer, emf.byteOffset, emf.byteLength);
    if (v.getUint32(0, true) === 1 && v.getUint32(4, true) >= 88) {
      const bounds = direct ? 8 : 24;
      const scale = direct ? 1 : 96 / 2540;
      const l = v.getInt32(bounds, true) * scale,
        t = v.getInt32(bounds + 4, true) * scale,
        r = v.getInt32(bounds + 8, true) * scale,
        b = v.getInt32(bounds + 12, true) * scale;
      if (r > l && b > t) frame = { x: l, y: t, w: r - l, h: b - t };
    }
  }
  return finalize(drafts, boxW, boxH, frame, crop);
}
