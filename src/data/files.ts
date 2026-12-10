import { SITE_PATH, downloadFile, uploadToFolder } from "@/lib/sharepoint-rest";
import { logConnectorFailure } from "@/lib/connector-safety";

/** Folder (inside the site) that holds the uploaded due-diligence files. */
const FOLDER = "/Shared Documents/EUDR-documenten";
export const MAX_FILE = 25 * 1024 * 1024;

const safe = (n: string) => n.replace(/[\\/:*?"<>|#%~&{}]+/g, "_").replace(/\s+/g, " ").trim().slice(-120) || "bestand";

/** Uploads a file to the document library; returns the SharePoint file id. */
export async function uploadFile(file: File): Promise<{ id: string; path: string } | null> {
  const bytes = new Uint8Array(await file.arrayBuffer());
  const stamp = new Date().toISOString().replace(/[-:T]/g, "").slice(0, 14);
  try {
    return await uploadToFolder(`${SITE_PATH}${FOLDER}`, `${stamp}_${safe(file.name)}`, bytes);
  } catch (error) {
    logConnectorFailure("SharePoint file upload", "action", error);
    return null;
  }
}

function b64ToBytes(s: string): Uint8Array | null {
  try { const bin = atob(s.replace(/^data:[^,]*,/, "")); const out = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i); return out; } catch { return null; }
}
/** Normalises the connector's file-content payload to bytes. */
export function toBytes(v: unknown): Uint8Array | null {
  if (v instanceof Uint8Array) return v;
  if (v instanceof ArrayBuffer) return new Uint8Array(v);
  if (ArrayBuffer.isView(v)) return new Uint8Array(v.buffer, v.byteOffset, v.byteLength);
  if (v && typeof v === "object" && typeof (v as { $content?: unknown }).$content === "string") return b64ToBytes((v as { $content: string }).$content);
  if (typeof v === "string") return b64ToBytes(v);
  return null;
}
/** Raw file content (unconverted) for the viewer, or null on failure. */
export async function readFile(id: string): Promise<unknown> {
  try {
    return await downloadFile(id);
  } catch (error) {
    logConnectorFailure("SharePoint file download", "action", error);
    return null;
  }
}
export const kindOf = (name: string) => {
  const ext = name.split(".").pop()?.toLowerCase() ?? "";
  return ext === "pdf" ? "pdf" : ["jpg", "jpeg", "png"].includes(ext) ? "img" : ["json", "geojson"].includes(ext) ? "json" : "other";
};
