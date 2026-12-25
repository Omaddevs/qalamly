// Pictures cut to their box before they go into PowerPoint: the box's shape, no stretching, at most
// 1600 px across (sharp on a full-width slide, light enough to send through Office).

import { toBase64 } from "../../../modules/chat/attachments";
import type { PictureData } from "./build";
import { coverCrop } from "./text";

const MAX_SIDE = 1600;

/** A picture (a downloaded or picked file) cut to a box of this shape, as JPEG. */
export async function cutPicture(source: Blob, boxW: number, boxH: number, credit?: string): Promise<PictureData & { preview: string }> {
  const bmp = await createImageBitmap(source);
  try {
    const crop = coverCrop(bmp.width, bmp.height, boxW > 0 ? boxW : bmp.width, boxH > 0 ? boxH : bmp.height);
    const scale = Math.min(1, MAX_SIDE / Math.max(crop.sw, crop.sh));
    const canvas = document.createElement("canvas");
    canvas.width = Math.max(1, Math.round(crop.sw * scale));
    canvas.height = Math.max(1, Math.round(crop.sh * scale));
    const ctx = canvas.getContext("2d");
    if (!ctx) throw new Error("no canvas");
    ctx.fillStyle = "#fff"; // JPEG has no transparency: drawings with a clear background get white
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.imageSmoothingQuality = "high";
    ctx.drawImage(bmp, crop.sx, crop.sy, crop.sw, crop.sh, 0, 0, canvas.width, canvas.height);
    const blob = await new Promise<Blob | null>((res) => canvas.toBlob(res, "image/jpeg", 0.88));
    if (!blob) throw new Error("no picture");
    const base64 = toBase64(new Uint8Array(await blob.arrayBuffer()));
    return { base64, aspect: canvas.width / canvas.height, preview: `data:image/jpeg;base64,${base64}`, ...(credit ? { credit } : {}) };
  } finally {
    bmp.close();
  }
}
