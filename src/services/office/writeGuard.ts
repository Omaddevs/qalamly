// The add-in's own writes to the document (insert, rewrite) must not look like typing to
// auto-convert, or it would convert text it didn't see typed. Writers run inside guardWrite:
// auto-convert pauses meanwhile and starts fresh after.

let depth = 0;
let epoch = 0;

export const writesPaused = () => depth > 0;
/** Changes every time a guarded write ends. */
export const writeEpoch = () => epoch;

export async function guardWrite<T>(write: () => Promise<T>): Promise<T> {
  depth++;
  try {
    return await write();
  } finally {
    depth--;
    epoch++;
  }
}
