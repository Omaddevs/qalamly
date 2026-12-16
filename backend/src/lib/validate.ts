import type { z } from "zod";
import { AppError } from "../errors.js";

/** Validate a request body with a zod schema; a failure is a 400 VALIDATION naming the fields. */
export function parseBody<S extends z.ZodType>(schema: S, body: unknown): z.infer<S> {
  const result = schema.safeParse(body ?? {});
  if (result.success) return result.data;
  const details = result.error.issues
    .slice(0, 5)
    .map((i) => `${i.path.join(".") || "body"} (${i.message})`)
    .join(", ");
  throw new AppError("VALIDATION", 400, { details });
}
