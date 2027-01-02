import { z } from "zod";

/** Declarative link only. The model never supplies executable link formulas. */
export const sheetLinkSchema = z.object({
  targetColumnKey: z.string().trim().min(1).max(80),
  sourceSheetId: z.string().trim().min(1).max(80),
  sourceColumnKey: z.string().trim().min(1).max(80),
  targetKeyColumn: z.string().trim().min(1).max(80),
  sourceKeyColumn: z.string().trim().min(1).max(80),
  onMissing: z.enum(["blank", "warning"]),
}).strict();

export type ValidatedSheetLink = z.infer<typeof sheetLinkSchema>;
