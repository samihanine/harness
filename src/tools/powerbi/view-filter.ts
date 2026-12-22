/** A filter of a report's picture, as the tools take it (apart: the tools that need it import each other). */
import { z } from "zod";

export const viewFilter = z.object({
  table: z.string(),
  column: z.string(),
  operator: z.enum(["in", "not in", "=", "<>", ">", ">=", "<", "<=", "between", "contains", "starts with"]).default("in"),
  values: z.array(z.union([z.string(), z.number(), z.boolean()])),
});
