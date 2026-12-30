/** One call of a tool, the same for the chat's agent and for a sandbox's command line: arguments checked, a passing failure tried again, errors as text. */
import { z } from "zod";
import type { Tool, ToolContext, ToolImage, ToolOutput } from "@/tools/tool";

/** Readable message of anything thrown (the Power BI client rejects plain objects). */
export function describeError(e: unknown): string {
  if (e instanceof Error) return e.message;
  if (e && typeof e === "object") {
    const o = e as Record<string, any>;
    return [o.message, o.detailedMessage].filter(Boolean).join(": ") || JSON.stringify(e).slice(0, 400);
  }
  return String(e);
}

/** A tool's arguments as a JSON schema. */
export function schemaOf(t: Tool) {
  const schema = z.toJSONSchema(t.args) as Record<string, any>;
  delete schema.$schema;
  return schema;
}

export type Called = { text: string; images: ToolImage[]; isError: boolean };

export async function callTool(tools: Tool[], name: string, rawArgs: Record<string, unknown> | undefined, ctx: ToolContext, within: <T>(fn: () => T) => T = (fn) => fn()): Promise<Called> {
  try {
    const t = tools.find((x) => x.name === name);
    if (!t) throw new Error(`No tool "${name}". Tools: ${tools.map((x) => x.name).join(", ")}.`);
    const parsed = t.args.safeParse(rawArgs ?? {});
    if (!parsed.success) throw new Error(`Wrong arguments: ${parsed.error.issues.map((i) => `${i.path.join(".") || "args"}: ${i.message}`).join("; ")}`);
    let output: ToolOutput;
    try {
      output = await within(() => t.run(parsed.data, ctx));
    } catch (first) {
      // A read tool that failed on a passing network / service error is tried once more.
      if (t.changes || !/ECONNRESET|ETIMEDOUT|EAI_AGAIN|fetch failed|socket hang up|Stream closed|\b(429|502|503|504)\b/i.test(describeError(first))) throw first;
      await new Promise((r) => setTimeout(r, 1500));
      output = await within(() => t.run(parsed.data, ctx));
    }
    return { text: typeof output === "string" ? output : output.text, images: typeof output === "string" ? [] : (output.images ?? []), isError: false };
  } catch (e) {
    return { text: describeError(e), images: [], isError: true };
  }
}
