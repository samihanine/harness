import { describe, expect, test } from "bun:test";
import { chatCompletions, extractJson, maiaWebChat, parseReply, parseMaiaWebEnv, type MaiaWebCredentials } from "@server/llm/maia-web";
import { AuthError, type Message } from "@server/llm/types";

const jwt = (payload: object) => `eyJhbGciOiJSUzI1NiJ9.${Buffer.from(JSON.stringify(payload)).toString("base64url")}.sig`;
const exp = Math.floor(Date.now() / 1000) + 1800;
const creds: MaiaWebCredentials = { bearer: "B", tokenId: "T", url: "https://maia.test/api/v1" };

/** SSE of an answer: the text cut in pieces, new lines as several data lines (as MAIA sends it). */
const sse = (text: string) => {
  const pieces = text.match(/[\s\S]{1,7}/g) ?? [];
  return [`event: start\ndata: {"message_uuid": "m", "model": "gemini-x"}`, ...pieces.map((p) => `event: content\n${p.split("\n").map((l) => `data: ${l}`).join("\n")}`), `event: done\ndata: {"valid": true, "model": "gemini-x", "usage": {"tokens_input": 10, "tokens_output": 3}}`].join("\n\n") + "\n\n";
};

function fakeMaia(replies: string[], status = 200, errorBody = "no") {
  const calls: { url: string; headers: Record<string, string>; body: any }[] = [];
  let conv = 0;
  const fetcher = (async (url: string, init: RequestInit) => {
    const body = init.body instanceof FormData ? Object.fromEntries(init.body.entries()) : init.body ? JSON.parse(String(init.body)) : undefined;
    calls.push({ url, headers: init.headers as Record<string, string>, body });
    if (status !== 200) return new Response(errorBody, { status });
    if (url.endsWith("/conversations")) return Response.json({ conversation: `c${++conv}` });
    if (url.endsWith("/documents")) return Response.json({ document_id: "d1" });
    return new Response(sse(replies.shift() ?? '{"answer":"?"}'), { headers: { "Content-Type": "text/event-stream" } });
  }) as unknown as typeof fetch;
  return { calls, fetcher };
}

const tools = [{ name: "run_dax", description: "Runs a DAX query.", schema: { type: "object", properties: { query: { type: "string" } }, required: ["query"] } }];

describe("maia web wrapper", () => {
  test("reads the pasted .env lines", () => {
    const c = parseMaiaWebEnv(` VITE_MAIA_BEARER=${jwt({ exp, sub: "me@dior.com" })}\nVITE_MAIA_TOKENID="${jwt({ exp: exp - 60, email: "me@dior.com" })}"\n`);
    expect(c?.bearer.startsWith("eyJ")).toBe(true);
    expect(c?.tokenId.startsWith("eyJ")).toBe(true);
    expect(c?.expiresAt).toBe((exp - 60) * 1000);
    expect(c?.user).toBe("me@dior.com");
    expect(c?.url).toBe("https://maia-back.lvmh.com/api/v1");
    expect(parseMaiaWebEnv("FOO=1")).toBeUndefined();
  });

  test("tools as JSON: a call, then the answer, the same MAIA conversation going on", async () => {
    const { calls, fetcher } = fakeMaia(['```json\n{"thought": "query", "tool_calls": [{"name": "run_dax", "arguments": {"query": "EVALUATE {1}"}}]}\n```', '{"answer": "Sales: `1`\\nDone."}']);
    const llm = maiaWebChat(() => creds, () => "conv-1", fetcher);
    const messages: Message[] = [{ role: "user", content: [{ type: "text", text: "Sales of China?" }] }];
    const base = { system: "You are Assistant.", tools, model: "auto", effort: "low" as const, signal: new AbortController().signal };
    const r1 = await llm.complete({ ...base, messages });
    expect(r1.stop).toBe("tool_use");
    const call = r1.message.content[0] as Extract<Message["content"][number], { type: "tool_call" }>;
    expect(call).toMatchObject({ type: "tool_call", name: "run_dax", args: { query: "EVALUATE {1}" } });
    // The protocol as MAIA's custom instructions; the tools and the app's instructions in the first message.
    expect(calls[0].body.system_prompt).toContain("ONE JSON object");
    expect(calls[1].body.message).toContain("### run_dax");
    expect(calls[1].body.message).toContain("You are Assistant.");
    expect(calls[1].body.message).toContain("Sales of China?");
    expect(calls[0].headers).toMatchObject({ Authorization: "Bearer B", Tokenid: "T" });
    expect(calls[1].body).toMatchObject({ model_name: "auto", data_sources: [] });

    messages.push(r1.message, { role: "user", content: [{ type: "tool_result", id: call.id, name: "run_dax", content: [{ type: "text", text: "[1]: 1" }, { type: "image", mediaType: "image/png", data: "iVBORw==" }] }] });
    let streamed = "";
    const r2 = await llm.complete({ ...base, messages, onText: (t) => (streamed += t) });
    expect(r2.stop).toBe("end");
    expect(r2.message.content).toEqual([{ type: "text", text: "Sales: `1`\nDone." }]);
    expect(streamed).toBe("Sales: `1`\nDone.");
    expect(r2.usage).toEqual({ input: 10, output: 3 });
    // No new conversation: the tool result only, its picture uploaded as a document.
    expect(calls.filter((c) => c.url.endsWith("/conversations"))).toHaveLength(1);
    const upload = calls.find((c) => c.url.endsWith("/c1/documents"))!;
    expect(upload.body.document_type).toBe("doc");
    const sent = calls.at(-1)!.body.message as string;
    expect(sent).toContain('<tool_result name="run_dax"');
    expect(sent).toContain("[1]: 1");
    expect(sent).not.toContain("Sales of China?");
    expect(sent).not.toContain("You are Assistant.");
  });

  test("the instructions again at the user's next message; a MAIA conversation too long started again in short", async () => {
    const callQ = '{"tool_calls": [{"name": "run_dax", "arguments": {"query": "Q"}}]}';
    const { calls, fetcher } = fakeMaia([callQ, '{"answer": "Which year?"}', callQ, '{"answer": "Done"}', '{"answer": "Again"}']);
    const llm = maiaWebChat(() => creds, () => "conv-again", fetcher);
    const base = { system: "You are Assistant.", tools, model: "auto", effort: "low" as const, signal: new AbortController().signal };
    const messages: Message[] = [{ role: "user", content: [{ type: "text", text: "Sales?" }] }];
    const r1 = await llm.complete({ ...base, messages });
    const call = r1.message.content[0] as Extract<Message["content"][number], { type: "tool_call" }>;
    messages.push(r1.message, { role: "user", content: [{ type: "tool_result", id: call.id, name: "run_dax", content: [{ type: "text", text: "1" }] }] });
    await llm.complete({ ...base, messages });
    // A tool result only: no instructions again.
    expect(calls.at(-1)!.body.message).not.toContain("### run_dax");
    messages.push({ role: "assistant", content: [{ type: "text", text: "Which year?" }] }, { role: "user", content: [{ type: "text", text: "2026" }] });
    const r3 = await llm.complete({ ...base, messages });
    // The user's answer: the tools and instructions given again, in the same MAIA conversation.
    expect(calls.filter((c) => c.url.endsWith("/conversations"))).toHaveLength(1);
    expect(calls.at(-1)!.body.message).toContain("Still in force");
    expect(calls.at(-1)!.body.message).toContain("### run_dax");
    const call3 = r3.message.content[0] as Extract<Message["content"][number], { type: "tool_call" }>;
    messages.push(r3.message, { role: "user", content: [{ type: "tool_result", id: call3.id, name: "run_dax", content: [{ type: "text", text: "x".repeat(260_000) }] }] });
    const r4 = await llm.complete({ ...base, messages });
    expect(calls.filter((c) => c.url.endsWith("/conversations"))).toHaveLength(1);
    messages.push(r4.message, { role: "user", content: [{ type: "text", text: "And 2025?" }] });
    await llm.complete({ ...base, messages });
    // Past 250 000 characters: a new MAIA conversation, the big result cut in the history.
    expect(calls.filter((c) => c.url.endsWith("/conversations"))).toHaveLength(2);
    const first = calls.at(-1)!.body.message as string;
    expect(first).toContain("The conversation so far");
    expect(first).toContain("### run_dax");
    expect(first).toContain("And 2025?");
    expect(first.length).toBeLessThan(20_000);
  });

  test("MAIA making a file itself is sent back to use the tools; its footer never shown", async () => {
    const { calls, fetcher } = fakeMaia(['{"answer": "Plan proposé — 1 seule diapositive. Confirmez-vous le format PowerPoint (.pptx) ?"}', '{"tool_calls": [{"name": "run_dax", "arguments": {"query": "Q"}}]}']);
    const r = await maiaWebChat(() => creds, () => "conv-native", fetcher).complete({ system: "s", messages: [{ role: "user", content: [{ type: "text", text: "refais la slide" }] }], tools, model: "auto", effort: "low", signal: new AbortController().signal });
    expect(r.stop).toBe("tool_use");
    expect(calls.at(-1)!.body.message).toContain("own file generation");
    const { fetcher: f2 } = fakeMaia(['{"answer": "Done.\\nYou are responsible for the generated file, use it and share it with care."}']);
    const r2 = await maiaWebChat(() => creds, () => "conv-footer", f2).complete({ system: "s", messages: [{ role: "user", content: [{ type: "text", text: "hi" }] }], tools: [], model: "auto", effort: "low", signal: new AbortController().signal });
    expect(r2.message.content).toEqual([{ type: "text", text: "Done." }]);
  });

  test("a reply out of the format is asked again, then taken as text", async () => {
    const { calls, fetcher } = fakeMaia(["Sure, here it is", '{"answer": "OK"}']);
    const r = await maiaWebChat(() => creds, () => "conv-2", fetcher).complete({ system: "s", messages: [{ role: "user", content: [{ type: "text", text: "hi" }] }], tools, model: "auto", effort: "low", signal: new AbortController().signal });
    expect(r.message.content).toEqual([{ type: "text", text: "OK" }]);
    expect(calls.at(-1)!.body.message).toContain("could not be read");
  });

  test("expired or refused tokens: an auth error; the firewall: another", async () => {
    const llm = (c: MaiaWebCredentials, status = 200, body?: string) => maiaWebChat(() => c, () => "x", fakeMaia([], status, body).fetcher).complete({ system: "s", messages: [{ role: "user", content: [{ type: "text", text: "hi" }] }], tools: [], model: "auto", effort: "low", signal: new AbortController().signal });
    await expect(llm({ ...creds, expiresAt: Date.now() - 1000 })).rejects.toBeInstanceOf(AuthError);
    await expect(llm(creds, 401)).rejects.toBeInstanceOf(AuthError);
    // The firewall's page is not a token problem.
    const blocked = await llm(creds, 403, "<HTML><TITLE>Access Denied</TITLE></HTML>").catch((e) => e);
    expect(blocked).not.toBeInstanceOf(AuthError);
    expect(blocked.message).toContain("firewall");
  });

  test("OpenAI-style call: tools, file, tool_calls back", async () => {
    const { calls, fetcher } = fakeMaia(['{"tool_calls": [{"name": "run_dax", "arguments": "{\\"query\\": \\"EVALUATE T\\"}"}]}']);
    const r = await chatCompletions(creds, {
      messages: [{ role: "system", content: "Be brief." }, { role: "user", content: [{ type: "text", text: "Read this" }, { type: "file", file: { filename: "a.csv", file_data: "data:text/csv;base64,YSxi" } }] }],
      tools: [{ type: "function", function: { name: "run_dax", parameters: tools[0].schema } }],
    }, { fetcher });
    expect(r.choices[0].finish_reason).toBe("tool_calls");
    expect(r.choices[0].message.tool_calls?.[0].function).toEqual({ name: "run_dax", arguments: '{"query":"EVALUATE T"}' });
    expect((calls.find((c) => c.url.endsWith("/documents"))!.body.file as File).name).toBe("a.csv");
    expect(calls.at(-1)!.body.message).toContain("Be brief.");
  });

  test("JSON found inside text, braces in strings kept", () => {
    expect(extractJson('Here: {"answer": "a } b"} done')).toEqual({ answer: "a } b" });
  });
  /** The call of the Trainer seen in MAIA: the "}" closing the call is missing (`"]}]}`). */
  const sql = "SELECT v.name, group_concat(f.role || ': ' || f.field, '; ') AS fields FROM visual v LEFT JOIN visual_field f ON f.visual_id=v.id WHERE v.type NOT IN ('slicer','textbox') GROUP BY v.id";
  const sqlTool = [{ name: "sql", description: "Runs SQL.", schema: { type: "object" } }];
  const missingBrace = `{"tool_calls": [{"name": "sql", "arguments": {"statements": [${JSON.stringify(sql)}]}]}`;

  test("a tool call missing a bracket is still run", () => {
    expect(parseReply(missingBrace, sqlTool)).toEqual({ answer: undefined, calls: [{ name: "sql", args: { statements: [sql] } }] });
    // Left open at the end, and an extra closer.
    expect(parseReply('{"tool_calls": [{"name": "sql", "arguments": {"statements": ["SELECT 1"]', sqlTool)?.calls[0].args).toEqual({ statements: ["SELECT 1"] });
    expect(parseReply('{"answer": "ok"}}', sqlTool)?.answer).toBe("ok");
    // Brackets inside strings are not counted.
    expect(parseReply('{"tool_calls": [{"name": "sql", "arguments": {"statements": ["SELECT \'{[\' AS x"]}]}', sqlTool)?.calls[0].args).toEqual({ statements: ["SELECT '{[' AS x"] });
  });

  test("a tool call that stays unreadable is never shown as the answer", async () => {
    const broken = '{"tool_calls": [{"name": "sql", "arguments": {"statements": ["SELECT 1" "SELECT 2"]}}]}';
    const { calls, fetcher } = fakeMaia([broken, broken]);
    const r = await maiaWebChat(() => creds, () => "conv-3", fetcher).complete({ system: "s", messages: [{ role: "user", content: [{ type: "text", text: "hi" }] }], tools: sqlTool, model: "auto", effort: "low", signal: new AbortController().signal });
    const text = r.message.content.find((b) => b.type === "text") as { text: string };
    expect(text.text).not.toContain("tool_calls");
    expect(calls.at(-1)!.body.message).toContain("count the brackets");
  });
  test("an empty answer marked invalid is an error, not a refusal", async () => {
    const fetcher = (async (url: string) =>
      url.endsWith("/conversations") ? Response.json({ conversation: "c" })
      : new Response(`event: start\ndata: {"model": "m"}\n\nevent: done\ndata: {"valid": false}\n\n`, { headers: { "Content-Type": "text/event-stream" } })) as unknown as typeof fetch;
    const r = maiaWebChat(() => creds, () => "conv-4", fetcher).complete({ system: "s", messages: [{ role: "user", content: [{ type: "text", text: "hi" }] }], tools: sqlTool, model: "auto", effort: "low", signal: new AbortController().signal });
    await expect(r).rejects.toThrow("too long");
  });
});
