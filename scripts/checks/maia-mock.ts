/**
 * A fake TrustLayer v2 (as documented): checks the requests of the MAIA provider and plays an assistant — it makes an
 * analysis on a CSV, then runs a script, asks a question, answers. Used by flow-v4.ts, or by itself:
 *   HUB_DB=/tmp/check.db HUB_DATA_DIR=/tmp/check bun scripts/checks/maia-mock.ts
 */
type Part = { type: string; text?: string; id?: string; name?: string; parameters?: unknown };
const text = (t: string): Part[] => [{ type: "text", text: t }];
let calls = 0;
const call = (name: string, parameters: unknown): Part => ({ type: "functionCall", id: `call_${++calls}`, name, parameters });

const ANALYSIS = `# Sales by country

<Query name="total" file="sales.csv" values="Revenue = sum(Amount), Last year = sum(Previous)" />
<Query name="by_country" file="sales.csv" group="Country" values="Revenue = sum(Amount), Last year = sum(Previous)" sort="Revenue desc" totals />
<Query name="by_month" file="sales.csv" group="Month, Country" values="Revenue = sum(Amount)" />

<Row>
<KPI query="total" value="Revenue" label="Revenue" compare="Last year" format="€#,##0" />
<KPI query="by_country" value="Country" label="First country" note="By revenue" />
<KPI query="by_country" value="Revenue" label="Its revenue" format="€#,##0" />
</Row>

<Row>
<Chart type="line" query="by_month" x="Month" y="Revenue" series="Country" title="Revenue by month" format="€#,##0" />
<Chart type="bar" query="by_country" x="Country" y="Revenue, Last year" title="Against last year" format="€#,##0" />
</Row>

<Callout type="insight" title="What stands out">
**France** leads, and every country grows.
</Callout>

<Tabs>
<Tab title="Table">
<Table query="by_country" formats={{"Revenue": "€#,##0", "Last year": "€#,##0"}} conditional={[{"column": "Revenue", "rule": "data_bar"}]} />
</Tab>
<Tab title="By month">
<Pivot query="by_month" rows="Country" columns="Month" values="Revenue" totals formats="€#,##0" />
</Tab>
</Tabs>
`;
/** The answer to a message, step by step (the number of tool answers since the message). */
function reply(message: string, step: number): Part[] {
  if (/analy/i.test(message)) return [
    [call("query_files", { files: ["sales.csv"] })],
    [call("create_document", { type: "analysis", name: "Sales", text: ANALYSIS })],
    [call("check_analysis", { path: "Sales.mdx" })],
  ][step] ?? text("The analysis is open next to the chat.\n\n| Country | Trend |\n|---|---|\n| France | up |\n\nRevenue grows everywhere, **France** first.");
  if (/script/i.test(message)) return [[call("run_script", { language: "javascript", purpose: "Count the lines of each file", code: `const { readdirSync } = require("node:fs");\nfor (const f of readdirSync(".")) console.log(f);\nawait Bun.write("count.txt", String(readdirSync(".").length));` })]][step] ?? text("Counted: see count.txt.");
  if (/deck|present/i.test(message)) return [[call("create_document", { type: "presenter", name: "Review", text: "template: cover\n# Revenue review\n\nQ3 — sales team\n\n---\ntemplate: kpis\n# Key figures\n\n- **458** opportunities\n- **12.4 M€** pipeline\n- **31 %** win rate" })]][step] ?? text("Two slides are ready.");
  if (/ask/i.test(message)) return [[call("ask_user", { message: "Two ways are possible.", questions: [{ question: "Which period?", options: ["2025", "2026"] }] })]][step] ?? text("…");
  return text("Understood.");
}

export function maiaMock(port = 3399, log: (line: string) => void = console.log) {
  let n = 0;
  return Bun.serve({
    port,
    async fetch(req) {
      const body = (await req.json()) as any;
      const problems: string[] = [];
      if (new URL(req.url).pathname !== "/v2/chat/generation/") problems.push("path");
      if (req.headers.get("client_id") !== "id" || req.headers.get("client_secret") !== "secret") problems.push("headers");
      if (!["ANTHROPIC", "AZURE", "GEMINI", "OPENAI"].includes(body.provider)) problems.push("provider");
      if (!body.infos?.conversationId || !body.infos?.maison || !body.infos?.useCaseId || !body.infos?.callId || body.infos?.callStep === undefined || !body.infos?.environment) problems.push("infos");
      if (!body.tools?.[0]?.toolsDeclarations?.length) problems.push("tools");
      for (const m of body.messages) if (!["user", "model", "tool"].includes(m.role) || !Array.isArray(m.parts)) problems.push(`message ${m.role}`);
      const from = body.messages.findLastIndex((m: any) => m.role === "user");
      const steps = body.messages.slice(from + 1).filter((m: any) => m.role === "tool");
      const said = String(body.messages[from]?.parts?.map((p: Part) => p.text ?? "").join(" "));
      // The message itself comes after the reminder of the tools and the folder.
      const message = said.split("\n").filter(Boolean).at(-1) ?? "";
      log(`call ${++n}: ${body.messages.length} messages, ${body.tools?.[0]?.toolsDeclarations?.length} tools, step ${steps.length} · ${problems.length ? `PROBLEMS ${problems}` : "ok"}`);
      return Response.json({ message: { role: "model", parts: reply(message, steps.length) }, usage: { inputTokens: 10, outputTokens: 5 } });
    },
  });
}

if (import.meta.main) {
  const { mkdir } = await import("node:fs/promises");
  const { join } = await import("node:path");
  const { browserResult, runChat } = await import("@server/agent/run");
  const { DATA_DIR, settings } = await import("@server/settings");
  const { asUser } = await import("@server/db");
  const { userOf } = await import("@server/ms/auth");
  const { createProject } = await import("@server/projects");
  const server = maiaMock();
  const s = await settings();
  s.ai.provider = "maia";
  s.ai.model = "claude-sonnet-5-5";
  s.ai.maia = { ...s.ai.maia, url: "http://127.0.0.1:3399", clientId: "id", clientSecret: "secret" };
  await mkdir(DATA_DIR, { recursive: true });
  await asUser(userOf("maia-check@local"), async () => {
    const project = await createProject({ name: "Mock" });
    await Bun.write(join(project.path, "sales.csv"), "Country,Month,Amount,Previous\nFrance,2026-01,120,100\nItaly,2026-01,80,70\nFrance,2026-02,140,110\nItaly,2026-02,90,85");
    for (const message of ["Make an analysis", "Run a script", "ask me"]) {
      let answer = "";
      console.log(`\n=== ${message}`);
      await runChat({ conversationId: "maia-check", screen: "chat", message, projectId: project.id, scope: { viewer: { tabs: [] } } }, (e) => {
        if (e.type === "text") answer += e.text;
        if (e.type === "tool" && e.status !== "running") console.log(`  [${e.name} ${e.status}] ${(e.result ?? "").slice(0, 300)}`);
        if (e.type === "effect") console.log(`  effect ${e.name} ${JSON.stringify(e.data)?.slice(0, 120)}`);
        if (e.type === "approval") (console.log(`  approval: ${e.approval.title}`), setTimeout(() => browserResult(e.callId, true)));
        if (e.type === "error") console.log("  ERROR", e.error);
      }, new AbortController().signal);
      console.log(`answer: ${answer}`);
    }
  });
  server.stop();
  process.exit(0);
}
