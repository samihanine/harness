/** Settings in five tabs: General, AI, Power BI, Confluence, Teams assistants. Secrets are written to the server, never read back. */
import { useEffect, useRef, useState, type ReactNode } from "react";
import { createFileRoute } from "@tanstack/react-router";
import { BarChart3Icon, BookOpenTextIcon, BotIcon, CheckIcon, DatabaseIcon, EyeIcon, EyeOffIcon, DownloadIcon, ExternalLinkIcon, FolderOpenIcon, Loader2Icon, LogOutIcon, PaletteIcon, PlugZapIcon, PlusIcon, RefreshCwIcon, RotateCcwIcon, Trash2Icon, UploadIcon } from "lucide-react";
import { toast } from "sonner";
import type { Provider, SettingsPatch } from "@shared/types";
import { Page } from "@/components/page";
import { ErrorBox, Loading } from "@/components/common";
import { Button } from "@/components/ui/button";
import { Switch } from "@/components/ui/switch";
import { Mascot, OUTFITS, OUTFIT_LABELS, STATES, STATE_LABELS, type MascotState, type Outfit } from "@/features/mascot";
import { recordGif } from "@/features/mascot/gif";
import { useRows, type ReportRow } from "@/lib/db";
import { download, errorText, get, post } from "@/lib/api";
import { resetSettings, saveSettings, useSettings, type AppSettings } from "@/lib/settings";
import { useTheme } from "@/lib/theme";
import { cn } from "@/lib/utils";

export const Route = createFileRoute("/settings")({ component: Settings, validateSearch: (q: Record<string, unknown>) => ({ tab: typeof q.tab === "string" ? q.tab : undefined }) });

type TabId = "general" | "ai" | "powerbi" | "confluence";

function Field({ label, hint, children }: { label: string; hint?: ReactNode; children: ReactNode }) {
  return (
    <div className="grid gap-1.5 sm:grid-cols-[220px_1fr] sm:items-start sm:gap-6">
      <div className="pt-2">
        <div className="text-[13.5px] font-medium">{label}</div>
        {hint && <div className="text-[12px] text-muted-foreground">{hint}</div>}
      </div>
      <div>{children}</div>
    </div>
  );
}

const Card = ({ title, children, reset, aside }: { title: string; children: ReactNode; reset?: "general" | "ai" | "powerbi" | "confluence"; aside?: ReactNode }) => (
  <section className="flex flex-col gap-5 rounded-3xl border p-6">
    <div className="flex items-center gap-2">
      <h2 className="flex-1 text-[16px] font-semibold">{title}</h2>
      {aside}
      {reset && (
        <Button variant="ghost" size="sm" title="Back to the values of the .env file (and the app's defaults)" onClick={() => confirm("Reset this part to the .env values?") && void resetSettings(reset).then(() => toast.success("Reset to the .env values"), (e) => toast.error(errorText(e)))}>
          <RotateCcwIcon /> Reset to .env
        </Button>
      )}
    </div>
    {children}
  </section>
);

/** "Test the connection": a call that says what works, or why not. */
function TestButton({ path, body }: { path: string; body?: unknown }) {
  const [state, setState] = useState<{ busy?: boolean; ok?: boolean; text?: string }>({});
  return (
    <div className="flex flex-wrap items-center gap-3">
      <Button variant="outline" size="sm" disabled={state.busy} onClick={() => (setState({ busy: true }), post<{ text: string }>(path, body ?? {}).then((r) => setState({ ok: true, text: r.text }), (e) => setState({ ok: false, text: errorText(e) })))}>
        {state.busy ? <Loader2Icon className="animate-spin" /> : <PlugZapIcon />} Test the connection
      </Button>
      {state.text && <span className={cn("text-[13px]", state.ok ? "text-success" : "text-destructive")}>{state.ok ? "✓" : "✗"} {state.text}</span>}
    </div>
  );
}

/** Saves on change, with a toast. */
function useSave() {
  return async (patch: SettingsPatch) => {
    try {
      await saveSettings(patch);
      toast.success("Saved");
    } catch (e) {
      toast.error(errorText(e));
    }
  };
}

function SecretInput({ set, placeholder, onSave }: { set: boolean; placeholder?: string; onSave: (v: string) => void }) {
  const [v, setV] = useState("");
  return (
    <div className="flex gap-2">
      <input className="input" type="password" value={v} onChange={(e) => setV(e.target.value)} placeholder={set ? "•••••••• (saved — type to replace)" : (placeholder ?? "Not set")} autoComplete="off" />
      <Button variant="outline" size="sm" className="h-9" disabled={!v} onClick={() => (onSave(v), setV(""))}>Save</Button>
    </div>
  );
}

function TextSetting({ value, onSave, placeholder, mono }: { value: string; onSave: (v: string) => void; placeholder?: string; mono?: boolean }) {
  const [v, setV] = useState(value);
  useEffect(() => setV(value), [value]);
  return <input className={cn("input", mono && "font-mono text-[12.5px]")} value={v} placeholder={placeholder} onChange={(e) => setV(e.target.value)} onBlur={() => v !== value && onSave(v)} />;
}

function MascotGifs() {
  const [outfit, setOutfit] = useState<Outfit>("trainer");
  const [state, setState] = useState<MascotState>("idle");
  const [busy, setBusy] = useState(false);
  const box = useRef<HTMLDivElement>(null);
  const record = async () => {
    setBusy(true);
    try {
      download(await recordGif(() => box.current?.querySelector("svg") ?? null, { seconds: 3, fps: 20, size: 260 }), `mascot-${outfit}-${state}.gif`);
    } catch (e) {
      toast.error(errorText(e));
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className="flex flex-wrap items-center gap-6">
      <div ref={box} className="flex size-40 items-center justify-center rounded-3xl bg-muted/60"><Mascot outfit={outfit} state={state} size={140} /></div>
      <div className="flex flex-col gap-3">
        <select className="input" value={outfit} onChange={(e) => setOutfit(e.target.value as Outfit)}>{(Object.keys(OUTFITS) as Outfit[]).map((o) => <option key={o} value={o}>{OUTFIT_LABELS[o]}</option>)}</select>
        <select className="input" value={state} onChange={(e) => setState(e.target.value as MascotState)}>{STATES.map((s) => <option key={s} value={s}>{STATE_LABELS[s]}</option>)}</select>
        <Button variant="outline" size="sm" onClick={record} disabled={busy}>{busy ? <Loader2Icon className="animate-spin" /> : <DownloadIcon />} Download as GIF</Button>
      </div>
    </div>
  );
}

function General({ s }: { s: AppSettings }) {
  const save = useSave();
  const { theme, setTheme } = useTheme();
  const file = useRef<HTMLInputElement>(null);
  return (
    <div className="flex flex-col gap-5">
      <Card title="Look" reset="general">
        <Field label="Primary color" hint="Buttons, highlights, charts.">
          <div className="flex items-center gap-3">
            <input type="color" value={s.general.primaryColor} onChange={(e) => void save({ general: { primaryColor: e.target.value } })} className="size-10 cursor-pointer rounded-xl border bg-transparent" />
            {["#b39251", "#d97757", "#363d4e", "#2563eb", "#0f766e", "#111111"].map((c) => (
              <button key={c} onClick={() => void save({ general: { primaryColor: c } })} className="flex size-8 items-center justify-center rounded-full ring-offset-2" style={{ background: c }} aria-label={c}>
                {s.general.primaryColor === c && <CheckIcon className="size-4 text-white" />}
              </button>
            ))}
          </div>
        </Field>
        <Field label="Theme">
          <div className="flex gap-2">{(["light", "dark", "system"] as const).map((t) => <Button key={t} variant={theme === t ? "dark" : "outline"} size="sm" onClick={() => setTheme(t)}>{t[0].toUpperCase() + t.slice(1)}</Button>)}</div>
        </Field>
      </Card>
      <Card title="Mascot">
        <Field label="Show the mascot" hint="The hedgehog of the assistants.">
          <Switch checked={s.general.mascot} onCheckedChange={(v) => void save({ general: { mascot: v } })} />
        </Field>
        <Field label="Animations" hint="Each outfit and state, as a GIF."><MascotGifs /></Field>
      </Card>
      <Card title="Data">
        <Field label="Export" hint="Everything you may see in the database (the library and your work), as JSON. Its tables are in the Library.">
          <Button variant="outline" size="sm" asChild><a href="/api/library/export" download><DownloadIcon /> Export (JSON)</a></Button>
        </Field>
      </Card>
    </div>
  );
}

const PROVIDERS: { id: Provider; label: string; hint: string }[] = [
  { id: "maia", label: "Maia (TrustLayer)", hint: "The group's gateway to validated models: client id and secret." },
  { id: "maia-web", label: "MAIA web (maia.lvmh.com)", hint: "The chat of maia.lvmh.com through its API, with your session tokens (pasted again every ~30 min). Tools emulated in JSON." },
  { id: "claude-code", label: "Claude Code", hint: "Claude Code run by the server (Agent SDK), through your gateway (Claude Maison) or a key." },
  { id: "anthropic", label: "Anthropic API", hint: "Claude with an Anthropic API key (tests)." },
];

/** MAIA web: the .env lines with the Okta tokens of maia.lvmh.com, pasted as they are. */
function MaiaWeb({ s }: { s: AppSettings }) {
  const save = useSave();
  const [v, setV] = useState("");
  const [now, setNow] = useState(Date.now());
  useEffect(() => {
    const t = setInterval(() => setNow(Date.now()), 30_000);
    return () => clearInterval(t);
  }, []);
  const w = s.ai.maiaWeb;
  const left = w.expiresAt ? Math.round((w.expiresAt - now) / 60_000) : undefined;
  return (
    <Card title="MAIA web (maia.lvmh.com API)">
      <Field label="Tokens" hint={<>Paste the lines <code>VITE_MAIA_BEARER=…</code> and <code>VITE_MAIA_TOKENID=…</code> (as in the .env). Kept on the server only; the .env file is read too, the freshest tokens win.</>}>
        <div className="flex flex-col gap-2">
          <textarea className="input min-h-28 font-mono text-[12px]" value={v} onChange={(e) => setV(e.target.value)} spellCheck={false} autoComplete="off" placeholder={w.envSet ? "•••••••• (saved — paste new tokens to replace)" : "VITE_MAIA_BEARER=eyJ…\nVITE_MAIA_TOKENID=eyJ…"} />
          <div className="flex flex-wrap items-center gap-3">
            <Button variant="outline" size="sm" disabled={!v.trim()} onClick={() => (void save({ ai: { maiaWeb: { env: v } } }), setV(""))}>Save</Button>
            <span className={cn("text-[12.5px]", left !== undefined && left <= 0 ? "text-destructive" : "text-muted-foreground")}>
              {!w.envSet ? "No tokens yet." : left === undefined ? "Tokens saved." : left > 0 ? `Tokens${w.user ? ` of ${w.user}` : ""} valid for ${left} min (until ${new Date(w.expiresAt!).toLocaleTimeString()}).` : `Tokens expired at ${new Date(w.expiresAt!).toLocaleTimeString()}: paste new ones.`}
            </span>
          </div>
        </div>
      </Field>
      <Field label="Also as an API" hint="OpenAI-style, tools and files included."><code className="text-[12.5px]">POST /api/maia-web/v1/chat/completions</code></Field>
    </Card>
  );
}

function Ai({ s }: { s: AppSettings }) {
  const save = useSave();
  return (
    <div className="flex flex-col gap-5">
      <Card title="Model" reset="ai">
        <Field label="Provider">
          <div className="grid gap-2">
            {PROVIDERS.map((p) => (
              <button key={p.id} onClick={() => void save({ ai: { provider: p.id, ...(p.id === "maia-web" && !["auto", "gpt-6.2-sol", "gemini-3.5-flash-lite", "gemini-4-argon", "claude-sonnet-5-5", "mistral-medium-3"].includes(s.ai.model) ? { model: "gpt-6.2-sol" } : {}) } })} className={cn("flex items-start gap-3 rounded-2xl border px-4 py-3 text-left", s.ai.provider === p.id && "border-foreground/40 bg-muted/50")}>
                <span className={cn("mt-0.5 flex size-4 items-center justify-center rounded-full border", s.ai.provider === p.id && "border-foreground bg-foreground")} />
                <span><span className="block text-[14px] font-medium">{p.label}</span><span className="text-[12.5px] text-muted-foreground">{p.hint}</span></span>
              </button>
            ))}
          </div>
        </Field>
        <Field label="Model">
          <div className="flex gap-2">
            <select className="input" value={s.models.includes(s.ai.model) ? s.ai.model : ""} onChange={(e) => e.target.value && void save({ ai: { model: e.target.value } })}>
              {!s.models.includes(s.ai.model) && <option value="">{s.ai.model} (custom)</option>}
              {s.models.map((m) => <option key={m} value={m}>{m}</option>)}
            </select>
            <TextSetting value={s.ai.model} onSave={(v) => void save({ ai: { model: v.trim() } })} mono />
          </div>
        </Field>
        <Field label="Effort" hint="Deeper thinking: better answers, slower.">
          <div className="flex gap-2">{(["low", "medium", "high"] as const).map((e) => <Button key={e} size="sm" variant={s.ai.effort === e ? "dark" : "outline"} onClick={() => void save({ ai: { effort: e } })}>{e}</Button>)}</div>
        </Field>
        <Field label="Check" hint="A short request to the chosen model.">
          <TestButton path="/settings/test-ai" />
        </Field>
        <Field label="Scripts" hint="In the projects whose settings allow terminal commands (off by default): programs the assistant writes and runs in the folder can do anything you can on this computer.">
          <div className="flex gap-2">{([["ask", "Ask me each time"], ["allow", "Run without asking"]] as const).map(([v, label]) => <Button key={v} size="sm" variant={s.ai.scripts === v ? "dark" : "outline"} onClick={() => void save({ ai: { scripts: v } })}>{label}</Button>)}</div>
        </Field>
        <Field label="Maximum steps" hint="Tool calls per message.">
          <input type="number" min={5} max={200} className="input w-32" defaultValue={s.ai.maxSteps} onBlur={(e) => void save({ ai: { maxSteps: Number(e.target.value) || 40 } })} />
        </Field>
      </Card>
      {s.ai.provider === "anthropic" && (
        <Card title="Anthropic API">
          <Field label="API key"><SecretInput set={s.ai.anthropic.keySet} placeholder="sk-ant-…" onSave={(v) => void save({ ai: { anthropicKey: v } })} /></Field>
        </Card>
      )}
      {s.ai.provider === "maia" && (
        <Card title="Maia (TrustLayer v2)">
          <Field label="Address"><TextSetting value={s.ai.maia.url} onSave={(v) => void save({ ai: { maia: { url: v } } })} mono /></Field>
          <Field label="Client id"><SecretInput set={s.ai.maia.clientIdSet} onSave={(v) => void save({ ai: { maia: { clientId: v } } })} /></Field>
          <Field label="Client secret"><SecretInput set={s.ai.maia.clientSecretSet} onSave={(v) => void save({ ai: { maia: { clientSecret: v } } })} /></Field>
          <Field label="Maison trigram" hint="For the TrustLayer's reporting."><TextSetting value={s.ai.maia.maison} onSave={(v) => void save({ ai: { maia: { maison: v } } })} /></Field>
          <Field label="Use case id"><TextSetting value={s.ai.maia.useCaseId} onSave={(v) => void save({ ai: { maia: { useCaseId: v } } })} /></Field>
          <Field label="Environment">
            <select className="input" value={s.ai.maia.environment} onChange={(e) => void save({ ai: { maia: { environment: e.target.value } } })}>{["PRD", "STA", "PPD", "QA", "DEV"].map((x) => <option key={x}>{x}</option>)}</select>
          </Field>
        </Card>
      )}
      {s.ai.provider === "maia-web" && <MaiaWeb s={s} />}
      {s.ai.provider === "claude-code" && (
        <Card title="Claude Code">
          <Field label="Gateway address" hint="ANTHROPIC_BASE_URL of Claude Maison (empty: Anthropic)."><TextSetting value={s.ai.claudeCode.baseUrl} onSave={(v) => void save({ ai: { claudeCode: { baseUrl: v } } })} mono /></Field>
          <Field label="Headers" hint="ANTHROPIC_CUSTOM_HEADERS, one per line."><TextSetting value={s.ai.claudeCode.headers} onSave={(v) => void save({ ai: { claudeCode: { headers: v } } })} mono /></Field>
          <Field label="Key script" hint="Script giving the token (e.g. ~/.claude-maison/okta-auth.sh)."><TextSetting value={s.ai.claudeCode.keyHelper} onSave={(v) => void save({ ai: { claudeCode: { keyHelper: v } } })} mono /></Field>
          <Field label="Or an API key"><SecretInput set={s.ai.claudeCode.keySet} onSave={(v) => void save({ ai: { claudeCode: { key: v } } })} /></Field>
        </Card>
      )}
    </div>
  );
}

/** The PowerPoint that tells how the add-in shows here (server/slides/live-test.ts): a report of the Library, one of its pages. */
function LiveTest() {
  const { rows: reports } = useRows<ReportRow>("report", { kind: "library" }, { limit: 500 });
  const [report, setReport] = useState<number>();
  const { rows: pages } = useRows<{ id: number; display_name: string }>("page", { report_id: report ?? 0 }, { limit: 100 });
  const [page, setPage] = useState<number>();
  const [busy, setBusy] = useState(false);
  const make = async () => {
    setBusy(true);
    try {
      const r = await fetch(`/api/slides/live-test?report=${report}${page ? `&page=${page}` : ""}`);
      if (!r.ok) throw new Error((await r.json().catch(() => undefined))?.error ?? `Error ${r.status}`);
      const a = Object.assign(document.createElement("a"), { href: URL.createObjectURL(await r.blob()), download: "powerbi-live-test.pptx" });
      a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 10_000);
    } catch (e) {
      toast.error(errorText(e));
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className="flex flex-wrap items-center gap-2">
      <select className="input max-w-60" aria-label="Report" value={report ?? ""} onChange={(e) => (setReport(Number(e.target.value) || undefined), setPage(undefined))}>
        <option value="">A report of the Library…</option>
        {(reports ?? []).map((r) => <option key={r.id} value={r.id}>{r.name}</option>)}
      </select>
      <select className="input max-w-48" aria-label="Page" disabled={!report} value={page ?? ""} onChange={(e) => setPage(Number(e.target.value) || undefined)}>
        <option value="">Its first page</option>
        {report ? (pages ?? []).map((x) => <option key={x.id} value={x.id}>{x.display_name}</option>) : null}
      </select>
      <Button variant="outline" size="sm" disabled={!report || busy} onClick={() => void make()}>{busy && <Loader2Icon className="animate-spin" />} Make the test</Button>
    </div>
  );
}

function PowerBi({ s }: { s: AppSettings }) {
  const save = useSave();
  const [auth, setAuth] = useState<{ signedIn: boolean; account?: string; signIn?: { userCode: string; verificationUri: string }; error?: string }>();
  const [busy, setBusy] = useState(false);
  const refresh = () => get("/auth").then(setAuth, (e) => setAuth({ signedIn: false, error: errorText(e) }));
  useEffect(() => void refresh(), []);
  useEffect(() => {
    if (!auth?.signIn) return;
    const t = setInterval(refresh, 3000);
    return () => clearInterval(t);
  }, [auth?.signIn]);
  const p = s.powerbi;
  return (
    <div className="flex flex-col gap-5">
      <Card title="Microsoft sign-in">
        {!auth ? (
          <Loading />
        ) : auth.signedIn ? (
          <Field label="Signed in" hint="Power BI, Fabric, OneDrive (previews of PowerPoint files).">
            <div className="flex items-center gap-3">
              <span className="text-[14px]">{auth.account}</span>
              <Button variant="outline" size="sm" onClick={async () => (await post("/auth/sign-out", {}), refresh())}><LogOutIcon /> Sign out</Button>
            </div>
          </Field>
        ) : auth.signIn ? (
          <div className="flex flex-col gap-3 rounded-2xl bg-muted/50 p-5">
            <div className="text-[14px]">Open <a className="font-medium text-primary underline" href={auth.signIn.verificationUri} target="_blank" rel="noreferrer">{auth.signIn.verificationUri} <ExternalLinkIcon className="inline size-3.5" /></a> and enter the code:</div>
            <div className="font-mono text-[28px] font-semibold tracking-[0.2em]">{auth.signIn.userCode}</div>
            <div className="flex items-center gap-2 text-[12.5px] text-muted-foreground"><Loader2Icon className="size-3.5 animate-spin" /> Waiting for the sign-in…</div>
          </div>
        ) : (
          <Field label="Not signed in" hint="One sign-in with your Microsoft account: no app registration.">
            <Button variant="dark" size="sm" disabled={busy} onClick={async () => { setBusy(true); try { await post("/auth/sign-in", {}); await refresh(); } catch (e) { toast.error(errorText(e)); } finally { setBusy(false); } }}>Sign in to Microsoft</Button>
            {auth.error && <ErrorBox className="mt-3">{auth.error}</ErrorBox>}
          </Field>
        )}
      </Card>
      <Card title="Connection">
        <Field label="Check" hint="Lists your reports and models (workspaces and apps)."><TestButton path="/powerbi/test" /></Field>
      </Card>
      <Card title="Reports in PowerPoint">
        <Field label="Live views" hint="How a slide that shows a part of a report is live in PowerPoint. Pictures are always possible: the presentation's second export button.">
          <select className="input max-w-sm" value={p.pptx} onChange={(e) => void save({ powerbi: { pptx: e.target.value as "zone" | "visuals" } })}>
            <option value="zone">The report page, cut to the part shown</option>
            <option value="visuals">One live view per visual</option>
          </select>
        </Field>
        <Field label="Test on this computer" hint="Makes a PowerPoint that shows one report page live in each way: open it to see what works in your PowerPoint."><LiveTest /></Field>
      </Card>
      <Card title="Performance limits" reset="powerbi">
        <div className="text-[12.5px] text-muted-foreground">Every DAX query of the app and the assistants follows these limits, so the semantic models stay fast for everyone.</div>
        <Field label="Rows per query"><input type="number" className="input w-40" defaultValue={p.maxRows} onBlur={(e) => void save({ powerbi: { maxRows: Number(e.target.value) || 2000 } })} /></Field>
        <Field label="Time limit (s)"><input type="number" className="input w-40" defaultValue={p.timeoutMs / 1000} onBlur={(e) => void save({ powerbi: { timeoutMs: (Number(e.target.value) || 20) * 1000 } })} /></Field>
        <Field label="Queries at once per model"><input type="number" className="input w-40" defaultValue={p.concurrency} onBlur={(e) => void save({ powerbi: { concurrency: Number(e.target.value) || 2 } })} /></Field>
        <Field label="Cache (s)" hint="The same query again within this time: answered from the cache."><input type="number" className="input w-40" defaultValue={p.cacheMs / 1000} onBlur={(e) => void save({ powerbi: { cacheMs: (Number(e.target.value) || 0) * 1000 } })} /></Field>
      </Card>
    </div>
  );
}

/** Confluence: pages added as documents (Library, a chat's documents) are read with this site and key. */
function Confluence({ s }: { s: AppSettings }) {
  const save = useSave();
  const c = s.confluence;
  const fromEnv = (k: string) => (s.env.includes(`confluence.${k}`) ? " (default from .env)" : "");
  return (
    <div className="flex flex-col gap-5">
      <Card title="Confluence" reset="confluence">
        <div className="text-[12.5px] text-muted-foreground">Confluence pages can be added as documents by their link (Library › Documents, or a chat's documents): their content is read as markdown, their title is the document's name. Without these settings, adding a Confluence page fails.</div>
        <Field label="Address" hint={`The site, e.g. https://<site>.atlassian.net/wiki${fromEnv("url")}`}><TextSetting value={c.url} placeholder="https://<site>.atlassian.net/wiki" onSave={(url) => void save({ confluence: { url: url.trim() } })} mono /></Field>
        <Field label="Email" hint={`Confluence Cloud: the account's email. Data Center: empty (the token is a personal access token)${fromEnv("email")}`}><TextSetting value={c.email} placeholder="name@company.com" onSave={(email) => void save({ confluence: { email: email.trim() } })} /></Field>
        <Field label="API token" hint={`Cloud: id.atlassian.com › Security › API tokens${fromEnv("key")}`}><SecretInput set={c.keySet} onSave={(key) => void save({ confluence: { key } })} /></Field>
        <Field label="Check" hint="Asks Confluence who the key is."><TestButton path="/settings/test-confluence" /></Field>
      </Card>
    </div>
  );
}

function Settings() {
  const s = useSettings();
  // The tab in the address (?tab=ai).
  const search = Route.useSearch();
  const navigate = Route.useNavigate();
  const tab = (["general", "ai", "powerbi", "confluence"].includes(search.tab ?? "") ? search.tab : "general") as TabId;
  const setTab = (t: TabId) => void navigate({ search: { tab: t }, replace: true });
  const tabs = [
    { id: "general" as const, label: "General", icon: <PaletteIcon /> },
    { id: "ai" as const, label: "AI", icon: <BotIcon /> },
    { id: "powerbi" as const, label: "Power BI", icon: <span className="text-[11px] font-bold">BI</span> },
    { id: "confluence" as const, label: "Confluence", icon: <BookOpenTextIcon /> },
  ];
  return (
    <Page title="Settings" tabs={tabs} tab={tab} onTab={setTab}>
      <div className="mx-auto max-w-4xl p-6">{!s ? <Loading /> : tab === "general" ? <General s={s} /> : tab === "ai" ? <Ai s={s} /> : tab === "powerbi" ? <PowerBi s={s} /> : <Confluence s={s} />}</div>
    </Page>
  );
}
