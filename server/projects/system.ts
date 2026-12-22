/**
 * The computer's own programs, started by the server: the system's folder dialog (a project's folder), a file opened
 * in its application (Excel for a workbook), and the scripts the assistant writes (Python, JavaScript, shell) run in
 * the project's folder — after the user approved them, without the app's secrets in their environment.
 */
import { mkdir, rm, writeFile } from "node:fs/promises";
import { extname, join } from "node:path";
import { DATA_DIR } from "../settings";

const text = (s: ReadableStream<Uint8Array> | undefined) => (s ? new Response(s).text() : Promise.resolve(""));

/** The system's "choose a folder" dialog: its path, undefined when cancelled; throws when none can be opened. */
export async function pickFolder(): Promise<string | undefined> {
  const title = "Choose the project's folder";
  const ps = `[Console]::OutputEncoding=[Text.Encoding]::UTF8; Add-Type -AssemblyName System.Windows.Forms; $o = New-Object System.Windows.Forms.Form; $o.TopMost = $true; $d = New-Object System.Windows.Forms.FolderBrowserDialog; $d.Description = "${title}"; if ($d.ShowDialog($o) -eq 'OK') { Write-Output $d.SelectedPath }`;
  const command =
    process.platform === "win32" ? ["powershell.exe", "-NoProfile", "-STA", "-Command", ps]
    : process.platform === "darwin" ? ["osascript", "-e", 'tell application "System Events" to activate', "-e", `POSIX path of (choose folder with prompt "${title}")`]
    : Bun.which("zenity") && (process.env.DISPLAY || process.env.WAYLAND_DISPLAY) ? ["zenity", "--file-selection", "--directory", `--title=${title}`]
    : Bun.which("kdialog") && (process.env.DISPLAY || process.env.WAYLAND_DISPLAY) ? ["kdialog", "--getexistingdirectory", "."]
    : undefined;
  if (!command) throw new Error("No folder dialog on this computer: type the folder's path, or choose it in the list.");
  const p = Bun.spawn(command, { stdout: "pipe", stderr: "pipe" });
  const [out, err, code] = await Promise.all([text(p.stdout), text(p.stderr), p.exited]);
  const path = out.trim().replace(/(.)\/$/, "$1");
  if (!path && code && process.platform === "win32") throw new Error(`The folder dialog did not open: ${err.trim().slice(0, 300)}`);
  return path || undefined;
}

const PROGRAMS = /^\.(exe|com|bat|cmd|ps1|psm1|vbs|vbe|js|jse|wsf|wsh|hta|msi|msp|scr|lnk|reg|jar|sh|command|app|desktop|cpl|py|pyw)$/i;

/** Opens a file in its application, or a folder in the file manager. Programs and scripts are never started this way. */
export function openInSystem(path: string) {
  if (PROGRAMS.test(extname(path))) throw Object.assign(new Error("A program or a script is not opened from here."), { status: 400 });
  const command = process.platform === "win32" ? ["rundll32.exe", "url.dll,FileProtocolHandler", path] : process.platform === "darwin" ? ["open", path] : Bun.which("xdg-open") ? ["xdg-open", path] : undefined;
  if (!command) throw new Error("This computer has no program to open files.");
  Bun.spawn(command, { stdout: "ignore", stderr: "ignore", stdin: "ignore" }).unref();
}

export const LANGUAGES = ["python", "javascript", "shell"] as const;
export type Language = (typeof LANGUAGES)[number];

/** The environment of a script: the computer's, without what the app keeps secret. */
export function cleanEnv() {
  const env: Record<string, string> = {};
  for (const [k, v] of Object.entries(process.env)) if (v !== undefined && !/^(ANTHROPIC_|CLAUDE|MAIA_|VITE_MAIA|CONFLUENCE_|HUB_|OKTA_|MS_|AZURE_)|TOKEN|SECRET|PASSWORD|API_?KEY/i.test(k)) env[k] = v;
  return env;
}

/** The program that runs a language here, with its arguments before the script's file. */
function runner(language: Language): { command: string[]; ext: string; env?: Record<string, string> } {
  if (language === "python") {
    const py = Bun.which("python3") ?? Bun.which("python") ?? Bun.which("py");
    if (!py) throw new Error("Python is not installed on this computer: write the script in javascript (Bun: node modules such as fs and path are there), or ask the user to install Python.");
    return { command: [py, "-X", "utf8"], ext: "py" };
  }
  // Bun itself (the server's executable acts as Bun with this variable).
  if (language === "javascript") return { command: [process.execPath, "run"], ext: "ts", env: { BUN_BE_BUN: "1" } };
  if (process.platform === "win32") return { command: ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File"], ext: "ps1" };
  return { command: [Bun.which("bash") ?? "sh"], ext: "sh" };
}

const MAX_OUTPUT = 24_000;
const clip = (s: string) => (s.length > MAX_OUTPUT ? `${s.slice(0, MAX_OUTPUT / 2)}\n…[${s.length - MAX_OUTPUT} characters left out]…\n${s.slice(-MAX_OUTPUT / 2)}` : s);

/** Runs a script in a folder; its output (both streams) and exit code. Stopped after `seconds` or when aborted. */
export async function runScript(o: { language: Language; code: string; cwd: string; args?: string[]; seconds?: number; signal?: AbortSignal }) {
  const r = runner(o.language);
  const dir = join(DATA_DIR, "scripts");
  await mkdir(dir, { recursive: true });
  const file = join(dir, `${crypto.randomUUID()}.${r.ext}`);
  // PowerShell 5 reads a script without BOM in the system's own encoding.
  await writeFile(file, r.ext === "ps1" ? `\ufeff${o.code}` : o.code);
  const seconds = Math.min(o.seconds ?? 120, 1800);
  const started = Date.now();
  let stopped: string | undefined;
  const p = Bun.spawn([...r.command, file, ...(o.args ?? [])], { cwd: o.cwd, env: { ...cleanEnv(), PYTHONPATH: o.cwd, PYTHONIOENCODING: "utf-8", PYTHONDONTWRITEBYTECODE: "1", ...r.env }, stdin: "ignore", stdout: "pipe", stderr: "pipe", detached: process.platform !== "win32" });
  // The script and what it started.
  const kill = (why: string) => {
    stopped ??= why;
    if (process.platform === "win32") Bun.spawn(["taskkill", "/PID", String(p.pid), "/T", "/F"], { stdout: "ignore", stderr: "ignore" });
    else try { process.kill(-p.pid, "SIGKILL"); } catch { p.kill(9); }
  };
  const timer = setTimeout(() => kill(`stopped after ${seconds} s`), seconds * 1000);
  const onAbort = () => kill("stopped by the user");
  o.signal?.addEventListener("abort", onAbort);
  if (o.signal?.aborted) onAbort();
  try {
    const [out, err, code] = await Promise.all([text(p.stdout), text(p.stderr), p.exited]);
    return { out: clip(out), err: clip(err), code, stopped, ms: Date.now() - started };
  } finally {
    clearTimeout(timer);
    o.signal?.removeEventListener("abort", onAbort);
    await rm(file, { force: true });
  }
}
