/** One request of a sandbox's command line (JSON on the input) run here when the app is not running: scripts/hub.ts. */
import { closeBrowser } from "@server/capture/browser";
import { hubRun, type HubRequest } from "@server/sandbox/call";

const abort = new AbortController();
for (const s of ["SIGINT", "SIGTERM"] as const) process.on(s, () => abort.abort());
const req = (await Bun.stdin.json()) as HubRequest;
let out = "";
await hubRun(req, (l) => (l.type === "result" ? (out = JSON.stringify(l)) : console.log(JSON.stringify(l))), abort.signal);
await closeBrowser().catch(() => undefined);
// Written whole before the process ends (a pipe takes it by pieces).
await Bun.write(Bun.stdout, `\n${out}\n`);
process.exit(0);
