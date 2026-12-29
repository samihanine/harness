/**
 * Microsoft sign-in, on the server, per user: a device-code sign-in with the Microsoft Office public client (no app
 * registration, no admin consent, any tenant), started from a browser's session and finished in the background; the
 * account becomes a user of the app (server/db: user) and its session is bound to it. The refresh token stays in the
 * database (ms_token); access tokens for Power BI, Fabric and Graph are asked from it when needed, as the user of the
 * request (`currentUserId`). The browser only receives a Power BI token to embed reports (the embedding SDK needs it).
 */
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { DATA_DIR } from "../settings";
import { currentUserId, maybeUserId, row, run } from "../db";

const CLIENT_ID = "d3590ed6-52b3-4102-aeff-aad2292ab01c"; // Microsoft Office (public client)
const LOGIN = "https://login.microsoftonline.com/organizations/oauth2/v2.0";
export const SCOPES = {
  powerbi: "https://analysis.windows.net/powerbi/api/.default",
  fabric: "https://api.fabric.microsoft.com/.default",
  graph: "https://graph.microsoft.com/.default",
} as const;
export type Service = keyof typeof SCOPES;

type Pending = { userCode: string; verificationUri: string; expiresAt: number; error?: string };
/** Sign-ins waiting for the user to enter their code, by browser session. */
const pending = new Map<string, Pending>();
/** Access tokens by user and service. */
const cache = new Map<string, { token: string; expiresAt: number }>();

const post = async (endpoint: string, params: Record<string, string>, signal?: AbortSignal) => (await (await fetch(`${LOGIN}/${endpoint}`, { method: "POST", body: new URLSearchParams(params), signal })).json()) as Record<string, any>;
const scopeOf = (s: Service) => `${SCOPES[s]} offline_access openid profile`;

export class SignInRequired extends Error {
  status = 401;
  constructor() {
    super("Not signed in to Microsoft: sign in from Settings › Power BI.");
  }
}

const refreshOf = (userId: number) => row<{ refresh_token: string }>("SELECT refresh_token FROM ms_token WHERE user_id = ?", userId)?.refresh_token;
const keepRefresh = (userId: number, token: string) => run("INSERT INTO ms_token (user_id, refresh_token, updated_at) VALUES (?, ?, CURRENT_TIMESTAMP) ON CONFLICT(user_id) DO UPDATE SET refresh_token = excluded.refresh_token, updated_at = CURRENT_TIMESTAMP", userId, token);

/** An access token for a service, as the current user (throws SignInRequired when they are not signed in). */
export async function accessToken(service: Service, signal?: AbortSignal): Promise<string> {
  signal?.throwIfAborted();
  const userId = maybeUserId();
  if (!userId) throw new SignInRequired();
  const key = `${userId}:${service}`;
  const hit = cache.get(key);
  if (hit && hit.expiresAt > Date.now()) return hit.token;
  const refresh = refreshOf(userId);
  if (!refresh) throw new SignInRequired();
  const t = await post("token", { client_id: CLIENT_ID, grant_type: "refresh_token", refresh_token: refresh, scope: scopeOf(service) }, signal);
  if (!t.access_token) {
    if (/invalid_grant|interaction_required/.test(t.error)) throw new SignInRequired();
    throw new Error(t.error_description ?? t.error ?? "Token refused");
  }
  if (t.refresh_token && t.refresh_token !== refresh) keepRefresh(userId, t.refresh_token);
  cache.set(key, { token: t.access_token, expiresAt: Date.now() + (t.expires_in - 300) * 1000 });
  return t.access_token;
}

/** The account a token is for: its Entra id (the id of the user in Graph) and name. */
export async function tokenAccount(service: Service): Promise<{ id: string; displayName: string }> {
  const claims = JSON.parse(Buffer.from((await accessToken(service)).split(".")[1] ?? "", "base64url").toString() || "{}") as { oid?: string; name?: string };
  if (!claims.oid) throw new Error("The Microsoft sign-in does not say whose it is: sign in again.");
  return { id: claims.oid, displayName: claims.name ?? "" };
}

/** The Power BI token and its expiry, for the browser's embeds. */
export async function embedToken() {
  const token = await accessToken("powerbi");
  return { token, expiresAt: cache.get(`${currentUserId()}:powerbi`)!.expiresAt };
}

export async function authStatus(sessionId: string): Promise<{ signedIn: boolean; account?: string; name?: string; userId?: number; signIn?: Pending; error?: string }> {
  const userId = maybeUserId();
  const p = pending.get(sessionId);
  const waiting = p && p.expiresAt > Date.now() ? p : undefined;
  if (!userId) return { signedIn: false, signIn: waiting };
  try {
    await accessToken("powerbi");
    const u = row<{ account: string; name: string | null }>("SELECT account, name FROM user WHERE id = ?", userId);
    return { signedIn: true, account: u?.account, name: u?.name ?? undefined, userId };
  } catch (e) {
    if (e instanceof SignInRequired) return { signedIn: false, signIn: waiting };
    return { signedIn: false, error: e instanceof Error ? e.message : String(e) };
  }
}

/** The user of an account (made at its first sign-in). */
export function userOf(account: string, name?: string): number {
  run("INSERT INTO user (account, name) VALUES (?, ?) ON CONFLICT(account) DO UPDATE SET name = COALESCE(excluded.name, user.name)", account.toLowerCase(), name ?? null);
  return row<{ id: number }>("SELECT id FROM user WHERE account = ?", account.toLowerCase())!.id;
}

/** Starts a device-code sign-in for a browser session (one at a time); it finishes in the background and binds the session. */
export async function signIn(sessionId: string) {
  const p0 = pending.get(sessionId);
  if (p0 && p0.expiresAt > Date.now() && !p0.error) return p0;
  const d = await post("devicecode", { client_id: CLIENT_ID, scope: scopeOf("powerbi") });
  if (!d.device_code) throw new Error(d.error_description ?? "Could not start the sign-in");
  const p: Pending = { userCode: d.user_code, verificationUri: d.verification_uri, expiresAt: Date.now() + d.expires_in * 1000 };
  pending.set(sessionId, p);
  void (async () => {
    let interval = Number(d.interval ?? 5);
    while (pending.get(sessionId) === p && p.expiresAt > Date.now()) {
      await new Promise((r) => setTimeout(r, interval * 1000));
      const t = await post("token", { client_id: CLIENT_ID, grant_type: "urn:ietf:params:oauth:grant-type:device_code", device_code: d.device_code }).catch(() => ({ error: "authorization_pending" }) as Record<string, any>);
      if (t.error === "authorization_pending") continue;
      if (t.error === "slow_down") interval += 5;
      else if (t.access_token) {
        const claims = JSON.parse(Buffer.from(t.access_token.split(".")[1], "base64url").toString());
        const userId = userOf(claims.upn ?? claims.unique_name ?? claims.oid, claims.name);
        keepRefresh(userId, t.refresh_token);
        for (const k of [...cache.keys()]) if (k.startsWith(`${userId}:`)) cache.delete(k);
        run("UPDATE session SET user_id = ? WHERE id = ?", userId, sessionId);
        pending.delete(sessionId);
        return;
      } else return void (p.error = t.error_description ?? "Sign-in failed");
    }
  })();
  return p;
}

/** Signs this browser out (the user's token stays for their other sessions and their Teams assistants). */
export function signOut(sessionId: string) {
  run("UPDATE session SET user_id = NULL WHERE id = ?", sessionId);
  pending.delete(sessionId);
}

/**
 * A sign-in kept by an earlier version (.local/tokens.json) becomes the first user, so a single-user install keeps
 * working; the checks (scripts/checks) run as that user too.
 */
export function defaultUserId(): number | undefined {
  const first = row<{ id: number }>("SELECT user_id AS id FROM ms_token ORDER BY updated_at DESC LIMIT 1");
  if (first) return first.id;
  const file = join(DATA_DIR, "tokens.json");
  if (!existsSync(file)) return undefined;
  try {
    const old = JSON.parse(readFileSync(file, "utf8")) as { refreshToken?: string; account?: string };
    if (!old.refreshToken) return undefined;
    const id = userOf(old.account ?? "user@local");
    keepRefresh(id, old.refreshToken);
    return id;
  } catch {
    return undefined;
  }
}
