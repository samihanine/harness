/**
 * Browser sessions: a random id in an HttpOnly cookie, kept in the database (session) and bound to a user once they
 * sign in to Microsoft (server/ms/auth.ts). Every API request runs as that user (`asUser`). A server only reachable
 * from this machine (HOST 127.0.0.1, the default) belongs to one person: a new browser session joins the user already
 * signed in, as the app did before it had users.
 */
import { asUser } from "./db";
import { row, run } from "./db";
import { defaultUserId } from "./ms/auth";

const COOKIE = "assistant_session";
const LOCAL = ["127.0.0.1", "localhost", "::1"].includes(process.env.HOST ?? "127.0.0.1");

export type Session = { id: string; userId?: number; cookie?: string };

export function sessionOf(req: Request): Session {
  const id = req.headers.get("cookie")?.match(new RegExp(`(?:^|;\\s*)${COOKIE}=([\\w-]{20,})`))?.[1];
  const known = id ? row<{ id: string; user_id: number | null }>("SELECT id, user_id FROM session WHERE id = ?", id) : undefined;
  if (known) {
    run("UPDATE session SET last_at = CURRENT_TIMESTAMP WHERE id = ?", known.id);
    if (!known.user_id && LOCAL) {
      const u = defaultUserId();
      if (u) (run("UPDATE session SET user_id = ? WHERE id = ?", u, known.id), (known.user_id = u));
    }
    return { id: known.id, userId: known.user_id ?? undefined };
  }
  const fresh = `${crypto.randomUUID()}${crypto.randomUUID()}`.replace(/-/g, "");
  const userId = LOCAL ? defaultUserId() : undefined;
  run("INSERT INTO session (id, user_id, last_at) VALUES (?, ?, CURRENT_TIMESTAMP)", fresh, userId ?? null);
  return { id: fresh, userId, cookie: `${COOKIE}=${fresh}; Path=/; HttpOnly; SameSite=Strict; Max-Age=31536000` };
}

/** Runs a request's handler as its session's user (none: only what needs no sign-in works). */
export async function withSession(req: Request, handler: (s: Session) => Promise<Response>): Promise<Response> {
  const s = sessionOf(req);
  const res = s.userId ? await asUser(s.userId, () => handler(s)) : await handler(s);
  if (s.cookie) res.headers.append("Set-Cookie", s.cookie);
  return res;
}
