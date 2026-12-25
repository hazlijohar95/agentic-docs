/** The longest address that mail servers accept. */
const MAX_EMAIL = 254;
const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;
const MAX_BODY = 4_096;

const TABLE = "CREATE TABLE IF NOT EXISTS waitlist (email TEXT PRIMARY KEY, joined_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP) WITHOUT ROWID";

/** The page itself is a static file, so only the waitlist form gets here. */
export default {
  async fetch(request, env): Promise<Response> {
    const url = new URL(request.url);
    if (url.pathname !== "/api/waitlist") return new Response("Not found", { status: 404 });
    if (request.method !== "POST") return new Response("Method not allowed", { status: 405, headers: { Allow: "POST" } });
    // Browsers always send Origin with a POST, so another site can't sign people up from its own pages.
    if (request.headers.get("Origin") !== url.origin) return new Response("Forbidden", { status: 403 });

    const answer = await join(request, env);
    if (request.headers.get("Accept")?.includes("application/json")) return Response.json(answer, { status: answer.status });
    // Without JavaScript the browser submits the form itself. The page shows the message that the address points to.
    const shown = answer.ok ? "joined" : answer.status === 400 || answer.status === 413 ? "not-joined" : "not-saved";
    return Response.redirect(`${url.origin}/#${shown}`, 303);
  },
} satisfies ExportedHandler<Env>;

interface Answer {
  ok: boolean;
  status: number;
  message: string;
}

const refuse = (status: number, message: string): Answer => ({ ok: false, status, message });
const JOINED: Answer = { ok: true, status: 200, message: "You’re on the list." };

async function join(request: Request, env: Env): Promise<Answer> {
  if (Number(request.headers.get("Content-Length") ?? Infinity) > MAX_BODY) return refuse(413, "That is too long for an email address.");
  const { success } = await env.SIGNUPS.limit({ key: request.headers.get("CF-Connecting-IP") ?? "unknown" });
  if (!success) return refuse(429, "Too many tries from your network. Wait a minute, then try again.");

  const form = await request.formData().catch(() => null);
  const email = form?.get("email");
  if (!form || typeof email !== "string") return refuse(400, "Enter your email address.");
  // People can't see this field, so only a program fills it in.
  if (form.get("website")) return JOINED;

  const address = email.trim().toLowerCase();
  if (address.length > MAX_EMAIL || !EMAIL.test(address)) return refuse(400, "That doesn’t look like an email address. Check it for a typo.");

  try {
    // The answer is the same for someone who already joined, so it doesn't reveal who is on the list.
    await env.DB.batch([env.DB.prepare(TABLE), env.DB.prepare("INSERT INTO waitlist (email) VALUES (?) ON CONFLICT DO NOTHING").bind(address)]);
  } catch (cause) {
    console.error("The waitlist could not be saved.", cause);
    return refuse(500, "We couldn’t save that. Try again in a moment.");
  }
  return JOINED;
}
