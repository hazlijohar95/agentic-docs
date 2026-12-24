/** The access key from the environment, or null when none is set. A key that is easy to guess stops the server. */
export function readKey(value = process.env.AGENTIC_DOCS_API_KEY): string | null {
  const key = value?.trim();
  if (!key) return null;
  if (!/^[A-Za-z0-9._~+/-]{24,}=*$/.test(key)) {
    throw new Error("AGENTIC_DOCS_API_KEY needs at least 24 letters, digits or . _ ~ + / - characters. `openssl rand -hex 32` makes one.");
  }
  return key;
}
