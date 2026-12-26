import { useEffect, useState } from "react";
import { z } from "zod";

const Answer = z.object({ recipient: z.string() });

/** Who the app's server asks for people without a model of their own, or null while that isn't known. */
export function useServerModel(): string | null {
  const [recipient, setRecipient] = useState<string | null>(null);
  useEffect(() => {
    const abort = new AbortController();
    fetch("/api/model", { signal: abort.signal })
      .then(async (response) => setRecipient(Answer.parse(await response.json()).recipient))
      // Without an answer the app says "this app's server", which is always true.
      .catch(() => {});
    return () => abort.abort();
  }, []);
  return recipient;
}
