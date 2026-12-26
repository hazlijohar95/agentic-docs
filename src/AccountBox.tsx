import { useEffect, useRef, useState } from "react";
import { askForCode, signIn } from "./lib/account.ts";
import type { Account } from "./useAccount.ts";

interface Props {
  account: Account;
  /** Saves what is open, and tells whether that worked. */
  onSaveOpen: () => Promise<boolean>;
  onClose: () => void;
}

/** Signing in with a code by email, and what someone who is signed in can do with their account. */
export function AccountBox({ account, onSaveOpen, onClose }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [email, setEmail] = useState("");
  const [code, setCode] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const user = account.server?.user ?? null;

  useEffect(() => {
    dialog.current?.showModal();
  }, []);

  const attempt = async (work: () => Promise<void>) => {
    if (busy) return;
    setBusy(true);
    setError(null);
    try {
      await work();
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "That didn't work. Try again.");
    } finally {
      setBusy(false);
    }
  };

  const sendCode = () =>
    attempt(async () => {
      await askForCode(email.trim());
      setCode("");
    });
  const enter = (typed: string) =>
    attempt(async () => {
      await signIn(email.trim(), typed);
      await account.refresh();
      onClose();
    });

  const leave = () =>
    attempt(async () => {
      const isSaved = await onSaveOpen();
      const synced = await account.sync();
      const isSafe = isSaved && synced?.refused.length === 0 && (synced.isComplete || synced.newer.length > 0);
      if (!isSafe && !window.confirm("Some changes couldn't be saved to your account. Sign out anyway? Those files stay in this browser, and sync when you sign in here again.")) return;
      await account.leave();
      startAgain();
    });
  const remove = () =>
    attempt(async () => {
      if (!window.confirm("Delete your account and every file in it? This can't be undone. The files in this browser stay here.")) return;
      await onSaveOpen();
      await account.remove();
      startAgain();
    });

  return (
    <dialog ref={dialog} className="ask account" aria-label={user ? "Account" : "Sign in"} onClose={onClose} onClick={(event) => event.target === event.currentTarget && onClose()}>
      {user ? (
        <div className="account-body">
          <h2>Account</h2>
          <p>
            Signed in as <strong>{user.email}</strong>.
          </p>
          <p className="muted">Signing out takes your files and your AI key out of this browser. The files stay in your account.</p>
          <div className="account-actions">
            <button type="button" className="button button-primary" disabled={busy} onClick={() => void leave()}>
              Sign out
            </button>
            <button type="button" className="button" disabled={busy} onClick={() => void remove()}>
              Delete account
            </button>
            <button type="button" className="button" onClick={onClose}>
              Close
            </button>
          </div>
        </div>
      ) : (
        <form
          className="account-body"
          onSubmit={(event) => {
            event.preventDefault();
            void (code === null ? sendCode() : enter(code.replace(/\s/g, "")));
          }}
        >
          <h2>{code === null ? "Sign in or create an account" : "Check your email"}</h2>
          {code === null ? (
            <>
              <p className="muted">Your files then open on every computer you sign in on. The files in this browser are saved to your account.</p>
              <label className="field">
                <span>Email</span>
                <input type="email" required autoFocus autoComplete="email" value={email} onChange={(event) => setEmail(event.target.value)} />
              </label>
            </>
          ) : (
            <>
              <p className="muted">
                We sent a code to <strong>{email.trim()}</strong>. It works for 5 minutes.
              </p>
              <label className="field">
                <span>Code</span>
                <input key="code" type="text" required autoFocus inputMode="numeric" autoComplete="one-time-code" maxLength={12} placeholder="8 digits" value={code} onChange={(event) => setCode(event.target.value)} />
              </label>
            </>
          )}
          {error && (
            <p className="field-error" role="alert">
              {error}
            </p>
          )}
          <div className="account-actions">
            <button type="submit" className="button button-primary" disabled={busy}>
              {code === null ? "Email me a code" : "Sign in"}
            </button>
            {code !== null && (
              <button
                type="button"
                className="button"
                disabled={busy}
                onClick={() => {
                  setCode(null);
                  setError(null);
                }}
              >
                Back
              </button>
            )}
            <button type="button" className="button" onClick={onClose}>
              Cancel
            </button>
          </div>
        </form>
      )}
      {user && error && (
        <p className="account-body field-error" role="alert">
          {error}
        </p>
      )}
    </dialog>
  );
}

/** Everything open belongs to whoever just left. */
function startAgain() {
  history.replaceState(null, "", location.pathname);
  location.reload();
}
