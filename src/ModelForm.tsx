import { useEffect, useState } from "react";
import { listModels } from "./ai/openai.ts";
import { isThisComputer, type ModelSettings, refuseAddress, refuseKey, refuseSettings, SERVER, SERVICES } from "./ai/settings.ts";

interface Props {
  settings: ModelSettings;
  /** Without one, everyone brings their own. */
  hasServerModel: boolean;
  onSave: (settings: ModelSettings) => void;
  onClose: () => void;
}

/** Password managers would offer a login for these fields and cover the form with it. */
const NOT_A_LOGIN = { autoComplete: "off", spellCheck: false, "data-1p-ignore": true, "data-lpignore": "true", "data-bwignore": true } as const;
const PAUSE = 600;

const ANTHROPIC = "Anthropic";
const OTHER = "Another service";

interface Draft {
  url: string;
  model: string;
  apiKey: string;
}

function draftOf(settings: ModelSettings): [service: string, draft: Draft] {
  if (settings.use === "claude") return [ANTHROPIC, { url: "", model: settings.model, apiKey: settings.apiKey }];
  if (settings.use === "other") return [SERVICES.find(({ url }) => url === settings.url)?.title ?? OTHER, settings];
  return [SERVICES[0].title, { url: SERVICES[0].url, model: "", apiKey: "" }];
}

export function ModelForm({ settings, hasServerModel, onSave, onClose }: Props) {
  const [wantsOwn, setOwn] = useState(settings.use !== "server");
  const isOwn = wantsOwn || !hasServerModel;
  const [service, setService] = useState(() => draftOf(settings)[0]);
  // Each service has its own draft, so that a key never goes to another one by accident.
  const [drafts, setDrafts] = useState<Record<string, Draft>>(() => Object.fromEntries([draftOf(settings)]));
  const [models, setModels] = useState<string[]>([]);
  const [error, setError] = useState<string | null>(null);

  const isClaude = service === ANTHROPIC;
  const draft = drafts[service] ?? { url: SERVICES.find(({ title }) => title === service)?.url ?? "", model: isClaude ? "claude-opus-5-6" : "", apiKey: "" };
  const { url, model, apiKey } = draft;
  const change = (part: Partial<Draft>) => setDrafts({ ...drafts, [service]: { ...draft, ...part } });

  // The service itself knows best which models it has.
  useEffect(() => {
    setModels([]);
    const [address, key] = [url.trim(), apiKey.trim()];
    if (!isOwn || isClaude || refuseAddress(address) || refuseKey(address, key)) return;
    const abort = new AbortController();
    const wait = setTimeout(() => void listModels(address, key, abort.signal).then((found) => !abort.signal.aborted && setModels(found)), PAUSE);
    return () => {
      clearTimeout(wait);
      abort.abort();
    };
  }, [isOwn, isClaude, url, apiKey]);

  const save = () => {
    const key = apiKey.trim();
    const next: ModelSettings = !isOwn
      ? SERVER
      : isClaude
        ? { use: "claude", model: model === "claude-sonnet-5-6" ? model : "claude-opus-5-6", apiKey: key }
        : { use: "other", url: url.trim(), model: model.trim(), apiKey: key };
    const reason = refuseSettings(next);
    setError(reason);
    if (!reason) onSave(next);
  };

  return (
    <form
      className="assistant"
      aria-label="Model"
      onSubmit={(event) => {
        event.preventDefault();
        save();
      }}
    >
      <h2>Model</h2>
      <p>The assistant and table extraction use this. Everything else works without AI.</p>
      {hasServerModel && (
        <fieldset className="choices">
          <legend className="sr-only">Who answers</legend>
          <label className="choice">
            <input type="radio" name="use" checked={!isOwn} onChange={() => setOwn(false)} />
            <span>
              <strong>This app's server</strong>
              <span className="muted">The model that whoever runs the server chose and pays for.</span>
            </span>
          </label>
          <label className="choice">
            <input type="radio" name="use" checked={isOwn} onChange={() => setOwn(true)} />
            <span>
              <strong>Your own key or model</strong>
              <span className="muted">Your browser asks the service directly, or a model on your computer.</span>
            </span>
          </label>
        </fieldset>
      )}
      {isOwn && (
        <>
          <label className="field">
            <span>Service</span>
            <select value={service} onChange={(event) => setService(event.target.value)}>
              {[ANTHROPIC, ...SERVICES.map(({ title }) => title), OTHER].map((title) => (
                <option key={title}>{title}</option>
              ))}
            </select>
          </label>
          {service === OTHER && (
            <label className="field">
              <span>Base URL</span>
              <input type="url" value={url} placeholder="https://api.example.com/v1" {...NOT_A_LOGIN} onChange={(event) => change({ url: event.target.value })} />
              <span className="muted">Any service that speaks OpenAI's Chat Completions.</span>
            </label>
          )}
          {isThisComputer(url) && !isThisComputer(location.href) && (
            <p className="muted">
              If your browser asks whether this site may reach your computer, allow it. The program also has to accept requests from {location.origin}
              {service.startsWith("Ollama") && `: start it with OLLAMA_ORIGINS=${location.origin}`}.
            </p>
          )}
          <label className="field">
            <span>{url.startsWith("http://") || service === OTHER ? "API key, if it needs one" : "API key"}</span>
            <input type="password" value={apiKey} {...NOT_A_LOGIN} onChange={(event) => change({ apiKey: event.target.value })} />
            <span className="muted">Kept unencrypted in this browser and sent only to {service === OTHER ? "that address" : service}. {hasServerModel && " Choose this app's server to forget it."}</span>
          </label>
          <label className="field">
            <span>Model</span>
            {isClaude ? (
              <select value={model} onChange={(event) => change({ model: event.target.value })}>
                <option value="claude-opus-5-6">Claude Opus 5.6</option>
                <option value="claude-sonnet-5-6">Claude Sonnet 5.6</option>
              </select>
            ) : (
              <>
                <input type="text" value={model} list="models" {...NOT_A_LOGIN} onChange={(event) => change({ model: event.target.value })} />
                <datalist id="models">
                  {models.map((name) => (
                    <option key={name} value={name} />
                  ))}
                </datalist>
                <span className="muted">
                  {models.length > 0 && `${models.length} to choose from. `}It has to support tools. To read a PDF or photo it has to accept files.
                </span>
              </>
            )}
          </label>
        </>
      )}
      {error && (
        <p className="field-error" role="alert">
          {error}
        </p>
      )}
      <div className="actions">
        <button type="submit" className="button button-primary">
          Save
        </button>
        {!hasServerModel && settings.use !== "server" && (
          <button type="button" className="button" onClick={() => onSave(SERVER)}>
            {settings.apiKey ? "Forget this key" : "Forget this model"}
          </button>
        )}
        <button type="button" className="button" onClick={onClose}>
          Cancel
        </button>
      </div>
    </form>
  );
}
