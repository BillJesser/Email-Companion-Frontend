import { useCallback, useMemo, useRef, useState } from "react";
import "./index.css";

// Use env only; no input field in UI.



const FUNCTION_URL = (import.meta.env.VITE_FUNCTION_URL || "").replace(/\/?$/, "/");

if (!FUNCTION_URL) {
  // Fail fast in dev if env is missing.
  // In prod builds, set the env var in your host (Vercel/Netlify/etc).
  // eslint-disable-next-line no-console
  console.error("VITE_FUNCTION_URL is not set.");
}

// put near the top of App.jsx
function toIsoZ(localValue) {
  if (!localValue) return "";
  // ensure seconds; datetime-local often returns "YYYY-MM-DDTHH:mm"
  const normalized = localValue.length === 16 ? localValue + ":00" : localValue;

  // Parse as local time; toISOString() converts to UTC correctly. No manual offset math!
  const dt = new Date(normalized);
  return dt.toISOString().replace(/\.\d{3}Z$/, "Z");
}



async function postJson(url, payload) {
  const res = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });

  const text = await res.text();
  let data;
  try {
    data = JSON.parse(text);
  } catch {
    throw new Error(`Non-JSON response (${res.status}): ${text}`);
  }

  // Unwrap {statusCode, body} if your Lambda returns API-style wrapper
  if (data && typeof data === "object" && "statusCode" in data && "body" in data) {
    try { data = JSON.parse(data.body); } catch { data = data.body; }
  }

  if (!res.ok) {
    const msg = typeof data?.error === "string" ? data.error : text;
    throw new Error(`${res.status}: ${msg}`);
  }

  return data;
}

function IsoField({ id, label, value, onChange }) {
  return (
    <div className="field">
      <label className="label" htmlFor={id}>{label}</label>
      <input
        id={id}
        className="input"
        type="datetime-local"
        value={value}
        onChange={(e) => onChange(e.target.value)}
        aria-label={label}
      />
    </div>
  );
}

function Copyable({ text, onCopied }) {
  const [copied, setCopied] = useState(false);
  return (
    <div className="copy-row">
      <code className="code">{text || "(none)"}</code>
      <button
        className={`btn btn-secondary ${copied ? "is-copied" : ""}`}
        onClick={async () => {
          if (!text) return;
          try {
            await navigator.clipboard.writeText(text);
            setCopied(true);
            onCopied?.();
            setTimeout(() => setCopied(false), 1200);
          } catch {/* ignore */}
        }}
        aria-label="Copy user code"
      >
        {copied ? "Copied" : "Copy"}
      </button>
    </div>
  );
}

export default function App() {
  const [busy, setBusy] = useState(false);
  const [status, setStatus] = useState("");
  const [error, setError] = useState("");
  const [device, setDevice] = useState(null);
  const [startVal, setStartVal] = useState("");
  const [endVal, setEndVal] = useState("");
  const pollTimer = useRef(null);
  const runIdRef = useRef(0);     // identifies the current polling run
  const doneRef = useRef(false);  // set to true once we finish successfully

  const canStartAuth = useMemo(() => !!FUNCTION_URL, []);
  const canRun = useMemo(
    () => !!(FUNCTION_URL && device?.device_code && startVal && endVal),
    [device, startVal, endVal]
  );

  const startAuth = useCallback(async () => {
    setError("");
    setStatus("Contacting service…");
    setBusy(true);
    try {
      const out = await postJson(FUNCTION_URL, { action: "start_auth" });
      setDevice(out); // has verification_uri(_complete), user_code, device_code, interval, expires_in
      setStatus("Got device code. Please complete Microsoft sign-in using the link and code below.");
    } catch (e) {
      setError(String(e));
      setStatus("");
    } finally {
      setBusy(false);
    }
  }, []);



const startProcessing = useCallback(async () => {
  setError("");

  if (!device?.device_code) {
    setError("Please sign in to your Outlook above.");
    return;
  }
  if (!startVal || !endVal) {
    setError("Please choose both a Start date and End date.");
    return;
  }

  // NEW: start a new run and reset done flag
  runIdRef.current += 1;
  const myRun = runIdRef.current;
  doneRef.current = false;

  setStatus("Processing emails… this can take a few minutes.");
  setBusy(true);

  const intervalMs = Math.max(1000, (device.interval || 5) * 1000);

  const tick = async () => {
    try {
      const out = await postJson(FUNCTION_URL, {
        action: "poll_and_run",
        device_code: device.device_code,
        start_date: toIsoZ(startVal),
        end_date: toIsoZ(endVal),
      });

      // Ignore late responses from a previous run
      if (myRun !== runIdRef.current) return;

      if (out?.status === "pending") {
        // Only show "processing" if we haven't already finished
        if (!doneRef.current) {
          setStatus("Processing emails… this can take a few minutes.");
        }
        return; // keep polling
      }
      if (out?.status === "expired") {
        setError("Please sign in to your Outlook above.");
        setStatus("");
        clearInterval(pollTimer.current);
        setBusy(false);
        return;
      }
      if (out?.status === "ok") {
        doneRef.current = true; // mark done so late 'pending' won't overwrite
        setStatus("Completed — check your inbox for the summary.");
        clearInterval(pollTimer.current); // Stop polling
        setBusy(false);
        return;
      }

      // Fallback (no explicit status but 200)
      doneRef.current = true;
      setStatus("Completed — check your inbox for the summary.");
      clearInterval(pollTimer.current); // Stop polling
      setBusy(false);

    } catch (e) {
      // Ignore late errors from earlier runs
      if (myRun !== runIdRef.current) return;

      const msg = String(e);
      if (msg.includes("410") || /expired/i.test(msg) || msg.includes("401")) {
        setError("Please sign in to your Outlook above.");
        setStatus("");
      } else if (msg.includes("202")) {
        if (!doneRef.current) setStatus("Processing emails… this can take a few minutes.");
      } else {
        setError(msg);
      }
      setBusy(false);
      clearInterval(pollTimer.current);
    }
  };

  clearInterval(pollTimer.current);
  await tick(); // run immediately
  pollTimer.current = setInterval(tick, intervalMs);
}, [device, startVal, endVal]);



  return (
    <div className="page">
      <main className="shell">
        <header className="header">
          <h1 className="title">Inbox Companion</h1>
          <p className="subtitle">Sign in with Microsoft → choose dates → get a task summary by email</p>
        </header>

        {/* Step 1: Start Microsoft sign-in (shows link + code) */}
        <section className="panel">
          <button
            className="btn btn-accent full"
            onClick={startAuth}
            disabled={!canStartAuth || busy}
          >
            {busy ? "Working…" : "Connect to Microsoft Outlook"}
          </button>

          {device && (
            <div className="device">
              <div className="row">
                <div className="key">Verification link</div>
                <div className="val">
                  <a
                    href={device.verification_uri_complete || device.verification_uri}
                    target="_blank" rel="noreferrer"
                  >
                    {device.verification_uri_complete || device.verification_uri}
                  </a>
                </div>
              </div>
              <div className="row">
                <div className="key">Code</div>
                <div className="val">
                  <Copyable
                    text={device.user_code}
                    onCopied={() => setStatus("Code copied to clipboard.")}
                  />
                </div>
              </div>
              <div className="row">
                <div className="key">Expires</div>
                <div className="val">in ~{device.expires_in || "?"}s</div>
              </div>
            </div>
          )}
        </section>

        {/* Step 2: Dates + run */}
        <section className="panel">
          <h2 className="h2">Choose date range & run</h2>
          <div className="grid-2">
            <IsoField id="start" label="Start date (UTC)" value={startVal} onChange={setStartVal} />
            <IsoField id="end" label="End date (UTC)" value={endVal} onChange={setEndVal} />
          </div>
          <button
            className="btn btn-primary full"
            onClick={startProcessing}
            disabled={!canRun || busy}
          >
            {busy ? "Processing…" : "Start Processing"}
          </button>
        </section>

        {status && <div className="status">{status}</div>}
        {error && <div className="error">Error: {error}</div>}

        <footer className="footer">
          <small>Ensure your Lambda Function URL has CORS enabled for this site. The app doesn’t store your data.</small>
        </footer>
      </main>
    </div>
  );
}
