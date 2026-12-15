import { useEffect, useState } from "react";
import { HardDrive, Loader2, Plus, X } from "lucide-react";
import { Dialog } from "./Dialog";
import { useLibrary } from "../providers/LibraryProvider";
import { useToast } from "../providers/ToastProvider";
import { SUGGESTED_BLOSSOM_SERVERS, sanitizeServers } from "../lib/v2/blossom";

const OTHER = "other";

/**
 * Where sheets are stored. The list is the user's Blossom server list (a Nostr
 * kind 10063 event), shared with other Nostr apps such as Formstr Drive. Which servers
 * are ticked is kept on this device and on the account (NIP-78). Every ticked server gets every upload (replication).
 */
export function StorageServersDialog({
  open,
  onClose,
  welcome = false,
}: {
  open: boolean;
  onClose: () => void;
  /** Shown once after sign-in to an account with no servers yet: asks the user to pick one. */
  welcome?: boolean;
}) {
  const library = useLibrary();
  const { toast } = useToast();
  const [loaded, setLoaded] = useState<string[] | null>(null);
  const [servers, setServers] = useState<string[]>([]);
  const [unticked, setUnticked] = useState<string[]>([]);
  const [draft, setDraft] = useState("");
  /** The dropdown: "" (nothing picked), a suggested server, or OTHER to type an address. */
  const [choice, setChoice] = useState("");
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState("");

  useEffect(() => {
    if (!open) return;
    let cancelled = false;
    setLoaded(null);
    setDraft("");
    setChoice("");
    setError("");
    setUnticked(library.uploadPrefs.off);
    library
      .refreshBlossomServers()
      .then((list) => {
        if (cancelled) return;
        setLoaded(list);
        // Keep anything typed in while the lookup ran (an empty list takes the full timeout to arrive).
        setServers((current) => [...list, ...current.filter((url) => !list.includes(url))]);
      })
      .catch(() => {
        if (cancelled) return;
        setLoaded([]);
        setServers([]);
      });
    return () => {
      cancelled = true;
    };
    // Reload only when the dialog opens.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open]);

  const ticked = servers.filter((url) => !unticked.includes(url));
  const suggestions = SUGGESTED_BLOSSOM_SERVERS.filter(({ url }) => !servers.includes(url));
  /** The address the add row holds right now: the picked suggestion, or what was typed. */
  const picked = choice === OTHER ? draft.trim() : choice;

  const add = () => {
    const [clean] = sanitizeServers([picked]);
    if (!clean) {
      setError("Enter a server address that starts with https://");
      return;
    }
    setError("");
    if (!servers.includes(clean)) setServers([...servers, clean]);
    setUnticked(unticked.filter((url) => url !== clean));
    setDraft("");
    setChoice("");
  };

  const toggle = (url: string) =>
    setUnticked(unticked.includes(url) ? unticked.filter((item) => item !== url) : [...unticked, url]);

  const save = async () => {
    // A pending, valid address in the add row (picked or typed) counts as added.
    const pending = sanitizeServers([picked])[0];
    const next = pending && !servers.includes(pending) ? [...servers, pending] : servers;
    const before = loaded ?? [];
    const removed = before.filter((url) => !next.includes(url));
    const added = next.filter((url) => !before.includes(url));
    const nextOff = unticked.filter((url) => next.includes(url));
    setSaving(true);
    setError("");
    try {
      // Only the list itself is a Nostr event; skip the signer when it did not change.
      if (removed.length > 0 || added.length > 0) await library.saveBlossomServers(next, removed);
      library.saveUploadPrefs({ off: nextOff });
      toast("Storage servers saved.", "success");
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : "Couldn't save your servers.");
    } finally {
      setSaving(false);
    }
  };

  return (
    <Dialog
      open={open}
      onClose={saving ? () => {} : onClose}
      title={welcome ? "Choose where to store your sheets" : "Storage servers"}
      subtitle={
        welcome
          ? "Your account has no storage server yet. Sheets are encrypted, then saved to the Blossom servers you pick here."
          : "Spreadsheets are encrypted and stored on Blossom servers you choose."
      }
      size="md"
      footer={
        <div className="dialog-footer-row">
          <span />
          <div className="dialog-footer-actions">
            <button type="button" className="btn btn-ghost" disabled={saving} onClick={onClose}>
              {welcome ? "Later" : "Cancel"}
            </button>
            <button type="button" className="btn btn-primary" disabled={saving || loaded === null} onClick={save}>
              {saving ? <Loader2 size={16} className="spin" /> : <HardDrive size={16} />}
              Save servers
            </button>
          </div>
        </div>
      }
    >
      <div className="new-sheet-panel">
        <div className="field">
          <span className="field-label">Replicate my data to these servers</span>
          {loaded === null ? (
            <div className="server-empty">
              <Loader2 size={14} className="spin" /> Looking up your server list…
            </div>
          ) : servers.length === 0 ? (
            <div className="server-empty">No servers yet. Pick one below to save sheets.</div>
          ) : (
            <ul className="server-list">
              {servers.map((url) => (
                <li key={url}>
                  <label className="server-pick">
                    <input type="checkbox" checked={!unticked.includes(url)} onChange={() => toggle(url)} />
                    <span>{url}</span>
                  </label>
                  <button
                    type="button"
                    className="icon-btn"
                    title="Remove from my list"
                    aria-label={`Remove ${url}`}
                    onClick={() => setServers(servers.filter((item) => item !== url))}
                  >
                    <X size={15} />
                  </button>
                </li>
              ))}
            </ul>
          )}
          {servers.length > 0 && ticked.length === 0 && (
            <div className="form-error">Tick at least one server, or sheets can't be saved.</div>
          )}
        </div>

        {ticked.length >= 2 && (
          <div className="server-warning" role="alert">
            <strong>
              Your data is copied to all {ticked.length} ticked servers ({ticked.length}x).
            </strong>
            <small>
              Upload bandwidth and storage used are multiplied by {ticked.length}, and big sheets save slower. Tick a
              single server to store one copy and turn replication off.
            </small>
          </div>
        )}

        <div className="field">
          <label className="field-label" htmlFor="server-choice">
            Add a server
          </label>
          <div className="server-add">
            <select
              id="server-choice"
              value={choice}
              onChange={(event) => {
                setChoice(event.target.value);
                setError("");
              }}
            >
              <option value="">Choose a server…</option>
              {suggestions.map(({ url, note }) => (
                <option key={url} value={url}>
                  {new URL(url).host}
                  {note ? ` (${note})` : ""}
                </option>
              ))}
              <option value={OTHER}>Another server…</option>
            </select>
            {choice !== OTHER && (
              <button type="button" className="btn btn-outline" onClick={add} disabled={!choice}>
                <Plus size={15} /> Add
              </button>
            )}
          </div>
          {choice === OTHER && (
            <div className="server-add">
              <input
                autoFocus
                value={draft}
                placeholder="https://blossom.example.com"
                aria-label="Server address"
                onChange={(event) => setDraft(event.target.value)}
                onKeyDown={(event) => {
                  if (event.key === "Enter") {
                    event.preventDefault();
                    add();
                  }
                }}
              />
              <button type="button" className="btn btn-outline" onClick={add} disabled={!draft.trim()}>
                <Plus size={15} /> Add
              </button>
            </div>
          )}
        </div>

        <p className="server-note">
          The list is saved to your Nostr profile and shared with other apps that use Blossom; changing it asks your
          signer to approve one event. Unticked servers are still used to open sheets, just not to upload to. Which
          servers are ticked is saved to your account too, so a new device keeps your choice.
        </p>

        {error && <div className="form-error">{error}</div>}
      </div>
    </Dialog>
  );
}
