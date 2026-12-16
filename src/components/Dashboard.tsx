import { useEffect, useMemo, useRef, useState, type CSSProperties } from "react";
import { useNavigate } from "react-router-dom";
import {
  ChevronDown,
  Copy,
  Download,
  FileSpreadsheet,
  FolderOpen,
  Grid2X2,
  HardDrive,
  Info,
  KeyRound,
  Loader2,
  LockKeyhole,
  LogOut,
  Moon,
  MoreHorizontal,
  Plus,
  RefreshCw,
  Search,
  Sun,
  Trash2,
  Users,
} from "lucide-react";
import { Logo, LogoMark } from "./Logo";
import { Avatar } from "./Avatar";
import { Menu, MenuItem, MenuSeparator } from "./Menu";
import { Dialog } from "./Dialog";
import { NewSheetDialog } from "./NewSheetDialog";
import { fileStat, isDesktopApp, onOpenedFile, pickSpreadsheetFile, reopenFile, revealFile, type OpenedFile } from "../lib/platform";
import { folderCopyOf } from "../lib/storage/sheetsFolder";
import { StorageServersDialog } from "./StorageServersDialog";
import { FileInfoDialog } from "./FileInfoDialog";
import { useAuth } from "../providers/AuthProvider";
import { useLibrary } from "../providers/LibraryProvider";
import { useProfiles } from "../providers/ProfileProvider";
import { useToast } from "../providers/ToastProvider";
import { getTheme, setTheme } from "../lib/local";
import { kvGet, kvSet } from "../lib/storage/kv";
import { openUploadChoice } from "../lib/storage/cloudSync";
import { CloudUploadToggle } from "./CloudUploadToggle";
import { downloadText, formatBytes, formatRelativeTime, shortNpub } from "../lib/utils";
import { sheetPath } from "../lib/routes";
import type { LibraryEntry, SheetDocument } from "../lib/types";

type Filter = "all" | "owned" | "shared";
type Sort = "recent" | "name";

function SheetPreview({ color, seed }: { color: string; seed: string }) {
  const bars = useMemo(() => {
    let hash = 0;
    for (let i = 0; i < seed.length; i++) hash = (hash * 31 + seed.charCodeAt(i)) | 0;
    return Array.from({ length: 9 }, (_, index) => {
      const value = Math.abs(hash + index * 37) % 100;
      return 18 + (value % 52);
    });
  }, [seed]);
  return (
    <div className="sheet-preview" style={{ "--sheet-color": color } as CSSProperties}>
      <div className="sheet-preview-bar">
        <span />
        <span />
        <span />
      </div>
      <div className="sheet-preview-grid">
        {bars.map((width, index) => (
          <i key={index} style={{ width: `${width}%` }} />
        ))}
      </div>
      <div className="sheet-preview-lock">
        <LockKeyhole size={11} />
      </div>
    </div>
  );
}

/** `loginOpen`: the sign-in dialog is still up (a new account's recovery-key step); prompts wait for it. */
export function Dashboard({ loginOpen = false }: { loginOpen?: boolean }) {
  const auth = useAuth();
  const library = useLibrary();
  const profiles = useProfiles();
  const navigate = useNavigate();
  const { toast } = useToast();
  const [filter, setFilter] = useState<Filter>("all");
  const [sort, setSort] = useState<Sort>("recent");
  const [search, setSearch] = useState("");
  const [newOpen, setNewOpen] = useState(false);
  const desktop = isDesktopApp();
  const [storageOpen, setStorageOpen] = useState(false);
  const [storageWelcome, setStorageWelcome] = useState(false);
  const [needsServer, setNeedsServer] = useState(false);
  const [info, setInfo] = useState<{ doc: SheetDocument; savedAt: number } | null>(null);
  const [deleteTarget, setDeleteTarget] = useState<LibraryEntry | null>(null);
  const [deleting, setDeleting] = useState(false);
  const [theme, setThemeState] = useState<"light" | "dark">(getTheme);
  const searchRef = useRef<HTMLInputElement>(null);

  const userPubkey = auth.pubkey ?? "";
  const profile = profiles.profiles.get(userPubkey);
  const displayName = profile?.displayName || profile?.name || shortNpub(userPubkey);

  // After sign-in, an account with no storage server is asked to pick one, once per account on this device.
  useEffect(() => {
    if (!userPubkey) return;
    const key = `formstr-sheets:storage-prompted:${userPubkey}`;
    if (kvGet(key)) return;
    let stopped = false;
    void library.refreshBlossomServers().then((list) => {
      // Offline, an empty answer only means the relays couldn't be reached: ask next time instead.
      if (stopped || list.length > 0 || !navigator.onLine) return;
      setNeedsServer(true);
    });
    return () => {
      stopped = true;
    };
    // Once per signed-in account.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [userPubkey]);

  useEffect(() => {
    if (!needsServer || loginOpen) return;
    setNeedsServer(false);
    kvSet(`formstr-sheets:storage-prompted:${userPubkey}`, "1");
    setStorageWelcome(true);
    setStorageOpen(true);
  }, [needsServer, loginOpen, userPubkey]);

  /** Desktop: a spreadsheet on disk opens to be edited in place, like in Excel. */
  const openLocal = async (opened: OpenedFile) => {
    try {
      // With "Also upload to my servers" on, the file is kept on the user's storage servers too (uploaded in the background).
      const entry = await library.openLocalFile(opened, { cloud: openUploadChoice() });
      navigate(sheetPath(entry));
    } catch (err) {
      toast(err instanceof Error ? err.message : "Couldn't open that file.", "error");
    }
  };
  const openLocalRef = useRef(openLocal);
  openLocalRef.current = openLocal;

  const openFileDialog = async () => {
    try {
      const picked = await pickSpreadsheetFile();
      if (picked) await openLocalRef.current(picked);
    } catch (err) {
      toast(err instanceof Error ? err.message : "Couldn't open that file.", "error");
    }
  };

  // Desktop: a spreadsheet opened from the system (double-click, Open with, dropped on the window).
  useEffect(() => onOpenedFile((opened) => void openLocalRef.current(opened)), []);

  // Desktop: Ctrl+O (Cmd+O) opens a file.
  useEffect(() => {
    if (!desktop) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if ((event.ctrlKey || event.metaKey) && !event.shiftKey && event.key.toLowerCase() === "o") {
        event.preventDefault();
        void openFileDialog();
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
    // openFileDialog only reads refs.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [desktop]);

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === "/" && !(event.target instanceof HTMLInputElement) && !(event.target instanceof HTMLTextAreaElement)) {
        event.preventDefault();
        searchRef.current?.focus();
      }
    };
    document.addEventListener("keydown", onKeyDown);
    return () => document.removeEventListener("keydown", onKeyDown);
  }, []);

  useEffect(() => {
    const pubkeys = new Set<string>();
    for (const entry of library.entries) {
      if (entry.ownerPubkey) pubkeys.add(entry.ownerPubkey);
      for (const person of entry.sharedWith) pubkeys.add(person.pubkey);
    }
    if (pubkeys.size > 0) void profiles.ensureProfiles(Array.from(pubkeys));
  }, [library.entries, profiles]);

  const filtered = useMemo(() => {
    const term = search.trim().toLowerCase();
    const list = library.entries.filter((entry) => {
      if (filter === "owned" && entry.role !== "owner") return false;
      if (filter === "shared" && entry.role === "owner") return false;
      if (!term) return true;
      return (
        entry.title.toLowerCase().includes(term) ||
        (entry.ownerName ?? "").toLowerCase().includes(term) ||
        (entry.ownerPubkey ? profiles.profiles.get(entry.ownerPubkey)?.name ?? "" : "")
          .toLowerCase()
          .includes(term)
      );
    });
    return list.sort((a, b) => {
      if (sort === "name") return a.title.localeCompare(b.title);
      return (b.lastOpenedAt ?? b.updatedAt) - (a.lastOpenedAt ?? a.updatedAt);
    });
  }, [filter, library.entries, profiles.profiles, search, sort]);

  const openEntry = (entry: LibraryEntry) => {
    if (!entry.file) {
      navigate(sheetPath(entry));
      return;
    }
    // A file on disk is read again only if it changed since it was last opened or saved here.
    const file = entry.file;
    void fileStat(file.path)
      .then(async (stat) => {
        if (!stat) {
          toast(`${file.path} was moved or deleted. Its last version here is still in your list.`, "error");
          navigate(sheetPath(entry));
          return;
        }
        // (A CSV an earlier version opened as a small sheet goes through openLocalFile, which reads it again the
        // careful way, keeping its encoding and separator, unless it holds edits not written yet.)
        const legacyCsv = file.format === "csv" && !file.big;
        if (stat.size === file.size && stat.modified === file.modified && !legacyCsv) {
          navigate(sheetPath(entry));
          return;
        }
        // Reading a listed file again keeps its own choice about uploading (the switch is for files opened anew).
        const opened = await reopenFile(file.path);
        if (opened) navigate(sheetPath(await library.openLocalFile(opened)));
      })
      .catch((err) => toast(err instanceof Error ? err.message : "Couldn't open that file.", "error"));
  };

  // Loads the sheet's latest version (from this device or the network) so it can be measured.
  const showFileInfo = async (entry: LibraryEntry) => {
    toast("Loading file info…", "info");
    try {
      const loaded = await library.loadDocument(entry);
      setInfo({ doc: loaded.doc, savedAt: loaded.doc.updatedAt });
    } catch (err) {
      toast(err instanceof Error ? err.message : "Couldn't load this sheet.", "error");
    }
  };

  const copyLink = async (entry: LibraryEntry, mode: "view" | "edit") => {
    try {
      await navigator.clipboard.writeText(library.buildShareLink(entry, mode));
      toast(`${mode === "edit" ? "Edit" : "View"} link copied.`, "success");
    } catch {
      toast("Couldn't copy the link.", "error");
    }
  };

  const toggleTheme = () => {
    const next = theme === "light" ? "dark" : "light";
    setTheme(next);
    setThemeState(next);
  };

  const confirmDelete = async () => {
    if (!deleteTarget) return;
    setDeleting(true);
    try {
      await library.deleteSheet(deleteTarget);
      toast(
        deleteTarget.role === "owner" ? "Spreadsheet deleted." : "Removed from your sheets.",
        "success",
      );
      setDeleteTarget(null);
    } catch (err) {
      toast(err instanceof Error ? err.message : "Couldn't delete the sheet.", "error");
    } finally {
      setDeleting(false);
    }
  };

  const ownerLabel = (entry: LibraryEntry) => {
    if (entry.role === "owner") return "Private";
    if (!entry.ownerPubkey) return "Shared link";
    const owner = profiles.profiles.get(entry.ownerPubkey);
    return `Shared by ${owner?.displayName || owner?.name || entry.ownerName || shortNpub(entry.ownerPubkey)}`;
  };

  return (
    <div className="app-shell">
      <aside className="sidebar">
        <div className="sidebar-top">
          <Logo />
          <button type="button" className="btn btn-primary sidebar-new" onClick={() => setNewOpen(true)}>
            <Plus size={17} /> New sheet
          </button>
          {desktop && (
            <button
              type="button"
              className="btn btn-outline sidebar-new"
              title="Open a spreadsheet on this computer (Ctrl+O)"
              onClick={() => void openFileDialog()}
            >
              <FolderOpen size={17} /> Open file
            </button>
          )}
          {desktop && (
            <CloudUploadToggle
              onChange={(on) => {
                // Uploading needs a storage server: offer to add one right away.
                if (on && library.blossomServers.length === 0) setStorageOpen(true);
              }}
            />
          )}
          <nav className="sidebar-nav">
            <button
              type="button"
              className={filter === "all" ? "is-active" : ""}
              onClick={() => setFilter("all")}
            >
              <Grid2X2 size={17} />
              All sheets
              <span>{library.entries.length}</span>
            </button>
            <button
              type="button"
              className={filter === "owned" ? "is-active" : ""}
              onClick={() => setFilter("owned")}
            >
              <LockKeyhole size={17} />
              My sheets
              <span>{library.entries.filter((entry) => entry.role === "owner").length}</span>
            </button>
            <button
              type="button"
              className={filter === "shared" ? "is-active" : ""}
              onClick={() => setFilter("shared")}
            >
              <Users size={17} />
              Shared with me
              <span>{library.entries.filter((entry) => entry.role !== "owner").length}</span>
            </button>
          </nav>
        </div>

        <div className="sidebar-bottom">
          <div className="relay-card">
            <span className="relay-pulse" />
            <div>
              <strong>{auth.relays.length} relays</strong>
              <span>End-to-end encrypted</span>
            </div>
          </div>

          <Menu
            align="left"
            width={230}
            trigger={
              <button type="button" className="user-chip">
                <Avatar
                  size={32}
                  name={profile?.displayName || profile?.name || displayName}
                  picture={profile?.picture}
                />
                <span className="user-chip-copy">
                  <strong>{displayName}</strong>
                  <small>{shortNpub(userPubkey)}</small>
                </span>
                <ChevronDown size={15} />
              </button>
            }
          >
            {(close) => (
              <>
                <div className="menu-user-card">
                  <Avatar
                    size={38}
                    name={profile?.displayName || profile?.name || displayName}
                    picture={profile?.picture}
                  />
                  <div>
                    <strong>{displayName}</strong>
                    <small>{shortNpub(userPubkey)}</small>
                  </div>
                </div>
                <MenuSeparator />
                <MenuItem
                  icon={<Copy size={15} />}
                  label="Copy public key"
                  onClick={() => {
                    void navigator.clipboard.writeText(auth.npub ?? userPubkey);
                    toast("Public key copied.", "success");
                    close();
                  }}
                />
                {auth.account?.ncryptsec && (
                  <MenuItem
                    icon={<Download size={15} />}
                    label="Download recovery file"
                    onClick={() => {
                      void downloadText(
                        `formstr-sheets-recovery-${(auth.npub ?? userPubkey).slice(0, 12)}.txt`,
                        [
                          "Formstr Sheets — account recovery",
                          "",
                          `npub: ${auth.npub ?? userPubkey}`,
                          `ncryptsec: ${auth.account?.ncryptsec}`,
                          "",
                          "Keep this file offline. You need it and your passphrase to sign in on another device.",
                        ].join("\n"),
                      );
                      toast("Recovery file downloaded.", "success");
                      close();
                    }}
                  />
                )}
                <MenuItem
                  icon={<RefreshCw size={15} />}
                  label="Refresh library"
                  onClick={() => {
                    void library.refresh();
                    close();
                  }}
                />
                <MenuItem
                  icon={<HardDrive size={15} />}
                  label="Storage servers"
                  onClick={() => {
                    setStorageWelcome(false);
                    setStorageOpen(true);
                    close();
                  }}
                />
                <MenuItem
                  icon={theme === "light" ? <Moon size={15} /> : <Sun size={15} />}
                  label={theme === "light" ? "Dark mode" : "Light mode"}
                  onClick={() => {
                    toggleTheme();
                    close();
                  }}
                />
                <MenuSeparator />
                <MenuItem
                  icon={<LogOut size={15} />}
                  label="Sign out"
                  danger
                  onClick={() => {
                    close();
                    void auth.logout();
                  }}
                />
              </>
            )}
          </Menu>
        </div>
      </aside>

      <main className="dashboard">
        <header className="dashboard-header">
          <div>
            <span className="eyebrow">Your library</span>
            <h1>Sheets</h1>
            <p>Private grids, encrypted on your device and stored on servers you choose.</p>
          </div>
          <div className="dashboard-actions">
            <label className="search-field">
              <Search size={16} />
              <input
                ref={searchRef}
                value={search}
                placeholder="Search sheets"
                onChange={(event) => setSearch(event.target.value)}
              />
              <kbd>/</kbd>
            </label>
            <Menu
              width={170}
              trigger={
                <button type="button" className="btn btn-outline">
                  {sort === "recent" ? "Recent" : "Name"} <ChevronDown size={14} />
                </button>
              }
            >
              {(close) => (
                <>
                  <MenuItem
                    label="Recent"
                    active={sort === "recent"}
                    onClick={() => {
                      setSort("recent");
                      close();
                    }}
                  />
                  <MenuItem
                    label="Name"
                    active={sort === "name"}
                    onClick={() => {
                      setSort("name");
                      close();
                    }}
                  />
                </>
              )}
            </Menu>
            <button type="button" className="btn btn-primary" onClick={() => setNewOpen(true)}>
              <Plus size={16} /> New
            </button>
          </div>
        </header>

        {library.error && (
          <div className="banner banner-warning">
            <LockKeyhole size={16} />
            <span>{library.error}</span>
            <button type="button" className="btn btn-ghost btn-sm" onClick={() => void library.refresh()}>
              <RefreshCw size={14} /> Retry
            </button>
          </div>
        )}

        {library.loading && library.entries.length === 0 ? (
          <div className="sheet-grid">
            {Array.from({ length: 6 }, (_, index) => (
              <div className="sheet-card sheet-card-skeleton" key={index}>
                <div className="skeleton skeleton-preview" />
                <div className="skeleton skeleton-line" />
                <div className="skeleton skeleton-line skeleton-line-short" />
              </div>
            ))}
          </div>
        ) : filtered.length === 0 ? (
          <div className="empty-state">
            <div className="empty-art">
              <div className="empty-art-grid">
                {Array.from({ length: 12 }, (_, index) => (
                  <i key={index} className={index === 5 ? "is-accent" : ""} />
                ))}
              </div>
              <div className="empty-art-lock">
                <LockKeyhole size={18} />
              </div>
            </div>
            <h2>
              {search
                ? "No sheets match that search"
                : filter === "shared"
                  ? "Nothing shared with you yet"
                  : filter === "owned"
                    ? "No private sheets yet"
                    : "Your first sheet is a blank canvas"}
            </h2>
            <p>
              {search
                ? "Try a different title or clear the search."
                : "Start from scratch or borrow a template. Every cell is encrypted before it leaves this device."}
            </p>
            <div className="empty-actions">
              <button type="button" className="btn btn-primary" onClick={() => setNewOpen(true)}>
                <FileSpreadsheet size={16} /> Create a sheet
              </button>
              <button
                type="button"
                className="btn btn-outline"
                onClick={() => {
                  setFilter("all");
                  library.refresh();
                }}
              >
                <RefreshCw size={15} /> Refresh
              </button>
            </div>
          </div>
        ) : (
          <div className="sheet-grid">
            {filtered.map((entry) => {
              const ownerProfile = entry.ownerPubkey ? profiles.profiles.get(entry.ownerPubkey) : null;
              return (
                <article
                  key={entry.coordinate}
                  className="sheet-card"
                  tabIndex={0}
                  role="button"
                  onClick={() => openEntry(entry)}
                  onKeyDown={(event) => {
                    if (event.key === "Enter") openEntry(entry);
                  }}
                >
                  <SheetPreview color={entry.color || "#E5484D"} seed={entry.coordinate} />
                  <div className="sheet-card-body">
                    <div className="sheet-card-title-row">
                      <div>
                        <h3>{entry.title}</h3>
                        <p>{ownerLabel(entry)}</p>
                      </div>
                      <div onClick={(event) => event.stopPropagation()}>
                        <Menu
                          width={200}
                          trigger={
                            <button type="button" className="icon-btn" aria-label="Sheet actions">
                              <MoreHorizontal size={17} />
                            </button>
                          }
                        >
                          {(close) => (
                            <>
                              <MenuItem
                                icon={<FileSpreadsheet size={15} />}
                                label="Open"
                                onClick={() => {
                                  close();
                                  openEntry(entry);
                                }}
                              />
                              <MenuItem
                                icon={<Copy size={15} />}
                                label="Copy view link"
                                onClick={() => {
                                  close();
                                  void copyLink(entry, "view");
                                }}
                              />
                              {(entry.collab ? entry.collab.mode === "link" && !!entry.collab.linkWriteKey : !!entry.editKey) && (
                                <MenuItem
                                  icon={<KeyRound size={15} />}
                                  label="Copy edit link"
                                  onClick={() => {
                                    close();
                                    void copyLink(entry, "edit");
                                  }}
                                />
                              )}
                              {desktop && (entry.file || folderCopyOf(entry.coordinate)) && (
                                <MenuItem
                                  icon={<FolderOpen size={15} />}
                                  label="Show in folder"
                                  onClick={() => {
                                    close();
                                    const path = entry.file?.path ?? folderCopyOf(entry.coordinate)?.path;
                                    if (path) void revealFile(path).catch(() => toast("That file isn't there any more.", "error"));
                                  }}
                                />
                              )}
                              <MenuItem
                                icon={<Info size={15} />}
                                label="File info"
                                onClick={() => {
                                  close();
                                  void showFileInfo(entry);
                                }}
                              />
                              <MenuSeparator />
                              <MenuItem
                                icon={<Trash2 size={15} />}
                                label={entry.file ? "Remove from list" : entry.role === "owner" ? "Delete sheet" : "Remove from my sheets"}
                                danger
                                onClick={() => {
                                  close();
                                  setDeleteTarget(entry);
                                }}
                              />
                            </>
                          )}
                        </Menu>
                      </div>
                    </div>
                    <div className="sheet-card-meta">
                      <span className={`role-chip role-${entry.role}`}>
                        {entry.role === "owner" ? "Owner" : entry.role === "editor" ? "Editor" : "Viewer"}
                      </span>
                      {entry.file ? (
                        <span className="sheet-card-file" title={entry.file.path}>
                          <HardDrive size={12} /> On this computer
                        </span>
                      ) : entry.draft ? (
                        <span className="sheet-card-draft" title="Only on this device until you save it">
                          Not saved yet
                        </span>
                      ) : null}
                      {entry.storedBytes ? (
                        <span className="sheet-card-size" title="Encrypted size in storage">
                          {formatBytes(entry.storedBytes)}
                        </span>
                      ) : null}
                      <span className="sheet-card-stats">
                        <span>{formatRelativeTime(entry.lastOpenedAt ?? entry.updatedAt)}</span>
                      </span>
                      {entry.role !== "owner" && ownerProfile?.picture && (
                        <Avatar size={18} picture={ownerProfile.picture} name={ownerProfile.displayName} />
                      )}
                    </div>
                  </div>
                </article>
              );
            })}
            <button type="button" className="sheet-card sheet-card-new" onClick={() => setNewOpen(true)}>
              <span className="sheet-new-icon">
                <Plus size={20} />
              </span>
              <span>New spreadsheet</span>
            </button>
          </div>
        )}

        <button type="button" className="fab-new" onClick={() => setNewOpen(true)}>
          <Plus size={20} /> New sheet
        </button>

        <footer className="dashboard-footer">
          <LogoMark size={18} />
          <span>Encrypted with NIP-44 · Keys stay on your device</span>
          <button type="button" className="link-btn" onClick={toggleTheme}>
            {theme === "light" ? "Switch to dark" : "Switch to light"}
          </button>
        </footer>
      </main>

      <NewSheetDialog
        open={newOpen}
        onClose={() => setNewOpen(false)}
      />
      <StorageServersDialog open={storageOpen} welcome={storageWelcome} onClose={() => setStorageOpen(false)} />
      <FileInfoDialog
        open={info !== null}
        onClose={() => setInfo(null)}
        doc={info?.doc ?? null}
        lastSavedAt={info?.savedAt}
      />

      <Dialog
        open={!!deleteTarget}
        onClose={() => (deleting ? undefined : setDeleteTarget(null))}
        title={
          deleteTarget?.file
            ? "Remove this file from the list?"
            : deleteTarget?.role === "owner"
              ? "Delete this spreadsheet?"
              : "Remove from your sheets?"
        }
        subtitle={
          deleteTarget?.file
            ? `The file itself stays on your computer: ${deleteTarget.file.path}`
            : deleteTarget?.draft
            ? "It was never saved, so it only exists on this device."
            : deleteTarget?.role === "owner"
              ? "It is removed from your storage servers and relays. Anyone you shared it with may still have a copy."
              : "This only removes it from your library. The owner's access grants are unchanged."
        }
        size="sm"
        footer={
          <div className="dialog-footer-actions dialog-footer-end">
            <button type="button" className="btn btn-ghost" disabled={deleting} onClick={() => setDeleteTarget(null)}>
              Cancel
            </button>
            <button type="button" className="btn btn-danger" disabled={deleting} onClick={confirmDelete}>
              {deleting ? <Loader2 size={15} className="spin" /> : <Trash2 size={15} />}
              {deleteTarget?.role === "owner" && !deleteTarget.file ? "Delete" : "Remove"}
            </button>
          </div>
        }
      >
        <p className="dialog-copy">
          {deleteTarget?.title
            ? `“${deleteTarget.title}”${deleteTarget.role === "owner" ? " will be removed from your library." : " will no longer appear in Shared with me."}`
            : ""}
        </p>
      </Dialog>
    </div>
  );
}
