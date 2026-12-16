import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { useLocation, useNavigate, useParams } from "react-router-dom";
import type { Event } from "nostr-tools";
import {
  AlertTriangle,
  ArrowLeft,
  CheckCircle2,
  CloudOff,
  CloudUpload,
  Copy,
  Eye,
  FileDown,
  FileSpreadsheet,
  FolderOpen,
  HardDrive,
  Info,
  KeyRound,
  Loader2,
  LockKeyhole,
  MoreHorizontal,
  RefreshCw,
  Save,
  Share2,
  Trash2,
} from "lucide-react";
import { AUTOSAVE_DELAY_MS, AUTOSAVE_ENABLED } from "../lib/constants";
import type { BigSheetStore } from "../lib/v2/bigSheet";
import { NoStorageServerError, OPEN_MAX_CELLS, SheetTooLargeToOpenError, type SheetRootV2, type SheetSize } from "../lib/v2/root";
import { BigSheetView, type BigFileHandle, type BigStatus } from "./BigSheetView";
import { openingFile, type OpeningFile } from "../lib/storage/bigLocal";
import { Avatar } from "./Avatar";
import { Dialog } from "./Dialog";
import { Menu, MenuItem, MenuSeparator } from "./Menu";
import { LogoMark } from "./Logo";
import { ShareDialog } from "./ShareDialog";
import { StorageServersDialog } from "./StorageServersDialog";
import { FileInfoDialog } from "./FileInfoDialog";
import { useAuth } from "../providers/AuthProvider";
import { useLibrary } from "../providers/LibraryProvider";
import { useProfiles } from "../providers/ProfileProvider";
import { useToast } from "../providers/ToastProvider";
import { saveDocCache } from "../lib/local";
import { collectReferencedPubkeys } from "../lib/workbook";
import { exportActiveSheetCsv, exportSpreadsheet } from "../lib/xlsx";
import { fileStat, isDesktopApp, pickSavePath, reopenFile, revealFile, wholeFile, type FileStat, type OpenedFile } from "../lib/platform";
import { acceptFolderCopy, changedFolderCopy, folderCopyOf } from "../lib/storage/sheetsFolder";
import { kvGet, kvSet } from "../lib/storage/kv";
import { cloudSyncStatus, cloudUploadOwed, onCloudSyncStatus } from "../lib/storage/cloudSync";
import { createWorkbookFromFortune } from "../lib/workbook";
import { formatRelativeTime, shortNpub } from "../lib/utils";
import type { LibraryEntry, LoadedDocument, SaveState, SheetDocument } from "../lib/types";
import { canWrite, isCollab } from "../lib/collab/sheetCollab";
import { sheetPath } from "../lib/routes";
import type { TheirVersion } from "../lib/collab/merge";

type RemoteUpdate = { doc: SheetDocument; event: Event };

/** A file changed outside the app: a local-file sheet's own file, or a cloud sheet's copy in the sheets folder. */
type OutsideChange = { kind: "file" | "copy"; path: string; stat: FileStat };

/** The user closed the "before you save over this file" question without saving. */
class SaveCancelled extends Error {}

/** Reads a spreadsheet file into a workbook (local files and folder copies changed outside the app). */
async function workbookFromFile(opened: OpenedFile, title: string): Promise<SheetDocument> {
  const { parseSpreadsheetFile } = await import("../lib/xlsx");
  const imported = await parseSpreadsheetFile(await wholeFile(opened), title);
  if (imported.sheets.length === 0) throw new Error("This file has no worksheets.");
  return { ...createWorkbookFromFortune(title, imported.sheets), title };
}

/** How long the check against the relays may take before it counts as not confirmed (and is tried again later). */
const CHECK_TIMEOUT_MS = 60_000;

/** A local file sheet autosaves only a recovery copy on this device, this soon after an edit. */
const FILE_RECOVERY_DELAY_MS = 3000;

/** Do two documents hold the same sheets (ignoring when they were saved)? */
function sameContent(a: SheetDocument, b: SheetDocument): boolean {
  return JSON.stringify(a.sheets) === JSON.stringify(b.sheets);
}

/** Status bar: the upload of a file that is also kept on the user's storage servers (lib/storage/cloudSync.ts). */
function CloudSyncLabel({ coordinate, onRetry }: { coordinate: string; onRetry: () => void }) {
  const [status, setStatus] = useState(() => cloudSyncStatus(coordinate));
  useEffect(() => {
    setStatus(cloudSyncStatus(coordinate));
    return onCloudSyncStatus(() => setStatus(cloudSyncStatus(coordinate)));
  }, [coordinate]);
  // Re-render each minute so "uploaded 2 min ago" stays true.
  const [, tick] = useState(0);
  useEffect(() => {
    const timer = window.setInterval(() => tick((n) => n + 1), 60_000);
    return () => window.clearInterval(timer);
  }, []);
  if (!status && cloudUploadOwed(coordinate)) {
    return (
      <span className="statusbar-cloud is-failed">
        <CloudOff size={11} /> Not uploaded yet ·{" "}
        <button type="button" onClick={onRetry}>
          Upload now
        </button>
      </span>
    );
  }
  if (!status) {
    return (
      <span className="statusbar-cloud">
        <CloudUpload size={11} /> On your servers too
      </span>
    );
  }
  if (status.state === "uploading") {
    return (
      <span className="statusbar-cloud is-uploading">
        <Loader2 size={11} className="spin" /> Uploading to your servers
        {status.total ? ` (${Math.round(((status.done ?? 0) / status.total) * 100)}%)` : "…"}
      </span>
    );
  }
  if (status.state === "uploaded") {
    return (
      <span className="statusbar-cloud is-uploaded">
        <CheckCircle2 size={11} /> Uploaded {formatRelativeTime(status.at).toLowerCase()}
      </span>
    );
  }
  return (
    <span className="statusbar-cloud is-failed" title={status.error}>
      <CloudOff size={11} /> Upload failed ·{" "}
      <button type="button" onClick={onRetry}>
        Try again
      </button>
    </span>
  );
}

function roleRank(role: LibraryEntry["role"]): number {
  return role === "owner" ? 2 : role === "editor" ? 1 : 0;
}

function saveLabel(state: SaveState, lastSavedAt?: number): string {
  switch (state) {
    case "saving":
      return "Saving…";
    case "draft":
      return "Not saved yet";
    case "unsaved":
      return AUTOSAVE_ENABLED ? "Unsaved changes" : "Unsaved changes - press Ctrl+S to save";
    case "offline":
      return "Saved locally";
    case "readonly":
      return "View only";
    case "saved":
      return lastSavedAt ? `Saved ${formatRelativeTime(lastSavedAt).toLowerCase()}` : "Saved";
    default:
      return "Loading…";
  }
}

export function Editor() {
  const { naddr = "" } = useParams<{ naddr: string }>();
  const location = useLocation();
  const navigate = useNavigate();
  const auth = useAuth();
  const library = useLibrary();
  const profiles = useProfiles();
  const { toast } = useToast();

  const existing = library.getEntryByNaddr(naddr);
  const parsedLink = useMemo(
    () => library.parseShareLink(naddr, location.hash),
    [library.parseShareLink, location.hash, naddr],
  );
  const entry = useMemo<LibraryEntry | null>(() => {
    if (!existing) return parsedLink;
    if (!parsedLink) return existing;
    return {
      ...existing,
      ...parsedLink,
      role: roleRank(parsedLink.role) > roleRank(existing.role) ? parsedLink.role : existing.role,
      editKey: parsedLink.editKey ?? existing.editKey,
      viewKey: parsedLink.viewKey || existing.viewKey,
      title: existing.title || parsedLink.title,
      ownerPubkey: existing.ownerPubkey || parsedLink.ownerPubkey,
      ownerName: existing.ownerName ?? parsedLink.ownerName,
      ownerPicture: existing.ownerPicture ?? parsedLink.ownerPicture,
      color: existing.color ?? parsedLink.color,
      sharedWith: existing.sharedWith,
      source: existing.source ?? parsedLink.source,
      lastEventAt: existing.lastEventAt ?? parsedLink.lastEventAt,
      lastEventId: existing.lastEventId ?? parsedLink.lastEventId,
    };
  }, [existing, parsedLink]);
  const entryKey = entry ? `${entry.coordinate}|${entry.viewKey}|${entry.editKey ?? ""}|${entry.role}|${entry.collab?.linkWriteKey ?? ""}` : "";
  const entryRef = useRef<LibraryEntry | null>(entry);

  // A file kept on the user's servers too whose last upload didn't finish (failed, or the app closed during it):
  // tried again when the sheet opens, in the background.
  const syncCoordinate = entry?.file?.cloud ? entry.coordinate : null;
  useEffect(() => {
    if (!syncCoordinate || !cloudUploadOwed(syncCoordinate) || cloudSyncStatus(syncCoordinate)?.state === "uploading") return;
    const current = entryRef.current;
    if (current?.coordinate === syncCoordinate) void library.syncFileToCloud(current);
    // Once per sheet opened.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [syncCoordinate]);

  const [sheetDocument, setSheetDocument] = useState<SheetDocument | null>(null);
  const documentRef = useRef<SheetDocument | null>(null);
  const [title, setTitle] = useState("");
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState("");
  // Set when the sheet is too big for the editor: shown instead of the grid, nothing is downloaded.
  const [tooLarge, setTooLarge] = useState<SheetSize | null>(null);
  const [bigRoot, setBigRoot] = useState<SheetRootV2 | null>(null);
  /** A big file still being read: bigRoot is what is read so far, and the sheet fills in from this. */
  const [bigOpening, setBigOpening] = useState<OpeningFile | null>(null);
  /** Bumped to open the sheet again from scratch (a big file read again turned out not to be big any more). */
  const [reopenCount, setReopenCount] = useState(0);
  // A big sheet's own status (see BigSheetView), and a short "Loaded" once a download has finished.
  const [bigStatus, setBigStatus] = useState<BigStatus>("saved");
  const [justLoaded, setJustLoaded] = useState(false);
  const prevBigStatus = useRef<BigStatus>("saved");
  useEffect(() => {
    const was = prevBigStatus.current;
    prevBigStatus.current = bigStatus;
    if (was === "loading" && bigStatus !== "loading") {
      setJustLoaded(true);
      const timer = window.setTimeout(() => setJustLoaded(false), 1600);
      return () => window.clearTimeout(timer);
    }
    setJustLoaded(false);
  }, [bigStatus]);
  const bigShown: BigStatus | "loaded" = bigStatus === "saved" && justLoaded ? "loaded" : bigStatus;
  const [saveState, setSaveState] = useState<SaveState>("idle");
  const saveStateRef = useRef<SaveState>("idle");
  const [lastSavedAt, setLastSavedAt] = useState<number | undefined>(undefined);
  const [dirty, setDirty] = useState(false);
  const dirtyRef = useRef(false);
  const [remoteUpdate, setRemoteUpdate] = useState<RemoteUpdate | null>(null);
  const [shareOpen, setShareOpen] = useState(false);
  const [deleteOpen, setDeleteOpen] = useState(false);
  const [storageOpen, setStorageOpen] = useState(false);
  const [infoDoc, setInfoDoc] = useState<SheetDocument | null>(null);
  const [deleting, setDeleting] = useState(false);
  // The grid's store: it holds the sheet being edited (every tab, every edit).
  const storeRef = useRef<BigSheetStore | null>(null);
  const applyingRemoteRef = useRef(false);
  const saveTimerRef = useRef<number | null>(null);
  const saveInFlightRef = useRef(false);
  const queuedSaveRef = useRef(false);
  const lastEventAtRef = useRef<number | undefined>(undefined);
  const lastEventIdRef = useRef<string | undefined>(undefined);
  const remoteCheckRef = useRef(false);
  const [outside, setOutside] = useState<OutsideChange | null>(null);
  /** Before the first save over a spreadsheet: what isn't kept. Resolves true to save. */
  const [fileWarning, setFileWarning] = useState<{ text: string; resolve: (go: boolean) => void } | null>(null);
  /** A sheet opened from this device's copy while the relays are still being asked for a newer version. */
  const refreshingRef = useRef(false);
  /** A save asked for during that check, run once it ends. */
  const saveAfterRefreshRef = useRef(false);
  /**
   * False while a sheet opened from this device's copy hasn't been checked against the relays yet (the check failed,
   * timed out, or is running): nothing is uploaded until it has, so a stale copy never replaces a newer version.
   */
  const verifiedRef = useRef(true);
  /** A newer version is on offer (the banner) while there are edits here: nothing is uploaded until the user picks. */
  const conflictRef = useRef(false);
  /** Goes up with every sheet opened, so a check that ends late knows it belongs to an earlier one. */
  const openGenRef = useRef(0);
  const takeRefreshedRef = useRef<(latest: LoadedDocument) => Promise<boolean>>(async () => false);
  const runCheckRef = useRef<() => Promise<void>>(async () => {});
  const saveNowRef = useRef<(explicit?: boolean) => Promise<void>>(async () => {});
  const scheduleSaveRef = useRef<() => void>(() => {});
  const askedForServerRef = useRef(false);
  const authPubkeyRef = useRef(auth.pubkey);
  authPubkeyRef.current = auth.pubkey;
  /** Goes up with every title edit, so a save can tell that the title changed while it was running. */
  const titleSeqRef = useRef(0);

  const canEdit = !!entry && canWrite(entry);
  /** Collaborative sheets: other writers' versions for the grid to merge (docs/collaboration.md). */
  const [incoming, setIncoming] = useState<TheirVersion[]>([]);

  const updateSaveState = useCallback((next: SaveState) => {
    saveStateRef.current = next;
    setSaveState(next);
  }, []);

  useEffect(() => {
    entryRef.current = entry;
  }, [entry]);

  /** The workbook as it is right now: the grid's store (with every unsaved edit) under the title the editor holds. */
  const buildCurrentWorkbook = useCallback(async (currentDoc: SheetDocument, updatedAt = Date.now()): Promise<SheetDocument> => {
    const store = storeRef.current;
    if (!store) return { ...currentDoc, updatedAt };
    const built = await store.toDocument();
    // The store holds the title: a merge may have changed it (newest stamp wins).
    return { ...built, title: built.title || currentDoc.title, createdAt: currentDoc.createdAt, updatedAt };
  }, []);

  const markDirty = useCallback(() => {
    if (!dirtyRef.current) {
      dirtyRef.current = true;
      setDirty(true);
    }
    updateSaveState("unsaved");
  }, [updateSaveState]);

  /**
   * Saves the sheet. A cloud sheet uploads. A file on this computer is written to its file only when the user
   * saves (`explicit`: Ctrl+S, Save); otherwise its edits go to a recovery copy on this device, as in Office.
   */
  const saveNow = useCallback(async (explicit = false) => {
    const currentEntry = entryRef.current;
    // A big file on disk: its sheet stores edits by itself; saving means writing the file.
    if (currentEntry?.file?.big) {
      if (explicit) await saveBigFileRef.current();
      return;
    }
    const currentDoc = documentRef.current;
    if (!currentEntry || !canWrite(currentEntry) || !currentDoc) {
      if (currentEntry && !canWrite(currentEntry)) updateSaveState("readonly");
      return;
    }
    if (currentEntry.file && !explicit) {
      if (!dirtyRef.current) return;
      const recovered = await buildCurrentWorkbook(currentDoc, Date.now());
      documentRef.current = recovered;
      saveDocCache(currentEntry, recovered, { pending: true });
      return;
    }
    // Not yet checked against the relays, or a newer version waits for the user's choice: keep the edits on this
    // device only, and check (again) if nothing is checking now.
    if (!currentEntry.file && (refreshingRef.current || !verifiedRef.current || conflictRef.current)) {
      if (dirtyRef.current) {
        const kept = await buildCurrentWorkbook(currentDoc, Date.now());
        documentRef.current = kept;
        saveDocCache(currentEntry, kept, { pending: true });
      }
      if (refreshingRef.current) saveAfterRefreshRef.current = true;
      else if (!verifiedRef.current) void runCheckRef.current();
      return;
    }
    // Nothing was edited since the last save (or load): there is nothing to write, so no new version is published.
    // A failed save ("offline") still has its edits waiting, and is retried.
    if (!dirtyRef.current && saveStateRef.current !== "offline" && saveStateRef.current !== "draft") {
      if (saveTimerRef.current) {
        window.clearTimeout(saveTimerRef.current);
        saveTimerRef.current = null;
      }
      return;
    }
    if (refreshingRef.current) {
      saveAfterRefreshRef.current = true;
      return;
    }
    if (saveInFlightRef.current) {
      queuedSaveRef.current = true;
      return;
    }
    saveInFlightRef.current = true;
    if (saveTimerRef.current) {
      window.clearTimeout(saveTimerRef.current);
      saveTimerRef.current = null;
    }
    updateSaveState("saving");
    // What the save is about to write; an edit made while it runs is not part of it.
    const store = storeRef.current;
    const stamp = store?.changeCount;
    const titleStamp = titleSeqRef.current;
    let docToSave: SheetDocument = currentDoc;
    try {
      docToSave = await buildCurrentWorkbook(currentDoc, Date.now());
      documentRef.current = docToSave;
      if (currentEntry.file) {
        await writeLocalFileRef.current(currentEntry, docToSave);
      } else {
        const { event } = await library.saveDocument(currentEntry, docToSave);
        lastEventAtRef.current = event.created_at * 1000;
        lastEventIdRef.current = event.id;
      }
      const editedMeanwhile =
        (store && stamp !== undefined ? !store.markSaved(stamp) : false) || titleSeqRef.current !== titleStamp;
      setLastSavedAt(Date.now());
      if (editedMeanwhile) {
        // Typing went on during the upload: those edits are still unsaved, so the next save is scheduled.
        dirtyRef.current = true;
        setDirty(true);
        updateSaveState("unsaved");
        scheduleSaveRef.current();
      } else {
        setTitle(docToSave.title);
        dirtyRef.current = false;
        setDirty(false);
        updateSaveState("saved");
      }
      if (currentEntry.title !== docToSave.title && !currentEntry.file) {
        void library.updateTitle(currentEntry, docToSave.title).catch(() => {});
      }
    } catch (err) {
      dirtyRef.current = true;
      setDirty(true);
      if (currentEntry.file) {
        updateSaveState("unsaved");
        if (!(err instanceof SaveCancelled)) {
          toast(err instanceof Error ? err.message : "Couldn't save the file.", "error");
        }
        return;
      }
      updateSaveState("offline");
      // Every sheet is stored on storage servers: with none set up, saving is blocked until one is ticked (asked once).
      if (err instanceof NoStorageServerError && authPubkeyRef.current && !askedForServerRef.current) {
        askedForServerRef.current = true;
        setStorageOpen(true);
      }
      toast(
        err instanceof Error ? err.message : "Saved on this device. We'll try again when your storage servers and relays respond.",
        "error",
      );
    } finally {
      saveInFlightRef.current = false;
      if (queuedSaveRef.current) {
        queuedSaveRef.current = false;
        window.setTimeout(() => void saveNowRef.current(), 350);
      }
    }
  }, [buildCurrentWorkbook, library.saveDocument, library.updateTitle, toast, updateSaveState]);

  saveNowRef.current = saveNow;

  /**
   * Writes a local-file sheet to its file, or to `path` (Save as). The first save over a file asks once, saying
   * which parts of a spreadsheet the app doesn't write. An old .xls file is saved as .xlsx through Save as.
   */
  /** The first save over an existing file asks once, saying what the file loses. Throws SaveCancelled on "no". */
  const confirmFileWrite = async (writing: string, text: string) => {
    const warnedKey = `formstr-sheets:file-warned:${writing}`;
    // Only an existing file loses anything; a file this app made holds only what it writes.
    if (kvGet(warnedKey) || !(await fileStat(writing).catch(() => null))) return;
    const go = await new Promise<boolean>((resolve) => setFileWarning({ text, resolve }));
    setFileWarning(null);
    if (!go) throw new SaveCancelled();
    kvSet(warnedKey, "1");
  };

  /** Desktop: the sheet of a big file on disk (see BigSheetView), which writes the file. */
  const bigFileRef = useRef<BigFileHandle | null>(null);
  /** Writes a big file to its file, or to `path` (Save as), streaming. Reports problems itself. */
  const saveBigFileRef = useRef(async (_path?: string): Promise<boolean> => false);
  saveBigFileRef.current = async (path?: string) => {
    const currentEntry = entryRef.current;
    const handle = bigFileRef.current;
    if (!currentEntry?.file?.big || !handle) return false;
    const target = path ?? currentEntry.file.path;
    const format = /\.csv$/i.test(target) ? "csv" : "xlsx";
    const tabs = bigRoot?.tabs.length ?? 1;
    try {
      await confirmFileWrite(
        target,
        format === "csv"
          ? `A .csv file holds one sheet as plain values, so only the sheet you have open is saved${tabs > 1 ? ` (not the other ${tabs - 1})` : ""}, without formulas or formatting.`
          : "Formstr Sheets saves values, formulas, number formats, fonts, fills, borders, merged cells, column widths, row heights, frozen panes, links, dropdowns and conditional formatting. Charts, pictures, comments, pivot tables and macros in this file aren't kept. Use Save as to keep the original as it is.",
      );
      const stat = await handle.write(target, format);
      const updated = library.noteLocalFile(currentEntry, stat, path);
      if (updated) {
        entryRef.current = updated;
        setTitle(updated.title);
      }
      return true;
    } catch (err) {
      if (!(err instanceof SaveCancelled)) toast(err instanceof Error ? err.message : "Couldn't save the file.", "error");
      return false;
    }
  };

  const writeLocalFileRef = useRef(async (_entry: LibraryEntry, _doc: SheetDocument, _path?: string) => {});
  writeLocalFileRef.current = async (fileEntry: LibraryEntry, doc: SheetDocument, path?: string) => {
    const file = fileEntry.file;
    if (!file) return;
    let target = path;
    if (!target && file.format === "xls") {
      target = (await pickSavePath(`${doc.title}.xlsx`)) ?? undefined;
      if (!target) throw new SaveCancelled();
    }
    const writing = target ?? file.path;
    {
      const csv = /\.csv$/i.test(writing);
      const text = csv
        ? doc.sheets.length > 1
          ? `A .csv file holds one sheet, so only the sheet you have open is saved, as plain values. The other ${doc.sheets.length - 1} sheet${doc.sheets.length === 2 ? "" : "s"} stay${doc.sheets.length === 2 ? "s" : ""} here until you close the app; use Save as to keep them in an .xlsx file.`
          : "A .csv file holds plain values: formulas, formatting and column widths aren't saved in it."
        : "Formstr Sheets saves values, formulas, column widths, row heights, merged cells and dropdowns. Charts, pictures, comments, conditional formatting and other Excel features in this file aren't kept. Use Save as to keep the original as it is.";
      await confirmFileWrite(writing, text);
    }
    const updated = await library.saveLocalFile(fileEntry, doc, target);
    entryRef.current = updated;
    setTitle(updated.title);
  };

  /** Desktop: Save as. A local file then continues in the new file, like in Excel. */
  const saveAs = async () => {
    const currentEntry = entryRef.current;
    if (currentEntry?.file?.big) {
      const base = currentEntry.title || "Untitled";
      const path = await pickSavePath(`${base}.${currentEntry.file.format === "csv" ? "csv" : "xlsx"}`);
      if (path && (await saveBigFileRef.current(path))) toast(`Saved as ${path}`, "success");
      return;
    }
    const currentDoc = documentRef.current;
    if (!currentEntry?.file || !currentDoc) return;
    const base = currentDoc.title || "Untitled";
    const path = await pickSavePath(`${base}.${currentEntry.file.format === "csv" ? "csv" : "xlsx"}`);
    if (!path) return;
    try {
      const doc = await buildCurrentWorkbook(currentDoc, Date.now());
      documentRef.current = doc;
      await writeLocalFileRef.current(currentEntry, doc, path);
      storeRef.current?.markSaved(storeRef.current.changeCount);
      dirtyRef.current = false;
      setDirty(false);
      setLastSavedAt(Date.now());
      updateSaveState("saved");
      toast(`Saved as ${path}`, "success");
    } catch (err) {
      if (!(err instanceof SaveCancelled)) toast(err instanceof Error ? err.message : "Couldn't save the file.", "error");
    }
  };

  const saveAsRef = useRef(saveAs);
  saveAsRef.current = saveAs;

  /** A local file becomes a cloud sheet: uploaded now, then saved like any other sheet. The file stays as it is. */
  const moveToCloud = async () => {
    const currentEntry = entryRef.current;
    if (!currentEntry?.file) return;
    if (currentEntry.file.big) {
      const handle = bigFileRef.current;
      try {
        // Read-only during the move: an edit made while the chunks are copied would not be in the cloud copy.
        await handle?.pause();
        const moved = await library.moveBigFileToCloud(currentEntry);
        entryRef.current = moved.entry;
        setBigRoot(moved.root);
        toast("Moved to the cloud. Saves now go to your storage servers.", "success");
      } catch (err) {
        handle?.resume();
        toast(err instanceof Error ? err.message : "Couldn't move the file to the cloud.", "error");
      }
      return;
    }
    entryRef.current = library.moveFileToCloud(currentEntry);
    dirtyRef.current = true;
    updateSaveState("draft");
    await saveNowRef.current(true);
    if (saveStateRef.current === "saved") toast("Moved to the cloud. Saves now go to your storage servers.", "success");
  };

  /** Desktop: has this sheet's file (or its copy in the sheets folder) been changed outside the app? */
  const checkOutsideRef = useRef(async () => {});
  checkOutsideRef.current = async () => {
    const currentEntry = entryRef.current;
    if (!currentEntry || !isDesktopApp()) return;
    if (currentEntry.file) {
      const stat = await fileStat(currentEntry.file.path).catch(() => null);
      if (stat && (stat.size !== currentEntry.file.size || stat.modified !== currentEntry.file.modified)) {
        setOutside({ kind: "file", path: currentEntry.file.path, stat });
      }
      return;
    }
    const copy = await changedFolderCopy(currentEntry.coordinate).catch(() => null);
    if (copy) setOutside({ kind: "copy", path: copy.path, stat: copy });
  };

  /** Takes in a file's outside changes: the local file's new content, or the folder copy's as an edit to upload. */
  const loadOutside = async (change: OutsideChange) => {
    const currentEntry = entryRef.current;
    if (currentEntry?.file?.big && change.kind === "file") {
      // A big file is read again into new chunks; edits made here and not saved to it are dropped.
      const handle = bigFileRef.current;
      try {
        const opened = await reopenFile(change.path);
        if (!opened) throw new Error("The file isn't there any more.");
        // Read-only while the file is read again; on failure the sheet carries on as it was.
        await handle?.pause();
        const reloaded = await library.openLocalFile(opened, { reload: true });
        entryRef.current = reloaded;
        const state = await library.loadDocument(reloaded).then(
          () => null,
          (err: unknown) => (err instanceof SheetTooLargeToOpenError ? (err.root ?? null) : null),
        );
        setOutside(null);
        if (state) setBigRoot(state);
        // No longer big (rewritten smaller, say): the sheet opens again from the start, as an ordinary file.
        else setReopenCount((count) => count + 1);
        toast("Loaded the file again.", "info");
      } catch (err) {
        handle?.resume();
        toast(err instanceof Error ? err.message : "Couldn't read the file.", "error");
      }
      return;
    }
    if (currentEntry?.file?.format === "csv" && change.kind === "file") {
      // A CSV an earlier version opened as a small sheet: read again the careful way (it becomes a big-file sheet,
      // which keeps its encoding and separator), never with the small reader, which would rewrite it on save.
      try {
        const opened = await reopenFile(change.path);
        if (!opened) throw new Error("The file isn't there any more.");
        entryRef.current = await library.openLocalFile(opened, { reload: true });
        setOutside(null);
        setReopenCount((count) => count + 1);
        toast("Loaded the file again.", "info");
      } catch (err) {
        toast(err instanceof Error ? err.message : "Couldn't read the file.", "error");
      }
      return;
    }
    const currentDoc = documentRef.current;
    if (!currentEntry || !currentDoc) return;
    try {
      const opened = await reopenFile(change.path);
      if (!opened) throw new Error("The file isn't there any more.");
      const loaded = await workbookFromFile(opened, currentDoc.title);
      const activeId = storeRef.current?.root.activeSheetId;
      const prepared: SheetDocument = {
        ...loaded,
        createdAt: currentDoc.createdAt,
        activeSheetId: activeId && loaded.sheets.some((sheet) => sheet.id === activeId) ? activeId : loaded.activeSheetId,
      };
      const asEdit = change.kind === "copy";
      applyingRemoteRef.current = true;
      setSheetDocument(prepared);
      documentRef.current = prepared;
      saveDocCache(currentEntry, prepared, { pending: asEdit });
      window.setTimeout(() => {
        applyingRemoteRef.current = false;
      }, 500);
      if (change.kind === "file") {
        library.noteLocalFile(currentEntry, opened.stat ?? change.stat);
        dirtyRef.current = false;
        setDirty(false);
        updateSaveState("saved");
      } else {
        acceptFolderCopy(currentEntry.coordinate, opened.stat ?? change.stat);
        dirtyRef.current = true;
        setDirty(true);
        scheduleSaveRef.current();
      }
      setOutside(null);
      toast(asEdit ? "Loaded the changes from the file. They'll be saved to the cloud." : "Loaded the file again.", "info");
    } catch (err) {
      toast(err instanceof Error ? err.message : "Couldn't read the file.", "error");
    }
  };

  const ignoreOutside = (change: OutsideChange) => {
    const currentEntry = entryRef.current;
    if (currentEntry) {
      if (change.kind === "file") library.noteLocalFile(currentEntry, change.stat);
      else acceptFolderCopy(currentEntry.coordinate, change.stat);
    }
    setOutside(null);
  };

  // Desktop: look again whenever the window comes back to the front (the file may have been edited in Excel).
  useEffect(() => {
    if (!isDesktopApp()) return;
    const onFocus = () => void checkOutsideRef.current();
    window.addEventListener("focus", onFocus);
    return () => window.removeEventListener("focus", onFocus);
  }, []);

  const scheduleSave = useCallback(() => {
    if (!entryRef.current || !canWrite(entryRef.current)) return;
    updateSaveState("unsaved");
    // With autosave off a change only marks the sheet unsaved; the user saves explicitly.
    if (!AUTOSAVE_ENABLED) return;
    if (saveTimerRef.current) window.clearTimeout(saveTimerRef.current);
    saveTimerRef.current = window.setTimeout(
      () => {
        saveTimerRef.current = null;
        void saveNowRef.current();
      },
      entryRef.current.file ? FILE_RECOVERY_DELAY_MS : AUTOSAVE_DELAY_MS,
    );
  }, [updateSaveState]);
  scheduleSaveRef.current = scheduleSave;

  /** The grid has (or no longer has) unsaved changes. */
  const handleGridDirty = useCallback(
    (isDirty: boolean) => {
      if (!entryRef.current || !canWrite(entryRef.current) || applyingRemoteRef.current) return;
      if (isDirty) {
        markDirty();
        scheduleSave();
      } else {
        dirtyRef.current = false;
        setDirty(false);
        if (saveStateRef.current === "unsaved") updateSaveState("saved");
      }
    },
    [markDirty, scheduleSave, updateSaveState],
  );
  const gridHost = useMemo(
    () => ({
      onStore: (store: BigSheetStore) => {
        storeRef.current = store;
      },
      onDirtyChange: handleGridDirty,
      save: () => saveNowRef.current(true),
      saving: saveState === "saving",
      unsaved: saveState === "draft",
      // A merge may bring a newer title.
      onMerged: () => {
        const merged = storeRef.current?.root.title;
        if (merged && documentRef.current && merged !== documentRef.current.title) {
          documentRef.current = { ...documentRef.current, title: merged };
          setTitle(merged);
        }
      },
    }),
    [handleGridDirty, saveState],
  );

  const applyRemote = useCallback(
    (remoteDoc: SheetDocument, event: Event | null) => {
      const currentEntry = entryRef.current;
      if (!currentEntry) return;
      const activeId = storeRef.current?.root.activeSheetId;
      const prepared: SheetDocument =
        activeId && remoteDoc.sheets.some((sheet) => sheet.id === activeId)
          ? { ...remoteDoc, activeSheetId: activeId }
          : remoteDoc;
      applyingRemoteRef.current = true;
      // A new document makes the grid open it afresh.
      setSheetDocument(prepared);
      documentRef.current = prepared;
      setTitle(prepared.title);
      if (event) {
        lastEventAtRef.current = event.created_at * 1000;
        lastEventIdRef.current = event.id;
      }
      saveDocCache(currentEntry, prepared, {
        savedAt: event ? event.created_at * 1000 : Date.now(),
        eventCreatedAt: event ? event.created_at * 1000 : undefined,
        eventId: event?.id,
        pending: false,
      });
      dirtyRef.current = false;
      setDirty(false);
      updateSaveState(canWrite(currentEntry) ? "saved" : "readonly");
      setRemoteUpdate(null);
      conflictRef.current = false;
      const referenced = collectReferencedPubkeys(prepared);
      if (referenced.length > 0) void profiles.ensureProfiles(referenced);
      window.setTimeout(() => {
        applyingRemoteRef.current = false;
      }, 500);
      toast("Loaded the latest version.", "info");
    },
    [profiles.ensureProfiles, toast, updateSaveState],
  );

  /** A newer version than the edits here: offered in the banner, and nothing uploads until the user picks. */
  const offerRemote = useCallback((update: RemoteUpdate) => {
    conflictRef.current = true;
    setRemoteUpdate(update);
  }, []);

  /**
   * What the relays hold (loadDocument with `fresh`), for a sheet opened from this device's copy. The same version,
   * or the same content: nothing changes. Another version: it replaces the copy if nothing was edited here, or is
   * offered (the banner) if something was. Collaborative sheets also take the other writers' versions to merge.
   * Resolves false when the relays couldn't confirm anything (they had nothing for a sheet that was saved before).
   */
  takeRefreshedRef.current = async (latest: LoadedDocument) => {
    const currentEntry = entryRef.current;
    if (!currentEntry) return false;
    if (latest.versions?.length) {
      const arrived = latest.versions;
      setIncoming((list) => [...list, ...arrived.filter((v) => !list.some((known) => known.eventId === v.eventId))]);
    }
    const currentDoc = documentRef.current;
    const current = currentDoc ? await buildCurrentWorkbook(currentDoc, currentDoc.updatedAt) : null;
    if (!latest.event) {
      // Nothing came back for a sheet this device has seen saved: a relay timeout, not proof there is nothing newer.
      if (!isCollab(currentEntry) || latest.localOnly) return !lastEventIdRef.current;
      // A collaborative sheet with versions by others but none of mine yet: the newest one is the document.
      if (current && !sameContent(current, latest.doc) && !dirtyRef.current) applyRemote(latest.doc, null);
      return true;
    }
    const event = latest.event;
    if (event.id === lastEventIdRef.current) return true;
    if (current && sameContent(current, latest.doc)) {
      lastEventAtRef.current = Math.max(lastEventAtRef.current ?? 0, event.created_at * 1000);
      lastEventIdRef.current = event.id;
      return true;
    }
    // An older version than the one this copy came from changes nothing.
    if (lastEventAtRef.current && event.created_at * 1000 < lastEventAtRef.current) return true;
    if (!dirtyRef.current) applyRemote(latest.doc, event);
    else offerRemote({ doc: latest.doc, event });
    return true;
  };

  /**
   * Checks the open sheet against the relays (a sheet opened from this device's copy, or one whose check failed).
   * Uploads wait for it; once it has confirmed what the relays hold, edits waiting here are saved.
   */
  runCheckRef.current = async () => {
    const checking = entryRef.current;
    if (!checking || refreshingRef.current) return;
    const gen = openGenRef.current;
    refreshingRef.current = true;
    remoteCheckRef.current = true;
    let confirmed = false;
    try {
      const latest = await Promise.race([
        library.loadDocument(checking, { fresh: true }),
        new Promise<never>((_, reject) => window.setTimeout(() => reject(new Error("timeout")), CHECK_TIMEOUT_MS)),
      ]);
      if (gen !== openGenRef.current) return;
      confirmed = await takeRefreshedRef.current(latest);
    } catch {
      // Offline, a relay or storage server not answering, a version this device can't read: not confirmed.
    } finally {
      if (gen === openGenRef.current) {
        refreshingRef.current = false;
        remoteCheckRef.current = false;
        if (confirmed) verifiedRef.current = true;
        const waiting = saveAfterRefreshRef.current;
        saveAfterRefreshRef.current = false;
        if (!confirmed) {
          if (dirtyRef.current) updateSaveState("offline");
        } else if (!conflictRef.current && (waiting || dirtyRef.current) && AUTOSAVE_ENABLED && canWrite(checking)) {
          window.setTimeout(() => void saveNowRef.current(), 600);
        }
      }
    }
  };

  useEffect(() => {
    if (!entry) return;
    let cancelled = false;
    // A check still running for the sheet opened before belongs to it, not to this one.
    openGenRef.current += 1;
    refreshingRef.current = false;
    remoteCheckRef.current = false;
    saveAfterRefreshRef.current = false;
    verifiedRef.current = true;
    conflictRef.current = false;
    setLoading(true);
    setError("");
    setTooLarge(null);
    setBigRoot(null);
    setBigOpening(null);
    setRemoteUpdate(null);
    setSheetDocument(null);
    documentRef.current = null;
    setTitle("");
    setIncoming([]);
    storeRef.current = null;
    updateSaveState("idle");
    if (saveTimerRef.current) {
      window.clearTimeout(saveTimerRef.current);
      saveTimerRef.current = null;
    }

    const currentEntry = entry;
    const show = (result: LoadedDocument) => {
      const doc = result.doc;
      setSheetDocument(doc);
      documentRef.current = doc;
      setTitle(doc.title);
      setIncoming(result.versions ?? []);
      lastEventAtRef.current = result.event
        ? result.event.created_at * 1000
        : (result.cached?.eventCreatedAt ?? currentEntry.lastEventAt);
      lastEventIdRef.current = result.event?.id ?? result.cached?.eventId ?? currentEntry.lastEventId;
      setLastSavedAt(doc.updatedAt);
      const pending = !!result.pending;
      dirtyRef.current = pending;
      setDirty(pending);
      updateSaveState(
        currentEntry.file
          ? pending
            ? "unsaved"
            : "saved"
          : currentEntry.draft
          ? "draft"
          : result.localOnly || pending
            ? canWrite(currentEntry)
              ? "offline"
              : "readonly"
            : canWrite(currentEntry)
              ? "saved"
              : "readonly",
      );
      setLoading(false);
      const referenced = collectReferencedPubkeys(doc);
      if (referenced.length > 0) void profiles.ensureProfiles(referenced);
      if (currentEntry.source === "link" && auth.pubkey) library.addLinkEntry(currentEntry);
      void checkOutsideRef.current();
    };
    const failed = (err: unknown) => {
      setTooLarge(err instanceof SheetTooLargeToOpenError ? err.size : null);
      setBigRoot(err instanceof SheetTooLargeToOpenError ? (err.root ?? null) : null);
      const reading = err instanceof SheetTooLargeToOpenError && currentEntry.file?.big ? openingFile(currentEntry.coordinate) : undefined;
      setBigOpening(reading?.owns(err instanceof SheetTooLargeToOpenError ? err.root : null) ? reading : null);
      if (err instanceof SheetTooLargeToOpenError && err.root) setTitle(err.root.title);
      // A collaborative sheet opened in large-sheet mode merges the other writers' versions there.
      if (err instanceof SheetTooLargeToOpenError && isCollab(currentEntry) && !currentEntry.file && !currentEntry.draft) {
        void library.collabVersions(currentEntry).then((versions) => !cancelled && setIncoming(versions)).catch(() => {});
      }
      setError(err instanceof Error ? err.message : "Couldn't open this spreadsheet.");
      setLoading(false);
      // A big file on disk opens here too: it may have been changed outside the app.
      if (currentEntry.file) void checkOutsideRef.current();
    };
    const saveIfPending = (pending: boolean) => {
      if (AUTOSAVE_ENABLED && pending && canWrite(currentEntry)) {
        window.setTimeout(() => void saveNowRef.current(), 1200);
      }
    };

    void (async () => {
      // A copy on this device opens at once, like a file; the relays are asked afterwards (below).
      const cached = await library.loadCachedDocument(currentEntry).catch(() => null);
      if (cancelled) return;
      if (!cached) {
        try {
          const result = await library.loadDocument(currentEntry);
          if (cancelled) return;
          show(result);
          saveIfPending(!!result.pending);
        } catch (err) {
          if (!cancelled) failed(err);
        }
        return;
      }
      // Uploads wait for the check: a save from a stale copy would replace a newer version saved elsewhere.
      verifiedRef.current = false;
      show(cached);
      await runCheckRef.current();
    })();

    return () => {
      cancelled = true;
    };
  }, [
    auth.pubkey,
    entryKey,
    reopenCount,
    library.addLinkEntry,
    library.loadDocument,
    library.loadCachedDocument,
    profiles.ensureProfiles,
    updateSaveState,
  ]);

  useEffect(() => {
    if (!entry) return;
    const keys = [entry.ownerPubkey, ...entry.sharedWith.map((person) => person.pubkey)].filter(Boolean);
    if (keys.length > 0) void profiles.ensureProfiles(keys);
  }, [entry, profiles.ensureProfiles]);

  useEffect(() => {
    const currentEntry = entryRef.current;
    if (!currentEntry) return;
    return library.subscribeToEntry(currentEntry, (event) => {
      // Collaborative sheets merge what arrives; nobody is asked to choose between versions.
      if (isCollab(currentEntry)) {
        const version = library.readIncoming(entryRef.current ?? currentEntry, event);
        if (version) setIncoming((list) => (list.some((v) => v.eventId === version.eventId) ? list : [...list, version]));
        return;
      }
      if (event.id === lastEventIdRef.current) return;
      if (saveInFlightRef.current || applyingRemoteRef.current) return;
      if (lastEventAtRef.current && event.created_at * 1000 <= lastEventAtRef.current) return;
      const targetEntry = entryRef.current;
      if (!targetEntry) return;
      if (remoteCheckRef.current) return;
      remoteCheckRef.current = true;
      void library
        .fetchRemoteDocument(targetEntry)
        .then(async (result) => {
          if (!result) return;
          if (result.event.id === lastEventIdRef.current) return;
          if (lastEventAtRef.current && result.event.created_at * 1000 <= lastEventAtRef.current) return;
          const currentDoc = documentRef.current;
          const current = currentDoc ? await buildCurrentWorkbook(currentDoc, currentDoc.updatedAt) : null;
          if (current && sameContent(current, result.doc)) {
            lastEventAtRef.current = result.event.created_at * 1000;
            lastEventIdRef.current = result.event.id;
            return;
          }
          if (!dirtyRef.current) applyRemote(result.doc, result.event);
          else offerRemote(result);
        })
        .catch(() => {})
        .finally(() => {
          remoteCheckRef.current = false;
        });
    });
  }, [applyRemote, buildCurrentWorkbook, entryKey, library.fetchRemoteDocument, library.subscribeToEntry]);

  useEffect(() => {
    const onBeforeUnload = (event: BeforeUnloadEvent) => {
      if (!dirtyRef.current) return;
      event.preventDefault();
      event.returnValue = "";
    };
    const onVisibility = () => {
      if (AUTOSAVE_ENABLED && document.visibilityState === "hidden" && dirtyRef.current) void saveNowRef.current();
    };
    const onOnline = () => {
      if (AUTOSAVE_ENABLED && saveStateRef.current === "offline" && dirtyRef.current) void saveNowRef.current();
    };
    const onKeyDown = (event: KeyboardEvent) => {
      if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "s") {
        event.preventDefault();
        if (event.shiftKey && entryRef.current?.file) void saveAsRef.current();
        else void saveNowRef.current(true);
      }
    };
    window.addEventListener("beforeunload", onBeforeUnload);
    document.addEventListener("visibilitychange", onVisibility);
    window.addEventListener("online", onOnline);
    document.addEventListener("keydown", onKeyDown);
    return () => {
      window.removeEventListener("beforeunload", onBeforeUnload);
      document.removeEventListener("visibilitychange", onVisibility);
      window.removeEventListener("online", onOnline);
      document.removeEventListener("keydown", onKeyDown);
    };
  }, []);

  useEffect(() => {
    return () => {
      // The timer's save would run after the editor is gone, next to this one.
      if (saveTimerRef.current) {
        window.clearTimeout(saveTimerRef.current);
        saveTimerRef.current = null;
      }
      const currentEntry = entryRef.current;
      const currentDoc = documentRef.current;
      if (currentEntry && canWrite(currentEntry) && dirtyRef.current && currentDoc) {
        // Uploading needs a checked sheet with no newer version waiting for a choice; a file on this computer is
        // saved only by the user. Either way the edits are kept on this device, and offered again on reopening.
        const upload =
          AUTOSAVE_ENABLED && !currentEntry.file && verifiedRef.current && !refreshingRef.current && !conflictRef.current;
        void buildCurrentWorkbook(currentDoc, Date.now()).then((built) => {
          if (upload) void library.saveDocument(currentEntry, built).catch(() => {});
          else saveDocCache(currentEntry, built, { pending: true });
        });
      }
    };
  }, [buildCurrentWorkbook, library.saveDocument]);

  const handleTitleChange = (value: string) => {
    if (!entryRef.current || !canWrite(entryRef.current)) return;
    setTitle(value);
    if (!value.trim()) return;
    storeRef.current?.setTitle(value);
    if (documentRef.current) {
      if (documentRef.current.title === value) return; // the same title again is no edit
      documentRef.current = { ...documentRef.current, title: value };
    }
    titleSeqRef.current++;
    markDirty();
    scheduleSave();
  };

  const copyLink = async (mode: "view" | "edit") => {
    if (!entry) return;
    try {
      await navigator.clipboard.writeText(library.buildShareLink(entry, mode));
      toast(`${mode === "edit" ? "Edit" : "View"} link copied.`, "success");
    } catch {
      toast("Couldn't copy the link.", "error");
    }
  };

  const downloadXlsx = async () => {
    const currentDoc = documentRef.current;
    if (!currentDoc) return;
    try {
      await exportSpreadsheet(await buildCurrentWorkbook(currentDoc, Date.now()));
      toast("Workbook exported.", "success");
    } catch (err) {
      toast(err instanceof Error ? err.message : "Couldn't export this workbook.", "error");
    }
  };

  const downloadCsv = async () => {
    const currentDoc = documentRef.current;
    if (!currentDoc) return;
    try {
      await exportActiveSheetCsv(await buildCurrentWorkbook(currentDoc, Date.now()));
      toast("Current sheet exported.", "success");
    } catch (err) {
      toast(err instanceof Error ? err.message : "Couldn't export this sheet.", "error");
    }
  };

  const deleteSheet = async () => {
    if (!entry) return;
    setDeleting(true);
    try {
      await library.deleteSheet(entry);
      toast(entry.role === "owner" ? "Spreadsheet deleted." : "Removed from your sheets.", "success");
      navigate("/");
    } catch (err) {
      toast(err instanceof Error ? err.message : "Couldn't delete the sheet.", "error");
    } finally {
      setDeleting(false);
    }
  };

  const collaboratorAvatars = useMemo(() => {
    const map = new Map<string, { pubkey: string; name?: string; picture?: string }>();
    if (entry?.ownerPubkey) {
      const profile = profiles.profiles.get(entry.ownerPubkey);
      map.set(entry.ownerPubkey, {
        pubkey: entry.ownerPubkey,
        name: profile?.displayName || profile?.name || entry.ownerName,
        picture: profile?.picture || entry.ownerPicture,
      });
    }
    for (const person of entry?.sharedWith ?? []) {
      const profile = profiles.profiles.get(person.pubkey);
      map.set(person.pubkey, {
        pubkey: person.pubkey,
        name: profile?.displayName || profile?.name || person.name,
        picture: profile?.picture || person.picture,
      });
    }
    if (auth.pubkey && !map.has(auth.pubkey)) {
      const profile = profiles.profiles.get(auth.pubkey);
      map.set(auth.pubkey, {
        pubkey: auth.pubkey,
        name: profile?.displayName || profile?.name,
        picture: profile?.picture,
      });
    }
    return Array.from(map.values());
  }, [auth.pubkey, entry, profiles.profiles]);

  if (!entry && library.loading) {
    return (
      <div className="editor-loading">
        <LogoMark size={42} />
        <Loader2 size={20} className="spin" />
        <p>Opening your spreadsheet…</p>
      </div>
    );
  }

  if (!entry) {
    return (
      <div className="editor-error">
        <LogoMark size={42} />
        <h1>This sheet isn't available</h1>
        <p>
          The link may be missing its access key, or this account doesn't have a
          grant for it.
        </p>
        <div className="empty-actions">
          <button type="button" className="btn btn-primary" onClick={() => navigate("/")}>
            Back to sheets
          </button>
          {!auth.pubkey && (
            <button type="button" className="btn btn-outline" onClick={() => navigate("/")}>
              Sign in
            </button>
          )}
        </div>
      </div>
    );
  }

  const statusIcon: Record<SaveState, ReactNode> = {
    idle: <Loader2 size={14} className="spin" />,
    draft: <CloudUpload size={14} />,
    unsaved: <CloudUpload size={14} />,
    saving: <Loader2 size={14} className="spin" />,
    saved: <CheckCircle2 size={14} />,
    offline: <CloudOff size={14} />,
    readonly: <Eye size={14} />,
  };

  const roleLabel =
    entry.role === "owner" ? "Owner" : entry.role === "editor" ? "Editor" : "Viewer";

  return (
    <div className="editor-page">
      <header className="editor-topbar">
        <div className="editor-topbar-left">
          <button
            type="button"
            className="icon-btn"
            onClick={() => {
              if (
                !AUTOSAVE_ENABLED &&
                dirtyRef.current &&
                !window.confirm("You have unsaved changes. Leave without saving? (They stay as a local draft on this device.)")
              ) {
                return;
              }
              navigate("/");
            }}
            aria-label="Back to sheets"
          >
            <ArrowLeft size={18} />
          </button>
          <LogoMark size={28} />
          <div className="editor-title-block">
            <input
              className="editor-title-input"
              value={title}
              maxLength={80}
              readOnly={!canEdit}
              onChange={(event) => handleTitleChange(event.target.value)}
              onBlur={() => {
                if (!title.trim()) {
                  const fallback = documentRef.current?.title || entry.title || "Untitled spreadsheet";
                  setTitle(fallback);
                  if (documentRef.current) {
                    documentRef.current = { ...documentRef.current, title: fallback };
                  }
                }
              }}
              onKeyDown={(event) => {
                if (event.key === "Enter") (event.target as HTMLInputElement).blur();
              }}
              aria-label="Spreadsheet title"
            />
            <div className="editor-subline">
              <span className={`role-chip role-${entry.role}`}>{roleLabel}</span>
              {entry.source === "link" && (
                <span className="badge badge-muted">
                  <KeyRound size={11} /> Link access
                </span>
              )}
              {!auth.pubkey && <span className="badge badge-muted">Not signed in</span>}
              <span className="muted">{entry.title === title ? "Encrypted sheet" : "Encrypted sheet"}</span>
            </div>
          </div>
        </div>

        <div className="editor-topbar-right">
          <div className="collaborator-stack" title="People with access">
            {collaboratorAvatars.slice(0, 3).map((person) => (
              <Avatar
                key={person.pubkey}
                size={26}
                name={person.name || shortNpub(person.pubkey)}
                picture={person.picture}
                ring
              />
            ))}
            {collaboratorAvatars.length > 3 && (
              <span className="collaborator-more">+{collaboratorAvatars.length - 3}</span>
            )}
          </div>

          {bigRoot ? (
            // A sheet too big to open here reports what it is really doing: downloading rows, saving, waiting to be saved.
            <div className={`sync-status sync-${bigShown === "loaded" ? "saved" : bigShown === "loading" ? "idle" : bigShown}`}>
              {statusIcon[bigShown === "loaded" ? "saved" : bigShown === "loading" ? "idle" : bigShown]}
              <span>
                {{ loading: "Loading…", loaded: "Loaded", saving: "Saving…", unsaved: "Unsaved changes", saved: "Saved" }[bigShown]}
              </span>
            </div>
          ) : (
            <div className={`sync-status sync-${saveState}`}>
              {statusIcon[saveState]}
              <span>{saveLabel(saveState, lastSavedAt)}</span>
              {saveState === "offline" && (
                <button type="button" className="sync-retry" onClick={() => void saveNow(true)}>
                  Retry
                </button>
              )}
            </div>
          )}

          <button
            type="button"
            className="btn btn-outline"
            onClick={() => {
              // A grant points at the published sheet, so a sheet that was never saved is saved first.
              if (entryRef.current?.file) {
                toast("This sheet is a file on this computer. Move it to the cloud (in the ⋯ menu) to share it.", "info");
                return;
              }
              if (saveStateRef.current === "draft") void saveNow(true).then(() => saveStateRef.current === "saved" && setShareOpen(true));
              else setShareOpen(true);
            }}
          >
            <Share2 size={15} /> Share
          </button>

          <Menu
            width={252}
            trigger={
              <button type="button" className="icon-btn" aria-label="More actions">
                <MoreHorizontal size={18} />
              </button>
            }
          >
            {(close) => (
              <>
                <MenuItem
                  icon={entry.file ? <Save size={15} /> : <CloudUpload size={15} />}
                  label={entry.file ? "Save" : "Save now"}
                  shortcut="⌘S"
                  disabled={!canEdit || saveState === "saving"}
                  onClick={() => {
                    close();
                    void saveNow(true);
                  }}
                />
                {entry.file && (
                  <>
                    <MenuItem
                      icon={<Save size={15} />}
                      label="Save as…"
                      shortcut="⇧⌘S"
                      onClick={() => {
                        close();
                        void saveAs();
                      }}
                    />
                    <MenuItem
                      icon={entry.file.cloud ? <CloudOff size={15} /> : <CloudUpload size={15} />}
                      label={entry.file.cloud ? "Stop uploading to my servers" : "Also upload to my servers"}
                      onClick={() => {
                        close();
                        const on = !entry.file?.cloud;
                        if (on && library.blossomServers.length === 0) {
                          toast("Add a storage server first (Storage servers, on the home screen).", "error");
                          return;
                        }
                        const updated = library.setFileCloud(entry, on);
                        entryRef.current = updated;
                        toast(
                          on
                            ? "Uploading this file to your servers. It's uploaded again after every save."
                            : "This file isn't uploaded any more. The copy already on your servers stays.",
                          "info",
                        );
                      }}
                    />
                    {!entry.file.cloud && (
                      <MenuItem
                        icon={<CloudUpload size={15} />}
                        label="Move to the cloud"
                        onClick={() => {
                          close();
                          void moveToCloud();
                        }}
                      />
                    )}
                  </>
                )}
                {isDesktopApp() && (entry.file || folderCopyOf(entry.coordinate)) && (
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
                <MenuSeparator />
                <MenuItem
                  icon={<FileSpreadsheet size={15} />}
                  label="Download .xlsx"
                  onClick={() => {
                    close();
                    void downloadXlsx();
                  }}
                />
                <MenuItem
                  icon={<FileDown size={15} />}
                  label="Download current sheet (.csv)"
                  onClick={() => {
                    close();
                    void downloadCsv();
                  }}
                />
                <MenuSeparator />
                <MenuItem
                  icon={<Copy size={15} />}
                  label="Copy view link"
                  onClick={() => {
                    close();
                    void copyLink("view");
                  }}
                />
                {(entry.collab ? entry.collab.mode === "link" && !!entry.collab.linkWriteKey : !!entry.editKey) && (
                  <MenuItem
                    icon={<KeyRound size={15} />}
                    label="Copy edit link"
                    onClick={() => {
                      close();
                      void copyLink("edit");
                    }}
                  />
                )}
                <MenuSeparator />
                <MenuItem
                  icon={<Info size={15} />}
                  label="File info"
                  onClick={() => {
                    close();
                    const currentDoc = documentRef.current;
                    // Measure what is open right now, including unsaved edits.
                    if (currentDoc) void buildCurrentWorkbook(currentDoc, Date.now()).then(setInfoDoc);
                  }}
                />
                <MenuItem
                  icon={<HardDrive size={15} />}
                  label="Storage servers"
                  onClick={() => {
                    close();
                    setStorageOpen(true);
                  }}
                />
                <MenuSeparator />
                <MenuItem
                  icon={<Trash2 size={15} />}
                  label={entry.role === "owner" ? "Delete spreadsheet" : "Remove from my sheets"}
                  danger
                  onClick={() => {
                    close();
                    setDeleteOpen(true);
                  }}
                />
              </>
            )}
          </Menu>
        </div>
      </header>

      {outside && (
        <div className="banner banner-info editor-banner">
          <RefreshCw size={16} />
          <span>
            {outside.kind === "file"
              ? dirty
                ? "This file was changed outside Formstr Sheets, and you have unsaved changes here."
                : "This file was changed outside Formstr Sheets."
              : "This sheet's file in Documents › Formstr Sheets was changed outside the app."}
          </span>
          <button type="button" className="btn btn-outline btn-sm" onClick={() => void loadOutside(outside)}>
            {outside.kind === "file" ? "Load the file" : "Load those changes"}
          </button>
          <button type="button" className="btn btn-ghost btn-sm" onClick={() => ignoreOutside(outside)}>
            {outside.kind === "file" ? "Keep mine" : "Ignore"}
          </button>
        </div>
      )}

      {remoteUpdate && (
        <div className="banner banner-info editor-banner">
          <RefreshCw size={16} />
          <span>A collaborator saved a newer version while you were editing.</span>
          <button
            type="button"
            className="btn btn-outline btn-sm"
            onClick={() => applyRemote(remoteUpdate.doc, remoteUpdate.event)}
          >
            Load latest
          </button>
          <button
            type="button"
            className="btn btn-ghost btn-sm"
            onClick={() => {
              setRemoteUpdate(null);
              conflictRef.current = false;
              if (dirtyRef.current) void saveNow(true);
            }}
          >
            Keep mine
          </button>
        </div>
      )}

      {error && bigRoot && entry ? (
        <BigSheetView
          entry={entry}
          root={bigRoot}
          onStatus={setBigStatus}
          incoming={incoming}
          fileHandle={entry.file?.big ? bigFileRef : undefined}
          opening={bigOpening ?? undefined}
          onSaveFile={entry.file?.big ? () => void saveNowRef.current(true) : undefined}
        />
      ) : error && tooLarge ? (
        <div className="editor-error editor-error-inline">
          <AlertTriangle size={24} />
          <h2>Too large to edit in the browser yet</h2>
          <p>
            This sheet is stored and encrypted
            {tooLarge.cells !== null ? ` (${tooLarge.cells.toLocaleString()} cells` : ` (${(tooLarge.bytes / 1024 / 1024).toFixed(0)} MB compressed`}
            {`, ${tooLarge.tabs.length} tab${tooLarge.tabs.length === 1 ? "" : "s"})`}, but the editor can only open
            sheets up to {OPEN_MAX_CELLS.toLocaleString()} cells for now.
          </p>
          <table className="too-large-tabs">
            <tbody>
              {tooLarge.tabs.map((tab) => (
                <tr key={tab.name}>
                  <td>{tab.name}</td>
                  <td>{tab.cells !== null ? `${tab.cells.toLocaleString()} cells` : ""}</td>
                  <td>{tab.chunks ? `${tab.chunks} chunk${tab.chunks === 1 ? "" : "s"}` : "chunk index"}</td>
                  <td>{(tab.bytes / 1024 / 1024).toFixed(1)} MB</td>
                </tr>
              ))}
            </tbody>
          </table>
          <div className="empty-actions">
            <button type="button" className="btn btn-outline" onClick={() => navigate("/")}>
              Back to sheets
            </button>
          </div>
        </div>
      ) : error ? (
        <div className="editor-error editor-error-inline">
          <AlertTriangle size={24} />
          <h2>Couldn't open this sheet</h2>
          <p>{error}</p>
          <div className="empty-actions">
            <button type="button" className="btn btn-primary" onClick={() => window.location.reload()}>
              Try again
            </button>
            <button type="button" className="btn btn-outline" onClick={() => navigate("/")}>
              Back to sheets
            </button>
          </div>
        </div>
      ) : loading || !sheetDocument ? (
        <div className="editor-loading editor-loading-inline">
          <Loader2 size={22} className="spin" />
          <p>Decrypting your sheet…</p>
        </div>
      ) : (
        <BigSheetView entry={entry} document={sheetDocument} host={gridHost} incoming={incoming} />
      )}

      <footer className="editor-statusbar">
        <span>
          <LockKeyhole size={12} />
          End-to-end encrypted · NIP-44
        </span>
        <span className="statusbar-dot" />
        <span>{auth.relays.length} relays</span>
        <span className="statusbar-dot" />
        <span>{dirty ? "Local changes pending" : "Up to date"}</span>
        {entry.file?.cloud && (
          <>
            <span className="statusbar-dot" />
            <CloudSyncLabel coordinate={entry.coordinate} onRetry={() => void library.syncFileToCloud(entry)} />
          </>
        )}
        <span className="statusbar-grow" />
        {entry.role === "owner" && <span>{entry.sharedWith.length} collaborator{entry.sharedWith.length === 1 ? "" : "s"}</span>}
        {entry.role !== "owner" && (
          <span>
            {entry.ownerPubkey
              ? `Owner: ${entry.ownerName || shortNpub(entry.ownerPubkey)}`
              : "Shared via link"}
          </span>
        )}
      </footer>

      <ShareDialog open={shareOpen} onClose={() => setShareOpen(false)} entry={entry} onEntryChanged={(next) => navigate(sheetPath(next), { replace: true })} />
      <Dialog
        open={!!fileWarning}
        onClose={() => fileWarning?.resolve(false)}
        title="Save over this file?"
        subtitle={entry.file?.path}
        size="sm"
        footer={
          <div className="dialog-footer-actions dialog-footer-end">
            <button type="button" className="btn btn-ghost" onClick={() => fileWarning?.resolve(false)}>
              Cancel
            </button>
            <button type="button" className="btn btn-primary" onClick={() => fileWarning?.resolve(true)}>
              <Save size={15} /> Save
            </button>
          </div>
        }
      >
        <p className="dialog-copy">{fileWarning?.text}</p>
      </Dialog>

      <Dialog
        open={deleteOpen}
        onClose={() => (deleting ? undefined : setDeleteOpen(false))}
        title={entry.role === "owner" ? "Delete this spreadsheet?" : "Remove from your sheets?"}
        subtitle={
          entry.draft
            ? "It was never saved, so it only exists on this device."
            : entry.role === "owner"
              ? "It is removed from your storage servers and relays. Anyone you shared it with may still have a copy."
              : "This removes it from your library. The owner's access grants are unchanged."
        }
        size="sm"
        footer={
          <div className="dialog-footer-actions dialog-footer-end">
            <button type="button" className="btn btn-ghost" disabled={deleting} onClick={() => setDeleteOpen(false)}>
              Cancel
            </button>
            <button type="button" className="btn btn-danger" disabled={deleting} onClick={deleteSheet}>
              {deleting ? <Loader2 size={15} className="spin" /> : <Trash2 size={15} />}
              {entry.role === "owner" ? "Delete" : "Remove"}
            </button>
          </div>
        }
      >
        <p className="dialog-copy">
          {entry.title
            ? `“${entry.title}”${entry.role === "owner" ? " will be removed from your library." : " will no longer appear in Shared with me."}`
            : ""}
        </p>
      </Dialog>

      <StorageServersDialog open={storageOpen} onClose={() => setStorageOpen(false)} />
      <FileInfoDialog
        open={infoDoc !== null}
        onClose={() => setInfoDoc(null)}
        doc={infoDoc}
        lastSavedAt={lastSavedAt}
      />
    </div>
  );
}
