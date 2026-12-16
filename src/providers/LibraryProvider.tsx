import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useRef,
  useState,
  type ReactNode,
} from "react";
import { nip19, type Event } from "nostr-tools";
import type { Sheet } from "../lib/legacy/fortuneFormat";
import {
  KIND_APP_DATA,
  KIND_BLOSSOM_SERVERS,
  UPLOAD_PREFS_D,
  KIND_SHEET,
  KIND_SHEET_GRANT,
  KIND_SHEET_META,
  SHARE_HASH_PREFIX,
} from "../lib/constants";
import {
  buildSheetDeletionEvent,
  buildSheetEvent,
  buildSheetRoot,
  decodeSheetEvent,
  decryptWithSecret,
  generateDocKeys,
  sheetEventFromRoot,
  storedBytesOf,
  storedBytesOfEvent,
  type TabMemory,
} from "../lib/crypto";
import { importXlsxToBlossom } from "../lib/v2/streamImport";
import {
  confirmStored,
  coordinateFor,
  fetchBlossomServers,
  fetchEvents,
  fetchLatestEvent,
  fetchUploadPrefs,
  fetchUserRelays,
  parseCoordinate,
  publishEvent,
  sendQuietly,
  subscribeCollab,
  subscribeLive,
  subscribeSheet,
} from "../lib/nostr";
import { buildLiveEvent, readLiveEvent, roomOf, type LiveMessage, type LivePayload } from "../lib/collab/live";
import { createWorkbookFromFortune } from "../lib/workbook";
import { BlobUnavailableError, isSheetRootV2, NoStorageServerError, resolveChunks, SheetTooLargeToOpenError, type SheetRootV2 } from "../lib/v2/root";
import { deleteBlobs, downloadTabBody, editKeySigner, mergeServers, uploadStaged, type StagedBlob } from "../lib/v2/blossom";
import { BlobJanitor, holdsOfMemory, holdsOfRoot, loadPendingDeletes, savePendingDeletes, type BlobHold } from "../lib/v2/cleanup";
import { uploadProgress } from "../lib/v2/progress";
import { templateById } from "../lib/templates";
import {
  loadDocCache,
  loadHiddenCoordinates,
  loadLibraryCache,
  loadUploadPrefs,
  removeDocCache,
  saveUploadPrefs as persistUploadPrefs,
  type UploadPrefs,
  saveDocCache,
  saveHiddenCoordinates,
  saveLibraryCache,
} from "../lib/local";
import { kvGetJson, kvSetJson } from "../lib/storage/kv";
import { mergeRelays, randomId, toNpub } from "../lib/utils";
import { encodeNKeys, decodeNKeys } from "../lib/nkeys";
import type {
  Collaborator,
  LibraryEntry,
  LoadedDocument,
  LocalFile,
  SheetDocument,
  SheetGrantPayload,
  SheetIndexPayload,
  SheetMetaPayload,
} from "../lib/types";
import type { FileSigner } from "@formstr/drive-sdk";
import { useAuth, type ActiveSigner } from "./AuthProvider";
import { publicOrigin, writeFileAt, type OpenedFile, wholeFile } from "../lib/platform";
import {
  bigWorkSettled,
  loadBigLocal,
  localHolds,
  OpeningFile,
  openingFile,
  removeBigLocal,
  saveBigLocal,
  setOpeningFile,
  trackBigWork,
  type BigLocalState,
} from "../lib/storage/bigLocal";
import { dropLocalBlobs, LOCAL_ENV, localServer, readLocalBlob, sweepLocalBlobs } from "../lib/storage/localBlobs";
import { readDocCopy, removeDocCopy, writeDocCopyNow } from "../lib/storage/docs";
import {
  cloudListedAs,
  cloudUploadOwed,
  keepLocalFiles,
  listedEntry,
  setCloudListedAs,
  setCloudSyncStatus,
  setCloudUploadOwed,
} from "../lib/storage/cloudSync";

/** A file's upload found a newer version stored meanwhile: the newer one is uploaded instead. */
class UploadOutdated extends Error {}
/** A file's upload was no longer wanted (the sheet was deleted, or uploading switched off) before it published. */
class UploadDropped extends Error {}
import { STREAM_IMPORT_MIN_BYTES } from "../lib/v2/streamImport";
import type { ByteSource } from "../lib/xlsxStream/protocol";
import { measureRoot } from "../lib/v2/root";
import type { BlobRef } from "../lib/v2/root";
import { removeFolderCopy, sheetOfFolderPath, writeFolderCopy } from "../lib/storage/sheetsFolder";
import { BigSheetStore } from "../lib/v2/bigSheet";
import { mergeVersion } from "../lib/collab/merge";
import { parseRootV2, assertOpenable } from "../lib/v2/root";
import { normalizeWorkbook } from "../lib/workbook";
import {
  accepted,
  buildRosterEvent,
  buildVersionEvent,
  currentRoster,
  KIND_INVITE,
  KIND_ROSTER,
  newAuthorKey,
  publicKeyOf,
  readVersion,
  unwrapInvitation,
  wrapInvitation,
  type Invitation,
  type Roster,
  type SheetKeys,
  type Version,
} from "../lib/collab/versions";
import { entryFromInvitation, entryFromLinkKeys, latestInvitations, linkKeys } from "../lib/collab/sharing";
import { libraryDTag } from "../lib/libraryTag";
import { canWrite, fetchCollabState, isCollab, myAuthor, sheetKeysOf, storedWriterSecret, writerFor } from "../lib/collab/sheetCollab";
import type { TheirVersion } from "../lib/collab/merge";

/** Shown when a relay accepted a save but does not hold it when asked. */
const NOT_STORED_MESSAGE = "A relay said it saved your sheet but doesn't have it. Your work is safe on this device; we'll try again.";
import { useProfiles } from "./ProfileProvider";

interface LibraryContextValue {
  entries: LibraryEntry[];
  loading: boolean;
  error: string | null;
  refresh: () => Promise<void>;
  createSheet: (templateId: string, title: string) => Promise<LibraryEntry>;
  importDocument: (title: string, sheets: Sheet[]) => Promise<LibraryEntry>;
  /** Big xlsx: read in a worker, encrypted and uploaded chunk by chunk, never held in memory whole. */
  importStreamed: (title: string, file: File | ByteSource, signal?: AbortSignal) => Promise<{ entry: LibraryEntry; dropped: string[] }>;
  getEntry: (idOrCoordinate: string) => LibraryEntry | undefined;
  getEntryByNaddr: (naddr: string) => LibraryEntry | undefined;
  parseShareLink: (naddr: string, hash: string) => LibraryEntry | null;
  addLinkEntry: (entry: LibraryEntry) => void;
  /**
   * Opens a sheet. `fresh`: always ask the relays and return their latest version (`event` null only when they
   * have none), even when this device has newer or unsaved edits; nothing on this device is overwritten.
   */
  loadDocument: (entry: LibraryEntry, options?: { fresh?: boolean }) => Promise<LoadedDocument>;
  /** This device's copy of a saved sheet, to show at once while loadDocument checks the relays. null without one. */
  loadCachedDocument: (entry: LibraryEntry) => Promise<LoadedDocument | null>;
  /**
   * Desktop: opens a spreadsheet on disk to edit in place. A cloud sheet's copy in Documents/Formstr Sheets opens
   * that sheet instead.
   */
  openLocalFile: (opened: OpenedFile, options?: { reload?: boolean; cloud?: boolean }) => Promise<LibraryEntry>;
  /** Desktop: uploads a file kept on the user's servers too (LocalFile.cloud), in the background. */
  syncFileToCloud: (entry: LibraryEntry) => Promise<void>;
  /** Desktop: starts (and uploads now) or stops keeping a file on the user's servers too. */
  setFileCloud: (entry: LibraryEntry, on: boolean) => LibraryEntry;
  /** Desktop: writes a local-file sheet to its file, or to `path` (Save as), and returns the updated entry. */
  saveLocalFile: (entry: LibraryEntry, document: SheetDocument, path?: string) => Promise<LibraryEntry>;
  /** A local-file sheet becomes an ordinary sheet (a draft): its next save uploads it. The file stays as it is. */
  moveFileToCloud: (entry: LibraryEntry) => LibraryEntry;
  /** Records a local file's size and time as seen now (its outside changes were loaded, or set aside). */
  noteLocalFile: (entry: LibraryEntry, stat: { size: number; modified: number }, path?: string) => LibraryEntry | undefined;
  /** Desktop, big files: stores the open sheet's chunk list (and whether the file is behind it); old chunks go. */
  storeBigFile: (entry: LibraryEntry, root: SheetRootV2, fileDirty: boolean, holds: string[], gen: number) => Promise<number>;
  /** Desktop, big files: the stored state (whether edits made here are not in the file yet, and more). */
  bigFileState: (entry: LibraryEntry) => Promise<BigLocalState | null>;
  /** Desktop, big files: copies the chunks to the user's servers and publishes the sheet. The file stays. */
  moveBigFileToCloud: (entry: LibraryEntry) => Promise<{ entry: LibraryEntry; root: SheetRootV2 }>;
  fetchRemoteDocument: (entry: LibraryEntry) => Promise<{ doc: SheetDocument; event: Event } | null>;
  saveDocument: (
    entry: LibraryEntry,
    document: SheetDocument,
  ) => Promise<{ event: Event; accepted: number }>;
  updateTitle: (entry: LibraryEntry, title: string) => Promise<void>;
  deleteSheet: (entry: LibraryEntry) => Promise<void>;
  shareSheet: (
    entry: LibraryEntry,
    collaborator: Collaborator,
    role: "viewer" | "editor",
  ) => Promise<void>;
  revokeAccess: (entry: LibraryEntry, pubkey: string) => Promise<void>;
  /** Turns a sheet from before collaboration into a collaborative one (new keys and address); returns the new entry. */
  enableCollaboration: (entry: LibraryEntry) => Promise<LibraryEntry>;
  /** Collaborative sheets: turns editing by link on (a new edit link) or off. */
  setLinkEditing: (entry: LibraryEntry, on: boolean) => Promise<LibraryEntry>;
  /** Collaborative sheets: moves the sheet to new keys (every link stops working; invited people keep access). */
  resetLinks: (entry: LibraryEntry) => Promise<LibraryEntry>;
  subscribeToEntry: (entry: LibraryEntry, onEvent: (event: Event) => void) => () => void;
  /** Collaborative sheets: the other writers' versions (to merge into a sheet opened in large-sheet mode). */
  collabVersions: (entry: LibraryEntry, except?: string) => Promise<TheirVersion[]>;
  /** Collaborative sheets: what an event from subscribeToEntry means — a version to merge, or null. */
  readIncoming: (entry: LibraryEntry, event: Event) => TheirVersion | null;
  /** Collaborative sheets: the live channel (changes and cursors as they happen). Close it when the sheet closes. */
  openLive: (entry: LibraryEntry, onMessage: (message: LiveMessage) => void) => { send: (payload: Omit<LivePayload, "v" | "att">) => void; close: () => void };
  buildShareLink: (entry: LibraryEntry, mode: "view" | "edit") => string;
  /** The user's Blossom servers (their kind 10063 list), where large sheets are stored. */
  blossomServers: string[];
  refreshBlossomServers: () => Promise<string[]>;
  /**
   * Publishes the list. `removed` are servers the user took out; everything else already on
   * their profile is kept, so a stale or failed read cannot wipe servers added elsewhere.
   */
  saveBlossomServers: (servers: string[], removed: string[]) => Promise<string[]>;
  /** Which servers uploads go to, and whether to keep a second copy. Stored on this device. */
  uploadPrefs: UploadPrefs;
  saveUploadPrefs: (prefs: UploadPrefs) => void;
  /** Where a sheet's edited chunks are uploaded, and who signs (its own edit key; the user's signer only if the servers refuse that). */
  bigSheetUpload: (entry: LibraryEntry) => { servers: string[]; replicas: number; signer: FileSigner; fallbackSigner?: FileSigner };
  /** Signs a big sheet's updated root with its edit key and publishes it. */
  publishBigRoot: (entry: LibraryEntry, root: SheetRootV2) => Promise<void>;
}

const LibraryContext = createContext<LibraryContextValue | undefined>(undefined);

function isHexKey(value: unknown): value is string {
  return typeof value === "string" && /^[0-9a-f]{64}$/i.test(value);
}

function normalizeCollaborator(raw: unknown): Collaborator | null {
  if (!raw || typeof raw !== "object") return null;
  const item = raw as Partial<Collaborator>;
  if (!isHexKey(item.pubkey) || (item.role !== "viewer" && item.role !== "editor")) return null;
  return {
    pubkey: item.pubkey,
    npub: item.npub || toNpub(item.pubkey),
    name: item.name,
    picture: item.picture,
    role: item.role,
    grantedAt: item.grantedAt,
  };
}

function normalizeEntry(raw: unknown): LibraryEntry | null {
  if (!raw || typeof raw !== "object") return null;
  const item = raw as Partial<LibraryEntry>;
  if (!isHexKey(item.viewKey)) return null;
  let editPubkey = item.editPubkey;
  let id = item.id;
  if ((!editPubkey || !id) && typeof item.coordinate === "string") {
    const parsed = parseCoordinate(item.coordinate);
    if (parsed) {
      editPubkey = editPubkey || parsed.pubkey;
      id = id || parsed.id;
    }
  }
  if (!editPubkey || !id) return null;
  if (item.editKey != null && !isHexKey(item.editKey)) return null;
  const coordinate =
    typeof item.coordinate === "string" && item.coordinate
      ? item.coordinate
      : coordinateFor(editPubkey, id);
  const role =
    item.role === "owner" || item.role === "editor" || item.role === "viewer"
      ? item.role
      : "viewer";
  const sharedWith = Array.isArray(item.sharedWith)
    ? item.sharedWith.map(normalizeCollaborator).filter((value): value is Collaborator => !!value)
    : [];
  return {
    id,
    coordinate,
    editPubkey,
    viewKey: item.viewKey,
    editKey: item.editKey,
    title: typeof item.title === "string" && item.title.trim() ? item.title : "Untitled spreadsheet",
    role,
    ownerPubkey: typeof item.ownerPubkey === "string" ? item.ownerPubkey : "",
    ownerName: item.ownerName,
    ownerPicture: item.ownerPicture,
    createdAt: typeof item.createdAt === "number" ? item.createdAt : Date.now(),
    updatedAt: typeof item.updatedAt === "number" ? item.updatedAt : Date.now(),
    lastOpenedAt: item.lastOpenedAt,
    sharedWith,
    template: item.template,
    color: item.color,
    relayHints: Array.isArray(item.relayHints) ? item.relayHints.filter((relay) => typeof relay === "string") : undefined,
    lastEventAt: item.lastEventAt,
    lastEventId: item.lastEventId,
    source: item.source ?? (role === "owner" ? "owned" : "link"),
  };
}

function grantToEntry(event: Event, payload: SheetGrantPayload): LibraryEntry | null {
  if (payload.revoked) return null;
  if (!isHexKey(payload.viewKey) || !isHexKey(payload.editPubkey)) return null;
  if (payload.role !== "viewer" && payload.role !== "editor") return null;
  const coordinate = payload.coordinate || coordinateFor(payload.editPubkey, payload.sheetId);
  const id = payload.sheetId || parseCoordinate(coordinate)?.id;
  if (!id) return null;
  const editKey =
    payload.role === "editor" && isHexKey(payload.editKey) ? payload.editKey : undefined;
  return {
    id,
    coordinate,
    editPubkey: payload.editPubkey,
    viewKey: payload.viewKey,
    editKey,
    title: payload.title || "Shared spreadsheet",
    role: editKey ? "editor" : "viewer",
    ownerPubkey: payload.ownerPubkey || event.pubkey,
    ownerName: payload.ownerName,
    createdAt: payload.grantedAt || event.created_at * 1000,
    updatedAt: payload.grantedAt || event.created_at * 1000,
    sharedWith: [],
    color: payload.color,
    relayHints: payload.relayHints,
    source: "grant",
  };
}

interface MetaLoadResult {
  entries: LibraryEntry[];
  deleted: Set<string>;
  timestamps: Map<string, number>;
}

async function loadMetaEntries(
  signer: ActiveSigner,
  pubkey: string,
  relays: string[],
): Promise<MetaLoadResult> {
  const events = await fetchEvents(
    relays,
    { kinds: [KIND_SHEET_META], authors: [pubkey], limit: 1000 },
    8000,
  );
  events.sort((a, b) => a.created_at - b.created_at);

  const entries = new Map<string, LibraryEntry>();
  const deleted = new Set<string>();
  const timestamps = new Map<string, number>();

  for (const event of events) {
    const d = event.tags.find((tag) => tag[0] === "d")?.[1];
    if (!d) continue;
    try {
      const json = await signer.nip44Decrypt(pubkey, event.content);
      const parsed = JSON.parse(json) as SheetMetaPayload | SheetIndexPayload;
      if (d === "index") {
        const legacy = parsed as SheetIndexPayload;
        if (Array.isArray(legacy.entries)) {
          for (const raw of legacy.entries) {
            const entry = normalizeEntry(raw);
            if (entry && !deleted.has(entry.coordinate)) {
              entries.set(entry.coordinate, entry);
            }
          }
        }
        continue;
      }
      const meta = parsed as SheetMetaPayload;
      // The sheet's address comes from the entry itself: the tag is a hash (lib/libraryTag.ts), or the address
      // in entries saved before that.
      const coordinate = (meta.entry as { coordinate?: unknown } | undefined)?.coordinate;
      const key = typeof coordinate === "string" && coordinate ? coordinate : d;
      timestamps.set(key, Math.max(timestamps.get(key) ?? 0, event.created_at));
      if (meta.deleted) {
        deleted.add(key);
        entries.delete(key);
        continue;
      }
      const entry = normalizeEntry(meta.entry ?? meta);
      if (entry) {
        entries.set(entry.coordinate, entry);
        deleted.delete(entry.coordinate);
      }
    } catch {
      // Skip metadata this signer can't decrypt.
    }
  }

  return { entries: Array.from(entries.values()), deleted, timestamps };
}

/** Invitations already opened on this device, by gift-wrap id (opening one costs signer decryptions, often prompts). */
function openedInvitations(pubkey: string): Record<string, { invitation: Invitation; sender: string; createdAt: number } | null> {
  return kvGetJson(`formstr-sheets:invitations:${pubkey}`) ?? {};
}

/** Collaborative sheets shared with the user: NIP-59 invitations (the newest per sheet and sender counts). */
async function loadInvitationEntries(signer: ActiveSigner, pubkey: string, relays: string[]): Promise<LibraryEntry[]> {
  const wraps = await fetchEvents(relays, { kinds: [1059], "#p": [pubkey], "#k": [String(KIND_INVITE)], limit: 500 }, 8000);
  const opened = openedInvitations(pubkey);
  let learned = false;
  for (const wrap of wraps) {
    if (wrap.id in opened) continue;
    opened[wrap.id] = await unwrapInvitation(signer, wrap);
    learned = true;
  }
  // Storage full: they are opened again next time.
  if (learned) kvSetJson(`formstr-sheets:invitations:${pubkey}`, opened);
  const received = wraps.flatMap((wrap) => opened[wrap.id] ?? []);
  return latestInvitations(received).flatMap((item) => entryFromInvitation(item.invitation, item.sender, item.createdAt) ?? []);
}

async function loadGrantEntries(
  signer: ActiveSigner,
  pubkey: string,
  relays: string[],
): Promise<LibraryEntry[]> {
  const events = await fetchEvents(
    relays,
    { kinds: [KIND_SHEET_GRANT], "#p": [pubkey], limit: 400 },
    8000,
  );
  events.sort((a, b) => b.created_at - a.created_at);
  const latest = new Map<string, Event>();
  for (const event of events) {
    const d = event.tags.find((tag) => tag[0] === "d")?.[1];
    if (!d) continue;
    const key = `${event.pubkey}:${d}`;
    if (!latest.has(key)) latest.set(key, event);
  }

  const entries: LibraryEntry[] = [];
  for (const event of latest.values()) {
    try {
      const json = await signer.nip44Decrypt(event.pubkey, event.content);
      const payload = JSON.parse(json) as SheetGrantPayload;
      if (payload.revoked) continue;
      const recipient = event.tags.find((tag) => tag[0] === "p")?.[1];
      if (recipient && recipient !== pubkey) continue;
      const entry = grantToEntry(event, payload);
      if (entry) entries.push(entry);
    } catch {
      // Skip grants this signer can't decrypt.
    }
  }
  return entries;
}

/** Desktop: the largest spreadsheet opened to edit in place (bigger ones are imported as big sheets). */
const LOCAL_FILE_MAX_BYTES = 25 * 1024 * 1024;

/**
 * Files edited in place without being held in memory (their rows live in chunks on this computer, see
 * LocalFile.big): any .xlsx past the size the streaming import starts at, like NewSheetDialog's import, and
 * every .csv. A CSV always goes this way because only this reader and writer keep the file as it was
 * (its encoding, byte-order mark, separator, line endings and number text); the small-sheet path reads UTF-8
 * with commas only, and saving from it would rewrite the file in that form.
 */
function isBigLocalFile(format: LocalFile["format"], size: number): boolean {
  return format === "csv" || (format === "xlsx" && size > STREAM_IMPORT_MIN_BYTES);
}

/** Chunks sent per batch when a big file moves to the cloud (each up to 8 MB, read from disk just before). */
const MOVE_BATCH = 8;

export function LibraryProvider({ children }: { children: ReactNode }) {
  const { pubkey, signer, relays } = useAuth();
  const { profileFor } = useProfiles();
  const [entries, setEntries] = useState<LibraryEntry[]>([]);
  const entriesRef = useRef<LibraryEntry[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const replaceEntries = useCallback(
    (next: LibraryEntry[]) => {
      entriesRef.current = next;
      setEntries(next);
      if (pubkey) saveLibraryCache(pubkey, next);
    },
    [pubkey],
  );

  const lastMetaAtRef = useRef(new Map<string, number>());

  // Blossom: the user's server list (kind 10063), warmed after sign-in, and a per-sheet
  // memory of blobs already uploaded so a save only sends the tabs that changed.
  const serversRef = useRef<string[]>([]);
  const [blossomServers, setBlossomServers] = useState<string[]>([]);
  const reuseRef = useRef(new Map<string, Map<string, TabMemory>>());

  const [uploadPrefs, setUploadPrefsState] = useState<UploadPrefs>({ off: [] });
  const prefsRef = useRef(uploadPrefs);
  useEffect(() => {
    const prefs = pubkey ? loadUploadPrefs(pubkey) : { off: [] };
    prefsRef.current = prefs;
    setUploadPrefsState(prefs);
    if (!pubkey) return;
    // The ticks also live on the account (so a new device keeps them): take that copy when it is newer.
    let stopped = false;
    void fetchUploadPrefs(relays, pubkey)
      .then((remote) => {
        if (stopped || !remote || remote.at <= (prefsRef.current.at ?? 0)) return;
        const next = { off: remote.off, at: remote.at };
        prefsRef.current = next;
        setUploadPrefsState(next);
        persistUploadPrefs(pubkey, next);
      })
      .catch(() => {});
    return () => {
      stopped = true;
    };
  }, [pubkey, relays]);

  const saveUploadPrefs = useCallback(
    (prefs: UploadPrefs) => {
      const next = { off: prefs.off, at: Math.floor(Date.now() / 1000) };
      prefsRef.current = next;
      setUploadPrefsState(next);
      if (!pubkey) return;
      persistUploadPrefs(pubkey, next);
      // Publish the choice to the account, unless it is unchanged. Failing is fine: the device copy still applies.
      if (!signer) return;
      void signer
        .signEvent({
          kind: KIND_APP_DATA,
          created_at: next.at,
          tags: [["d", UPLOAD_PREFS_D], ...next.off.map((url) => ["off", url])],
          content: "",
        })
        .then((event) => publishEvent(event, relays))
        .catch(() => {});
    },
    [pubkey, relays, signer],
  );

  const reuseFor = useCallback((coordinate: string) => {
    let map = reuseRef.current.get(coordinate);
    if (!map) {
      map = new Map();
      reuseRef.current.set(coordinate, map);
    }
    return map;
  }, []);

  const fetchServers = useCallback(async () => {
    if (!pubkey) return [];
    const list = await fetchBlossomServers(relays, pubkey).catch(() => []);
    serversRef.current = list;
    setBlossomServers(list);
    return list;
  }, [pubkey, relays]);

  useEffect(() => {
    serversRef.current = [];
    setBlossomServers([]);
    void fetchServers();
  }, [fetchServers]);

  const saveBlossomServers = useCallback(
    async (servers: string[], removed: string[]) => {
      if (!signer || !pubkey) throw new Error("Please sign in first.");
      // Read the current list again so servers added elsewhere (e.g. in Formstr Drive) survive.
      const merged = mergeServers(await fetchServers(), servers, removed);
      const event = await signer.signEvent({
        kind: KIND_BLOSSOM_SERVERS,
        created_at: Math.floor(Date.now() / 1000),
        tags: merged.map((url) => ["server", url]),
        content: "",
      });
      await publishEvent(event, relays);
      serversRef.current = merged;
      setBlossomServers(merged);
      return merged;
    },
    [fetchServers, pubkey, relays, signer],
  );

  // Builds the sheet event. If the sheet is too big to store inline and we have not seen any
  // Blossom servers, look the list up again once (it may have been added since sign-in).
  // Remembers a sheet's stored size on its library entry (shown on the dashboard card).
  const sizesRef = useRef(
    new Map<string, number>(
      Object.entries(kvGetJson<Record<string, number>>("formstr-sheets:sizes") ?? {}),
    ),
  );
  const noteSize = useCallback(
    (coordinate: string, bytes: number) => {
      sizesRef.current.set(coordinate, bytes);
      // Sizes are a convenience; if they can't be kept the card just shows none.
      kvSetJson("formstr-sheets:sizes", Object.fromEntries(sizesRef.current));
      const current = entriesRef.current.find((item) => item.coordinate === coordinate);
      if (!current || current.storedBytes === bytes) return;
      replaceEntries(
        entriesRef.current.map((item) => (item.coordinate === coordinate ? { ...item, storedBytes: bytes } : item)),
      );
    },
    [replaceEntries],
  );

  // Cards whose size is not known yet get it from the sheet's latest event (a small download; the blobs are not fetched).
  const sizeLookups = useRef(new Set<string>());
  useEffect(() => {
    const missing = entries.filter((entry) => !entry.draft && !entry.storedBytes && !sizesRef.current.has(entry.coordinate) && !sizeLookups.current.has(entry.coordinate));
    if (missing.length === 0 || relays.length === 0) return;
    let stopped = false;
    void (async () => {
      for (const entry of missing) {
        if (stopped) return;
        sizeLookups.current.add(entry.coordinate);
        try {
          const event = await fetchLatestEvent(relays, { kinds: [KIND_SHEET], authors: [entry.editPubkey], "#d": [entry.id], limit: 1 }, 6000);
          const bytes = event ? storedBytesOfEvent(event, entry.viewKey) : null;
          if (bytes) noteSize(entry.coordinate, bytes);
        } catch {
          // Try again the next time the list loads.
          sizeLookups.current.delete(entry.coordinate);
        }
      }
    })();
    return () => {
      stopped = true;
    };
  }, [entries, noteSize, relays]);

  /** Servers that already hold some of this sheet's blobs (what a share-link editor without servers of their own uploads to). */
  const holdersFor = useCallback((coordinate: string) => {
    const urls = new Set<string>();
    for (const tab of reuseRef.current.get(coordinate)?.values() ?? []) {
      for (const chunk of tab) chunk.servers.forEach((url) => urls.add(url));
    }
    return [...urls];
  }, []);

  const buildEvent = useCallback(
    async (
      coordinate: string,
      params: Omit<Parameters<typeof buildSheetEvent>[0], "blossom"> & {
        /** A collaborative sheet: the result is this writer's version (docs/collaboration.md). */
        collab?: { keys: SheetKeys; epoch: number; secret: string; attestation?: Event };
      },
    ) => {
      const attempt = async (servers: string[]) => {
        // Unticked servers are never uploaded to (they are still used to read sheets).
        const { off } = prefsRef.current;
        const ticked = servers.filter((url) => !off.includes(url));
        // Someone with no servers of their own (a share link) uploads to where the sheet already lives.
        const targets = ticked.length > 0 ? ticked : holdersFor(coordinate);
        const blossom = {
          servers: targets,
          // Every ticked server gets every blob.
          replicas: targets.length,
          // Signed-in users sign uploads with their own account (servers such as blossom.formstr.app only accept known
          // accounts, like Formstr Drive); someone with only a share link signs with the sheet's edit key.
          signer: signer ?? undefined,
          reuse: reuseFor(coordinate),
          onProgress: uploadProgress.report,
        };
        const onSize = (bytes: number) => noteSize(coordinate, bytes);
        if (!params.collab) return buildSheetEvent({ ...params, onSize, blossom });
        const root = await buildSheetRoot({ document: params.document, editKey: params.editKey, collab: true, onSize, blossom });
        const { keys, epoch, secret, attestation } = params.collab;
        return buildVersionEvent({ keys, epoch, root, secret, attestation, createdAt: params.createdAt });
      };
      try {
        return await attempt(serversRef.current);
      } catch (error) {
        if (!(error instanceof NoStorageServerError)) throw error;
        const servers = await fetchServers();
        if (servers.length === 0) throw error;
        return attempt(servers);
      }
    },
    [fetchServers, holdersFor, noteSize, reuseFor, signer],
  );

  const persistEntry = useCallback(
    async (entry: LibraryEntry, deleted = false) => {
      // A file on this computer is listed on the relays only once it has been uploaded to the user's servers, and
      // then as the cloud sheet it is there: its path and file details stay on this device. It stays listed until it
      // is deleted, also if uploading was switched off since.
      if (!signer || !pubkey || entry.source === "grant") return;
      if (entry.draft && !(entry.file && entry.lastEventId)) return;
      const payload: SheetMetaPayload = {
        version: 1,
        entry: listedEntry(entry),
        ...(deleted ? { deleted: true } : {}),
      };
      const content = await signer.nip44Encrypt(pubkey, JSON.stringify(payload));
      const now = Math.floor(Date.now() / 1000);
      const previous = lastMetaAtRef.current.get(entry.coordinate) ?? 0;
      const createdAt = Math.max(now, previous + 1);
      lastMetaAtRef.current.set(entry.coordinate, createdAt);
      const signed = await signer.signEvent({
        kind: KIND_SHEET_META,
        created_at: createdAt,
        tags: [["d", await libraryDTag(entry)]],
        content,
      });
      await publishEvent(signed, relays);
    },
    [pubkey, relays, signer],
  );

  const hydrateUpdatedAt = useCallback(
    async (currentEntries: LibraryEntry[]) => {
      if (currentEntries.length === 0) return;
      const authors = Array.from(new Set(currentEntries.map((entry) => entry.editPubkey)));
      const ids = Array.from(new Set(currentEntries.map((entry) => entry.id)));
      const events = await fetchEvents(
        relays,
        { kinds: [KIND_SHEET], authors, "#d": ids, limit: 500 },
        7000,
      );
      const latest = new Map<string, Event>();
      for (const event of events) {
        const id = event.tags.find((tag) => tag[0] === "d")?.[1];
        if (!id) continue;
        const coordinate = coordinateFor(event.pubkey, id);
        const current = latest.get(coordinate);
        if (!current || event.created_at > current.created_at) latest.set(coordinate, event);
      }
      if (latest.size === 0) return;
      const next = entriesRef.current.map((entry) => {
        const event = latest.get(entry.coordinate);
        if (!event) return entry;
        return {
          ...entry,
          updatedAt: Math.max(entry.updatedAt, event.created_at * 1000),
          lastEventAt: event.created_at * 1000,
          lastEventId: event.id,
        };
      });
      replaceEntries(next);
    },
    [relays, replaceEntries],
  );

  const refresh = useCallback(async () => {
    if (!pubkey || !signer) return;
    setLoading(true);
    setError(null);
    const hidden = new Set(loadHiddenCoordinates(pubkey));
    try {
      const [metaResult, grantResult] = await Promise.allSettled([
        loadMetaEntries(signer, pubkey, relays),
        Promise.all([loadGrantEntries(signer, pubkey, relays), loadInvitationEntries(signer, pubkey, relays).catch(() => [])]).then(([grants, invites]) => [
          ...invites,
          ...grants.filter((grant) => !invites.some((invite) => invite.coordinate === grant.coordinate)),
        ]),
      ]);

      if (metaResult.status === "fulfilled") {
        for (const [coordinate, timestamp] of metaResult.value.timestamps) {
          lastMetaAtRef.current.set(
            coordinate,
            Math.max(lastMetaAtRef.current.get(coordinate) ?? 0, timestamp),
          );
        }
      }

      const deleted = metaResult.status === "fulfilled" ? metaResult.value.deleted : new Set<string>();
      const indexEntries =
        metaResult.status === "fulfilled"
          ? metaResult.value.entries.filter(
              (entry) => !hidden.has(entry.coordinate) && !deleted.has(entry.coordinate),
            )
          : [];
      const grantEntries =
        grantResult.status === "fulfilled"
          ? grantResult.value.filter(
              (entry) =>
                !hidden.has(entry.coordinate) &&
                !deleted.has(entry.coordinate) &&
                !indexEntries.some((owned) => owned.coordinate === entry.coordinate),
            )
          : [];

      if (metaResult.status === "rejected" && grantResult.status === "rejected") {
        setError("Couldn't reach relays. Showing the copies saved on this device.");
      } else if (metaResult.status === "rejected") {
        setError("Couldn't load your library metadata. Shared sheets still loaded.");
      }

      // Unsaved sheets exist only on this device, so the relays cannot list them.
      const drafts = entriesRef.current.filter(
        (entry) => entry.draft && !indexEntries.some((owned) => owned.coordinate === entry.coordinate),
      );
      // A file also kept on the user's servers is listed on the relays as its cloud sheet, without the file: on this
      // device it stays the file (its path, and edits saved to it).
      const listed = keepLocalFiles(indexEntries, entriesRef.current);
      const merged = [...drafts, ...listed, ...grantEntries].sort(
        (a, b) => (b.lastOpenedAt ?? b.updatedAt) - (a.lastOpenedAt ?? a.updatedAt),
      );
      replaceEntries(merged);
      void hydrateUpdatedAt(merged).catch(() => {});
    } catch (err) {
      setError(err instanceof Error ? err.message : "Couldn't load your library.");
    } finally {
      setLoading(false);
    }
  }, [hydrateUpdatedAt, pubkey, relays, replaceEntries, signer]);

  useEffect(() => {
    if (!pubkey || !signer) {
      entriesRef.current = [];
      setEntries([]);
      setLoading(false);
      return;
    }
    const cached = loadLibraryCache(pubkey);
    entriesRef.current = cached;
    setEntries(cached);
    void refresh();
  }, [pubkey, signer, refresh]);

  const createFromDocument = useCallback(
    async (
      title: string,
      document: SheetDocument,
      template: string,
      color: string,
    ): Promise<LibraryEntry> => {
      if (!signer || !pubkey) throw new Error("Please sign in first.");
      const keys = generateDocKeys();
      const id = randomId(12);
      const now = Date.now();
      const finalDocument: SheetDocument = {
        ...document,
        title,
        createdAt: now,
        updatedAt: now,
      };
      // Nothing is uploaded or published until the sheet is first saved (see LibraryEntry.draft).
      const ownerProfile = profileFor(pubkey);
      const entry: LibraryEntry = {
        id,
        coordinate: coordinateFor(keys.editPubkey, id),
        editPubkey: keys.editPubkey,
        viewKey: keys.viewKey,
        editKey: keys.editKey,
        title,
        role: "owner",
        ownerPubkey: pubkey,
        ownerName: ownerProfile?.displayName || ownerProfile?.name,
        ownerPicture: ownerProfile?.picture,
        createdAt: now,
        updatedAt: now,
        sharedWith: [],
        template,
        color,
        relayHints: relays.slice(0, 3),
        source: "owned",
        draft: true,
        // Every new sheet is collaborative (docs/collaboration.md); with no roster it has one writer, its owner.
        collab: { epoch: 1, viewKeys: { "1": keys.viewKey } },
      };

      saveDocCache(entry, finalDocument, { savedAt: now, pending: false });
      replaceEntries([entry, ...entriesRef.current.filter((item) => item.coordinate !== entry.coordinate)]);
      return entry;
    },
    [profileFor, pubkey, relays, replaceEntries, signer],
  );

  const createSheet = useCallback(
    async (templateId: string, title: string) => {
      const template = templateById(templateId);
      const document = template.build(title);
      return createFromDocument(title, document, template.id, template.color);
    },
    [createFromDocument],
  );

  const importDocument = useCallback(
    async (title: string, sheets: Sheet[]) => {
      const document = createWorkbookFromFortune(title, sheets);
      return createFromDocument(title, document, "import", "#E5484D");
    },
    [createFromDocument],
  );

  const importStreamed = useCallback(
    async (title: string, file: File | ByteSource, signal?: AbortSignal): Promise<{ entry: LibraryEntry; dropped: string[] }> => {
      if (!signer || !pubkey) throw new Error("Please sign in first.");
      const servers = serversRef.current.length > 0 ? serversRef.current : await fetchServers();
      // Unticked servers are never uploaded to; every ticked one gets every blob.
      const targets = servers.filter((url) => !prefsRef.current.off.includes(url));
      const keys = generateDocKeys();
      const id = randomId(12);
      const { root, summary } = await importXlsxToBlossom(file, {
        title,
        format: /\.csv$/i.test(file.name) ? "csv" : "xlsx",
        servers: targets,
        replicas: targets.length,
        signer: signer ?? editKeySigner(keys.editKey),
        onProgress: uploadProgress.report,
        signal,
      });
      const coordinate = coordinateFor(keys.editPubkey, id);
      const event = sheetEventFromRoot({ sheetId: id, viewKey: keys.viewKey, editKey: keys.editKey }, root);
      // No local copy of a streamed sheet exists (it would not fit), so the event must reach a relay.
      await publishEvent(event, relays);
      const ownerProfile = profileFor(pubkey);
      const entry: LibraryEntry = {
        id,
        coordinate,
        editPubkey: keys.editPubkey,
        viewKey: keys.viewKey,
        editKey: keys.editKey,
        title,
        role: "owner",
        ownerPubkey: pubkey,
        ownerName: ownerProfile?.displayName || ownerProfile?.name,
        ownerPicture: ownerProfile?.picture,
        createdAt: root.createdAt,
        updatedAt: root.updatedAt,
        sharedWith: [],
        template: "import",
        color: "#E5484D",
        relayHints: relays.slice(0, 3),
        lastEventAt: event.created_at * 1000,
        lastEventId: event.id,
        source: "owned",
        storedBytes: storedBytesOf(root),
      };
      replaceEntries([entry, ...entriesRef.current.filter((item) => item.coordinate !== coordinate)]);
      void persistEntry(entry).catch(() => {
        setError("The sheet is stored, but its library metadata didn't reach a relay.");
      });
      return { entry, dropped: summary.dropped };
    },
    [fetchServers, persistEntry, profileFor, pubkey, relays, replaceEntries, signer],
  );

  const bigSheetUpload = useCallback(
    (entry: LibraryEntry) => {
      if (!canWrite(entry)) throw new Error("You can only view this sheet.");
      const ticked = serversRef.current.filter((url) => !prefsRef.current.off.includes(url));
      const targets = ticked.length > 0 ? ticked : holdersFor(entry.coordinate);
      return {
        servers: targets,
        replicas: targets.length,
        signer: signer ?? editKeySigner(entry.editKey ?? storedWriterSecret(entry.coordinate)),
      };
    },
    [holdersFor, signer],
  );

  const publishBigRoot = useCallback(
    async (entry: LibraryEntry, root: SheetRootV2) => {
      if (!canWrite(entry)) throw new Error("You can only view this sheet.");
      const previous = entry.lastEventAt ? Math.floor(entry.lastEventAt / 1000) : 0;
      const createdAt = Math.max(Math.floor(Date.now() / 1000), previous + 1);
      let event: Event;
      if (isCollab(entry)) {
        const writer = await writerFor(entry, signer);
        event = buildVersionEvent({ keys: sheetKeysOf(entry), epoch: entry.collab?.epoch ?? 1, root, secret: writer.secret, attestation: writer.attestation, createdAt });
      } else {
        event = sheetEventFromRoot({ sheetId: entry.id, viewKey: entry.viewKey, editKey: entry.editKey as string, createdAt }, root);
      }
      const result = await publishEvent(event, relays);
      if ((await confirmStored(event, result.relays)) === "missing") throw new Error(NOT_STORED_MESSAGE);
      replaceEntries(
        entriesRef.current.map((item) =>
          item.coordinate === entry.coordinate
            ? {
                ...item,
                updatedAt: root.updatedAt,
                lastEventAt: event.created_at * 1000,
                lastEventId: event.id,
                storedBytes: storedBytesOf(root),
              }
            : item,
        ),
      );
    },
    [relays, replaceEntries, signer],
  );

  const getEntry = useCallback(
    (idOrCoordinate: string) =>
      entriesRef.current.find(
        (entry) => entry.id === idOrCoordinate || entry.coordinate === idOrCoordinate,
      ),
    [],
  );

  const getEntryByNaddr = useCallback((naddr: string) => {
    try {
      const decoded = nip19.decode(naddr);
      if (decoded.type !== "naddr" || decoded.data.kind !== KIND_SHEET) return undefined;
      const coordinate = `${decoded.data.kind}:${decoded.data.pubkey}:${decoded.data.identifier}`;
      return entriesRef.current.find((entry) => entry.coordinate === coordinate);
    } catch {
      return undefined;
    }
  }, []);

  const parseShareLink = useCallback((naddr: string, hash: string): LibraryEntry | null => {
    try {
      const decoded = nip19.decode(naddr);
      if (decoded.type !== "naddr" || decoded.data.kind !== KIND_SHEET) return null;
      const coordinate = `${decoded.data.kind}:${decoded.data.pubkey}:${decoded.data.identifier}`;
      const existing = entriesRef.current.find((entry) => entry.coordinate === coordinate);
      if (hash.startsWith(SHARE_HASH_PREFIX)) {
        const keys = decodeNKeys(hash.slice(SHARE_HASH_PREFIX.length));
        if (!isHexKey(keys.viewKey)) return null;
        const collabEntry = entryFromLinkKeys(keys, { id: decoded.data.identifier, anchor: decoded.data.pubkey, relays: decoded.data.relays });
        if (collabEntry) {
          // Someone already in the library (the owner, an invited editor) keeps what they have.
          if (existing?.collab && (existing.role === "owner" || existing.source === "grant")) return existing;
          return { ...collabEntry, title: existing?.title ?? collabEntry.title, ownerPubkey: existing?.ownerPubkey ?? "", ownerName: existing?.ownerName };
        }
        const editKey = keys.editKey && isHexKey(keys.editKey) ? keys.editKey : undefined;
        return {
          id: decoded.data.identifier,
          coordinate,
          editPubkey: decoded.data.pubkey,
          viewKey: keys.viewKey,
          editKey,
          title: existing?.title ?? "Shared spreadsheet",
          role: editKey ? "editor" : "viewer",
          ownerPubkey: existing?.ownerPubkey ?? "",
          ownerName: existing?.ownerName,
          createdAt: Date.now(),
          updatedAt: Date.now(),
          sharedWith: [],
          relayHints: decoded.data.relays,
          source: "link",
          lastEventAt: existing?.lastEventAt,
          lastEventId: existing?.lastEventId,
        };
      }
      // No keys in the address: nothing to add to the library's own entry (which the editor reads live). Returning a
      // snapshot of it here made stale fields win (a sheet still marked unsaved after its first save).
      return null;
    } catch {
      return null;
    }
  }, []);

  const addLinkEntry = useCallback(
    (entry: LibraryEntry) => {
      const current = entriesRef.current;
      const existing = current.find((item) => item.coordinate === entry.coordinate);
      if (existing) {
        // An edit link for a collaborative sheet the person could only view before.
        if (existing.collab && entry.collab?.linkWriteKey && !existing.collab.linkWriteKey && existing.role !== "owner") {
          const updated: LibraryEntry = { ...existing, collab: { ...existing.collab, linkWriteKey: entry.collab.linkWriteKey, mode: "link" } };
          replaceEntries(current.map((item) => (item.coordinate === entry.coordinate ? updated : item)));
          void persistEntry(updated).catch(() => {});
          return;
        }
        if (!existing.editKey && entry.editKey) {
          const updated: LibraryEntry = {
            ...existing,
            editKey: entry.editKey,
            role: "editor",
          };
          const next: LibraryEntry[] = current.map((item) =>
            item.coordinate === entry.coordinate ? updated : item,
          );
          replaceEntries(next);
          void persistEntry(updated).catch(() => {});
        }
        return;
      }
      const next = [entry, ...current];
      replaceEntries(next);
      void persistEntry(entry).catch(() => {});
    },
    [persistEntry, replaceEntries],
  );

  // --- collaborative sheets (docs/collaboration.md) ---------------------------------------------------------------

  /** The roster each open collaborative sheet was last read with: incoming versions are checked against it. */
  const rostersRef = useRef(new Map<string, Roster | null>());
  /** When each sheet's newest roster was published (seconds): a new one must be later. */
  const rosterAtRef = useRef(new Map<string, number>());

  const theirVersion = useCallback(
    (version: Version): TheirVersion => ({
      root: version.root,
      author: version.author,
      eventId: version.event.id,
      fetchBody: (ref, servers, type) => downloadTabBody(ref, [...servers, ...serversRef.current], undefined, type),
    }),
    [],
  );

  /**
   * Opens a collaborative sheet: my own version (or, before my first save, the newest one) is the document; every
   * other writer's version comes along to be merged into it once it is open. Unsaved edits on this device stay on top.
   */
  const loadCollaborative = useCallback(
    async (entry: LibraryEntry, local: Awaited<ReturnType<typeof loadDocCache>>, fresh = false): Promise<LoadedDocument> => {
      const state = await fetchCollabState(mergeRelays(relays, entry.relayHints ?? []), entry);
      if (state.lockedOut && !entry.editKey) throw new Error("The owner removed your access to this sheet.");
      rostersRef.current.set(entry.coordinate, state.roster);
      rosterAtRef.current.set(entry.coordinate, Math.max(rosterAtRef.current.get(entry.coordinate) ?? 0, state.rosterAt));
      const mine = myAuthor(entry);
      const own = state.versions.find((version) => version.author === mine);
      if ((local?.pending && !(fresh && state.versions.length > 0)) || (local && state.versions.length === 0)) {
        return { doc: local.doc, event: own?.event ?? null, localOnly: state.versions.length === 0, pending: !!local.pending, versions: state.versions.filter((v) => v !== own).map(theirVersion) };
      }
      if (state.versions.length === 0) throw new Error("This sheet has no saved data yet.");
      const base = own ?? [...state.versions].sort((x, y) => y.event.created_at - x.event.created_at)[0];
      const keys = sheetKeysOf(entry);
      let doc: SheetDocument;
      try {
        doc = await decodeSheetEvent(base.event, keys.viewKeys[base.epoch], entry.title, { servers: serversRef.current, reuse: reuseFor(entry.coordinate) }, true, (bytes) => noteSize(entry.coordinate, bytes));
      } catch (error) {
        if (error instanceof BlobUnavailableError || error instanceof SheetTooLargeToOpenError) throw error;
        throw new Error("Couldn't decrypt this sheet. The access keys may have changed.");
      }
      const roster = state.roster;
      if (roster && entry.collab?.mode !== roster.mode) {
        replaceEntries(entriesRef.current.map((item) => (item.coordinate === entry.coordinate && item.collab ? { ...item, collab: { ...item.collab, mode: roster.mode } } : item)));
      }
      return { doc, event: own?.event ?? null, localOnly: false, pending: false, versions: state.versions.filter((v) => v !== base).map(theirVersion) };
    },
    [noteSize, relays, replaceEntries, reuseFor, theirVersion],
  );

  /** The other writers' versions of a collaborative sheet (for a sheet opened in large-sheet mode). */
  const collabVersions = useCallback(
    async (entry: LibraryEntry, except?: string): Promise<TheirVersion[]> => {
      if (!isCollab(entry)) return [];
      const state = await fetchCollabState(mergeRelays(relays, entry.relayHints ?? []), entry);
      rostersRef.current.set(entry.coordinate, state.roster);
      rosterAtRef.current.set(entry.coordinate, Math.max(rosterAtRef.current.get(entry.coordinate) ?? 0, state.rosterAt));
      const mine = myAuthor(entry);
      return state.versions.filter((version) => version.author !== mine && version.author !== except).map(theirVersion);
    },
    [relays, theirVersion],
  );

  /**
   * An event that arrived on a collaborative sheet's subscription: another writer's version to merge (null for my own,
   * for rosters, which update the accepted writers, and for anything not accepted).
   */
  const readIncoming = useCallback(
    (entry: LibraryEntry, event: Event): TheirVersion | null => {
      const keys = sheetKeysOf(entry);
      if (event.kind === KIND_ROSTER) {
        const known = rostersRef.current.get(entry.coordinate);
        const next = currentRoster([event], keys)?.roster;
        if (next && (!known || next.epoch >= known.epoch)) rostersRef.current.set(entry.coordinate, next);
        rosterAtRef.current.set(entry.coordinate, Math.max(rosterAtRef.current.get(entry.coordinate) ?? 0, event.created_at));
        return null;
      }
      const version = readVersion(event, keys);
      if (!version || version.author === myAuthor(entry)) return null;
      if (!accepted(version, rostersRef.current.get(entry.coordinate) ?? null, keys.anchor)) return null;
      return theirVersion(version);
    },
    [theirVersion],
  );

  const loadDocument = useCallback(
    async (entry: LibraryEntry, options: { fresh?: boolean } = {}): Promise<LoadedDocument> => {
      const fresh = !!options.fresh;
      // A big file on this computer opens in the big-sheet view, from its chunks here.
      if (entry.file?.big) {
        // Still being read: the sheet opens on the rows read so far.
        const reading = openingFile(entry.coordinate);
        if (reading && !reading.final) {
          if (reading.error) throw new Error(reading.error);
          if (reading.root) throw new SheetTooLargeToOpenError(measureRoot(reading.root), reading.root);
        }
        // A sheet just closed may still be storing its edits: open what it stores, not what was there before.
        await bigWorkSettled(entry.coordinate);
        const state = await loadBigLocal(entry.coordinate);
        if (!state) throw new Error("This file's working copy is gone. Open the file again.");
        throw new SheetTooLargeToOpenError(measureRoot(state.root), state.root);
      }
      const local = await loadDocCache(entry);
      // Never saved: this device's copy is the only one, so there is nothing to ask the relays for.
      if (entry.draft) {
        if (!local) throw new Error("This sheet was never saved, and its copy on this device is gone.");
        // A file on this computer: a recovery copy holds edits not yet written to the file, so it opens as unsaved
        // and Ctrl+S writes them. (Other drafts have no file to write, so "pending" means nothing for them.)
        return { doc: local.doc, event: null, localOnly: true, pending: !!entry.file && !!local.pending };
      }
      if (isCollab(entry)) return loadCollaborative(entry, local, fresh);
      if (!fresh && local?.pending && Date.now() - local.savedAt < 15_000) {
        return { doc: local.doc, event: null, localOnly: true, pending: true };
      }
      const event = await fetchLatestEvent(
        relays,
        { kinds: [KIND_SHEET], authors: [entry.editPubkey], "#d": [entry.id], limit: 1 },
        7000,
      );

      if (event) {
        const remoteTime = event.created_at * 1000;
        if (
          !fresh &&
          local &&
          (local.pending ||
            (local.savedAt > remoteTime && local.doc.updatedAt >= remoteTime))
        ) {
          return { doc: local.doc, event, localOnly: false, pending: !!local.pending };
        }
        let remoteDocument: SheetDocument;
        try {
          remoteDocument = await decodeSheetEvent(
            event,
            entry.viewKey,
            entry.title,
            { servers: serversRef.current, reuse: reuseFor(entry.coordinate) },
            true,
            (bytes) => noteSize(entry.coordinate, bytes),
          );
        } catch (error) {
          if (error instanceof BlobUnavailableError || error instanceof SheetTooLargeToOpenError) throw error;
          throw new Error("Couldn't decrypt this sheet. The access keys may have changed.");
        }
        if (entry.title !== remoteDocument.title) {
          const next = entriesRef.current.map((item) =>
            item.coordinate === entry.coordinate
              ? {
                  ...item,
                  title: remoteDocument.title,
                  updatedAt: remoteTime,
                  lastEventAt: remoteTime,
                  lastEventId: event.id,
                }
              : item,
          );
          replaceEntries(next);
        } else {
          const next = entriesRef.current.map((item) =>
            item.coordinate === entry.coordinate
              ? { ...item, updatedAt: remoteTime, lastEventAt: remoteTime, lastEventId: event.id }
              : item,
          );
          replaceEntries(next);
        }
        if (!fresh) void writeFolderCopy(entry.coordinate, remoteDocument).catch(() => {});
        // Checking (fresh): this device's copy, maybe with unsaved edits, is the caller's to replace or keep.
        if (!fresh) saveDocCache(entry, remoteDocument, {
          savedAt: remoteTime,
          eventCreatedAt: remoteTime,
          eventId: event.id,
          pending: false,
        });
        return { doc: remoteDocument, event, localOnly: false, pending: false };
      }

      if (local) {
        return { doc: local.doc, event: null, localOnly: true, pending: !!local.pending };
      }
      throw new Error("This sheet has no saved data yet.");
    },
    [loadCollaborative, relays, replaceEntries, reuseFor],
  );

  const loadCachedDocument = useCallback(async (entry: LibraryEntry): Promise<LoadedDocument | null> => {
    // Drafts already open from the device alone (loadDocument), with nothing to check afterwards.
    if (entry.draft) return null;
    const local = await loadDocCache(entry).catch(() => null);
    if (!local) return null;
    return {
      doc: local.doc,
      event: null,
      localOnly: false,
      pending: !!local.pending,
      cached: { eventId: local.eventId, eventCreatedAt: local.eventCreatedAt },
    };
  }, []);

  /** Big files being read, by path: opening the same file twice at once reads it once. */
  const openingBigRef = useRef(new Map<string, Promise<LibraryEntry>>());
  /** syncFileToCloud, defined further down (the file functions here start uploads after they write). */
  const syncFileToCloudRef = useRef<(entry: LibraryEntry) => Promise<void>>(async () => {});
  const afterFileChange = (entry: LibraryEntry | undefined) => {
    if (entry?.file?.cloud) void syncFileToCloudRef.current(entry);
  };

  /**
   * Reads a big file into chunks on this computer, a piece at a time (memory stays flat however big the file is),
   * and lists it. An entry already listed for the file keeps its keys and id; its old chunks go once the new ones
   * are stored.
   */
  const openBigLocalFile = useCallback(
    (
      opened: OpenedFile,
      path: string,
      name: string,
      format: LocalFile["format"],
      existing: LibraryEntry | undefined,
      instant: boolean,
    ): Promise<LibraryEntry> => {
      const running = openingBigRef.current.get(path);
      if (running) {
        // Read again while the first read is still going: that read's sheet isn't whole yet, so it can't be replaced.
        if (!instant) return Promise.reject(new Error("The file is still being read. Try again once it has opened."));
        return running;
      }
      let whole: Promise<unknown> = Promise.resolve();
      const job = (async () => {
        if (!pubkey) throw new Error("Please sign in first.");
        const keys = existing?.editKey
          ? { editKey: existing.editKey, editPubkey: existing.editPubkey, viewKey: existing.viewKey }
          : generateDocKeys();
        const id = existing?.id ?? randomId(12);
        const coordinate = existing?.coordinate ?? coordinateFor(keys.editPubkey, id);
        if (existing) await bigWorkSettled(coordinate);
        const previous = existing?.file?.big ? await loadBigLocal(coordinate) : null;

        // Shown at once (instant): the sheet opens on the first rows read and fills in while the rest is read.
        const reading = new OpeningFile();
        let firstRows: (root: SheetRootV2) => void = () => {};
        const first = new Promise<SheetRootV2>((resolve) => (firstRows = resolve));
        const importing = (async () => {
          let root: SheetRootV2;
          try {
            let csv: BigLocalState["csv"];
            let previews: string[];
            ({ root, summary: { csv }, previews } = await importXlsxToBlossom(opened.source, {
              title: name,
              servers: [localServer(id)],
              replicas: 1,
              signer: editKeySigner(keys.editKey),
              env: LOCAL_ENV,
              uploadEach: true,
              localFile: opened.name,
              format: format === "csv" ? "csv" : "xlsx",
              signal: reading.controller.signal,
              onProgress: (progress) => {
                uploadProgress.report(progress);
                if (progress.bytesTotal) reading.progress(progress.bytesDone, progress.bytesTotal);
              },
              onPartial: instant
                ? (partial) => {
                    reading.partial(partial);
                    firstRows(partial);
                  }
                : undefined,
            }));
            // Nothing may have stored meanwhile (the open sheet is paused while its file is read again): if something
            // did, its state is newer than this read's starting point, and storing over it would lose it.
            await bigWorkSettled(coordinate);
            const now = existing ? await loadBigLocal(coordinate) : null;
            if ((now?.gen ?? 0) !== (previous?.gen ?? 0)) throw new Error("The sheet changed while the file was being read. Try again.");
            // The previews stay until the next store: the open sheet may still be reading one when this lands.
            const keep = [...(await localHolds(root)), ...previews];
            await saveBigLocal(id, coordinate, { root, fileDirty: false, savedAt: Date.now(), gen: (previous?.gen ?? 0) + 1, csv }, keep);
          } catch (error) {
            // Whatever this read stored goes; the sheet as it was (if any) stays whole. The clean-up is finished before
            // anyone can store again, so it can't delete their new chunks.
            await trackBigWork(
              coordinate,
              previous
                ? localHolds(previous.root).then((keep) => sweepLocalBlobs(id, keep)).then(() => 0)
                : dropLocalBlobs(id).then(() => 0),
            ).catch(() => {});
            reading.fail(reading.controller.signal.aborted ? "Opening the file was cancelled." : error instanceof Error ? error.message : String(error));
            // The open sheet has been told; opening it again later serves what is stored (the sheet as it was).
            if (openingFile(coordinate) === reading) setOpeningFile(coordinate, null);
            throw error;
          }
          reading.finish(root);
          return root;
        })();
        reading.settled = importing.then(
          () => {},
          () => {},
        );
        whole = reading.settled;
        if (instant) setOpeningFile(coordinate, reading);
        // The first rows, or the whole file if it was read before any were ready (or not instant).
        await (instant ? Promise.race([first, importing]) : importing);

        const now = Date.now();
        const file: LocalFile = {
          path,
          format,
          size: opened.stat?.size ?? opened.size,
          modified: opened.stat?.modified ?? 0,
          big: true,
          ...(existing?.file?.cloud ? { cloud: true } : {}),
        };
        let entry: LibraryEntry;
        if (existing) {
          // A sheet that was small until now keeps its copy until the file has been read whole: if the read fails,
          // it goes back to that copy (see importing.catch below).
          if (!existing.file?.big) void importing.then(() => removeDocCache(existing), () => {});
          entry = { ...existing, title: name, file, draft: true, updatedAt: now };
        } else {
          const ownerProfile = profileFor(pubkey);
          entry = {
            id,
            coordinate,
            editPubkey: keys.editPubkey,
            viewKey: keys.viewKey,
            editKey: keys.editKey,
            title: name,
            role: "owner",
            ownerPubkey: pubkey,
            ownerName: ownerProfile?.displayName || ownerProfile?.name,
            ownerPicture: ownerProfile?.picture,
            createdAt: now,
            updatedAt: now,
            sharedWith: [],
            template: "file",
            color: "#1F7A4D",
            relayHints: relays.slice(0, 3),
            source: "owned",
            draft: true,
            file,
            collab: { epoch: 1, viewKeys: { "1": keys.viewKey } },
          };
        }
        replaceEntries([entry, ...entriesRef.current.filter((item) => item.coordinate !== entry.coordinate)]);
        // A read that fails after the sheet was shown: a new file leaves the library again (its chunks are already
        // gone); a file already listed goes back to the file it was read from (so a later open compares against that).
        void importing.catch(() => {
          if (!existing) {
            replaceEntries(entriesRef.current.filter((item) => item.coordinate !== coordinate));
            return;
          }
          replaceEntries(
            entriesRef.current.map((item) => (item.coordinate === coordinate ? { ...item, file: existing.file, title: existing.title } : item)),
          );
        });
        return entry;
      })();
      openingBigRef.current.set(path, job);
      // The same file asked for again while it is still being read gets the same sheet.
      void job
        .then(() => whole)
        .finally(() => openingBigRef.current.delete(path))
        .catch(() => {});
      return job;
    },
    [profileFor, pubkey, relays, replaceEntries],
  );

  const openLocalFileNow = useCallback(
    async (opened: OpenedFile, options: { reload?: boolean } = {}): Promise<LibraryEntry> => {
      const path = opened.path;
      if (!path) throw new Error("This file can only be imported.");
      const folderSheet = sheetOfFolderPath(path);
      const cloud = folderSheet ? entriesRef.current.find((item) => item.coordinate === folderSheet) : undefined;
      if (cloud) return cloud;
      const existing = entriesRef.current.find((item) => item.file && item.file.path === path);
      const stat = opened.stat;
      const unchanged =
        !!existing?.file && !!stat && existing.file.size === stat.size && existing.file.modified === stat.modified;
      if (existing?.file?.big) {
        // A copy that can't be read stops here: reading the file again would replace edits not written to it yet.
        const state = await loadBigLocal(existing.coordinate);
        // As for small files: unchanged on disk, or edited here and not written yet, this computer's copy is opened.
        if (state && !options.reload && (unchanged || state.fileDirty)) {
          const touched = { ...existing, updatedAt: Date.now() };
          replaceEntries([touched, ...entriesRef.current.filter((item) => item.coordinate !== existing.coordinate)]);
          return touched;
        }
      } else if (existing) {
        const local = await loadDocCache(existing);
        // Unchanged on disk: this device's copy is the file, already read. Unsaved edits made here also win:
        // the editor shows the file as having unsaved changes, and saving writes them. (A CSV read by an earlier
        // version as a small sheet is read again the careful way, unless it holds edits not written yet.)
        const nowBig = isBigLocalFile(existing.file?.format ?? "xlsx", opened.size);
        if (local && !options.reload && ((unchanged && !nowBig) || local.pending)) {
          const touched = { ...existing, updatedAt: Date.now() };
          replaceEntries([touched, ...entriesRef.current.filter((item) => item.coordinate !== existing.coordinate)]);
          return touched;
        }
      }
      const name = opened.name.replace(/\.(xlsx|xls|csv)$/i, "") || "Untitled";
      const format: LocalFile["format"] = /\.csv$/i.test(path) ? "csv" : /\.xls$/i.test(path) ? "xls" : "xlsx";
      // Big files are never read whole: their rows go into chunks on this computer as the file is read.
      // Opened from the library: the sheet shows the first rows at once. Read again from the open sheet: it waits.
      if (isBigLocalFile(format, opened.size)) return openBigLocalFile(opened, path, name, format, existing, !options.reload);
      if (opened.size > LOCAL_FILE_MAX_BYTES) {
        throw new Error("Old .xls files this big can't be opened in place. Save it as .xlsx in Excel first.");
      }
      const { parseSpreadsheetFile } = await import("../lib/xlsx");
      const imported = await parseSpreadsheetFile(await wholeFile(opened), name);
      if (imported.sheets.length === 0) throw new Error("This file has no worksheets.");
      const document: SheetDocument = { ...createWorkbookFromFortune(name, imported.sheets), title: name };
      const file: LocalFile = {
        path,
        format,
        size: stat?.size ?? opened.size,
        modified: stat?.modified ?? 0,
        ...(existing?.file?.cloud ? { cloud: true } : {}),
      };
      if (existing?.file?.big) {
        // The file shrank below the big-file size: its chunks are no longer needed.
        removeBigLocal(existing.coordinate);
        void dropLocalBlobs(existing.id).catch(() => {});
      }
      if (existing) {
        const updated: LibraryEntry = { ...existing, title: name, file, updatedAt: Date.now() };
        saveDocCache(updated, { ...document, createdAt: existing.createdAt }, { savedAt: Date.now(), pending: false });
        replaceEntries([updated, ...entriesRef.current.filter((item) => item.coordinate !== existing.coordinate)]);
        return updated;
      }
      const created = await createFromDocument(name, document, "file", "#1F7A4D");
      const entry: LibraryEntry = { ...created, file };
      replaceEntries([entry, ...entriesRef.current.filter((item) => item.coordinate !== entry.coordinate)]);
      return entry;
    },
    [createFromDocument, openBigLocalFile, replaceEntries],
  );

  /**
   * Opens a file in place (openLocalFileNow). With `cloud`, it is also kept on the user's storage servers from now
   * on: the upload starts in the background, once the file has been read, while the sheet is already open. A file
   * already kept there uploads again if it was read anew (changed on disk) or an earlier upload didn't finish.
   */
  const openLocalFile = useCallback(
    async (opened: OpenedFile, options: { reload?: boolean; cloud?: boolean } = {}): Promise<LibraryEntry> => {
      const before = entriesRef.current.find((item) => item.file && item.file.path === opened.path)?.file;
      const entry = await openLocalFileNow(opened, options);
      if (!entry.file) return entry;
      // The switch applies to files opened anew: a file already listed keeps its own choice (one switched off stays off).
      if (options.cloud && !before && !entry.file.cloud) {
        const updated: LibraryEntry = { ...entry, file: { ...entry.file, cloud: true } };
        replaceEntries(entriesRef.current.map((item) => (item.coordinate === updated.coordinate ? updated : item)));
        void syncFileToCloudRef.current(updated);
        return updated;
      }
      const readAgain = !before || before.size !== entry.file.size || before.modified !== entry.file.modified || !!options.reload;
      if (entry.file.cloud && (readAgain || cloudUploadOwed(entry.coordinate))) void syncFileToCloudRef.current(entry);
      return entry;
    },
    [openLocalFileNow, replaceEntries],
  );

  const saveLocalFile = useCallback(
    async (entry: LibraryEntry, document: SheetDocument, path?: string): Promise<LibraryEntry> => {
      const current = entriesRef.current.find((item) => item.coordinate === entry.coordinate) ?? entry;
      const target = path ?? current.file?.path;
      if (!target) throw new Error("This sheet isn't a file on this computer.");
      if (/\.xls$/i.test(target)) throw new Error("Old .xls files can't be written. Use Save as to save it as .xlsx.");
      const format: LocalFile["format"] = /\.csv$/i.test(target) ? "csv" : "xlsx";
      const { csvBlob, xlsxBlob } = await import("../lib/xlsx");
      let blob: Blob;
      if (format === "csv") {
        const csv = csvBlob(document);
        if (!csv) throw new Error("There is nothing to save.");
        blob = csv.blob;
      } else {
        blob = await xlsxBlob(document);
      }
      const stat = await writeFileAt(target, blob);
      const name = target.split(/[\\/]/).pop()?.replace(/\.(xlsx|csv)$/i, "") || document.title;
      const updated: LibraryEntry = {
        ...current,
        title: name,
        draft: true,
        file: { path: target, format, ...stat, ...(current.file?.cloud ? { cloud: true } : {}) },
        updatedAt: Date.now(),
      };
      saveDocCache(updated, { ...document, title: name }, { savedAt: Date.now(), pending: false });
      replaceEntries(entriesRef.current.map((item) => (item.coordinate === updated.coordinate ? updated : item)));
      afterFileChange(updated);
      return updated;
    },
    [replaceEntries],
  );

  const noteLocalFile = useCallback(
    (entry: LibraryEntry, stat: { size: number; modified: number }, path?: string) => {
      // With `path`: the sheet was saved as another file (Save as), and continues in that one.
      const moved = (item: LibraryEntry): LibraryEntry => {
        if (!item.file) return item;
        if (!path) return { ...item, file: { ...item.file, size: stat.size, modified: stat.modified } };
        const format: LocalFile["format"] = /\.csv$/i.test(path) ? "csv" : "xlsx";
        const title = path.split(/[\\/]/).pop()?.replace(/\.(xlsx|csv)$/i, "") || item.title;
        return { ...item, title, updatedAt: Date.now(), file: { ...item.file, path, format, size: stat.size, modified: stat.modified } };
      };
      replaceEntries(entriesRef.current.map((item) => (item.coordinate === entry.coordinate ? moved(item) : item)));
      const updated = entriesRef.current.find((item) => item.coordinate === entry.coordinate);
      // The file was written (Ctrl+S, Save as) or read again: a file kept on the servers too uploads the new version.
      afterFileChange(updated);
      return updated;
    },
    [replaceEntries],
  );

  /**
   * A big file's state as the open sheet has it: its chunk list, and whether the file is behind it. The chunks the
   * list no longer uses are deleted once it is on disk (`holds`: the ones it uses, when the caller knows them).
   */
  const storeBigFile = useCallback(
    async (entry: LibraryEntry, root: SheetRootV2, fileDirty: boolean, holds: string[], gen: number): Promise<number> => {
      const stored = await loadBigLocal(entry.coordinate);
      // Removed from the list meanwhile: nothing may come back for it.
      if (!stored) {
        void dropLocalBlobs(entry.id).catch(() => {});
        throw new Error("This file isn't in your list any more. Open it again to keep editing.");
      }
      // Stored since this sheet read it (the file was read again, or another view stored): don't store over that.
      if (stored.gen !== gen) throw new Error("This file was changed since this sheet opened it. Open it again to keep editing.");
      const next = gen + 1;
      await saveBigLocal(entry.id, entry.coordinate, { ...stored, root, fileDirty, savedAt: Date.now(), gen: next }, holds);
      return next;
    },
    [],
  );

  /** A big file's stored state (its chunk list, whether the file is behind it, its CSV dialect, its generation). */
  const bigFileState = useCallback(async (entry: LibraryEntry) => {
    await bigWorkSettled(entry.coordinate);
    // A failed read throws: read as "no state", a CSV would be written without its dialect.
    return loadBigLocal(entry.coordinate);
  }, []);

  /**
   * A big file becomes a cloud sheet: its encrypted chunks are copied as they are to the user's servers, a batch at
   * a time, and its root is published. Then its chunks here go. The file on disk stays as it is.
   */
  const moveBigFileToCloud = useCallback(
    async (entry: LibraryEntry): Promise<{ entry: LibraryEntry; root: SheetRootV2 }> => {
      const current = entriesRef.current.find((item) => item.coordinate === entry.coordinate) ?? entry;
      if (!current.editKey) throw new Error("You can only view this sheet.");
      const state = await loadBigLocal(current.coordinate);
      if (!state) throw new Error("This file's working copy is gone. Open the file again.");
      const servers = serversRef.current.length > 0 ? serversRef.current : await fetchServers();
      const targets = servers.filter((url) => !prefsRef.current.off.includes(url));
      if (targets.length === 0) throw new NoStorageServerError();
      const holds = await localHolds(state.root);
      const holders = new Set<string>(targets);
      const fileName = current.file?.path.split(/[\\/]/).pop() ?? current.title;
      try {
        for (let from = 0; from < holds.length; from += MOVE_BATCH) {
          const batch: StagedBlob[] = await Promise.all(
            holds.slice(from, from + MOVE_BATCH).map(async (x) => {
              const bytes = await readLocalBlob(current.id, x);
              // Only the hash and size matter for sending: the chunk is sent exactly as it is stored.
              const ref: BlobRef = { x, n: bytes.byteLength, k: "", p: 0, c: 0, h: "" };
              return { ref, blob: new Blob([bytes]) };
            }),
          );
          uploadProgress.report({
            phase: "uploading",
            message: `Copying ${fileName} to your servers…`,
            tabs: [],
            bytesDone: 0,
            bytesTotal: 0,
            blobsDone: from,
            blobsTotal: holds.length,
            servers: targets,
          });
          const sent = await uploadStaged(batch, {
            servers: targets,
            replicas: targets.length,
            signer: editKeySigner(current.editKey),
            fallbackSigner: signer ?? undefined,
          });
          // Every chunk must reach at least one server; a server that took none of a batch is dropped from the list.
          for (const server of targets) if (!sent.every((blob) => blob.servers.includes(server))) holders.delete(server);
        }
        if (holders.size === 0) throw new Error("No server took every part of the file. Nothing was moved.");
        const root: SheetRootV2 = { ...state.root, servers: [...holders] };
        const { file: _file, draft: _draft, ...rest } = current;
        void _file;
        void _draft;
        const moved: LibraryEntry = { ...rest, template: current.template === "file" ? "import" : current.template };
        replaceEntries(entriesRef.current.map((item) => (item.coordinate === moved.coordinate ? moved : item)));
        try {
          await publishBigRoot(moved, root);
        } catch (error) {
          replaceEntries(entriesRef.current.map((item) => (item.coordinate === current.coordinate ? current : item)));
          throw error;
        }
        uploadProgress.report({
          phase: "done",
          message: "The sheet is in the cloud now. The file on this computer is unchanged.",
          tabs: [],
          bytesDone: 0,
          bytesTotal: 0,
          blobsDone: holds.length,
          blobsTotal: holds.length,
          servers: [...holders],
        });
        const published = entriesRef.current.find((item) => item.coordinate === moved.coordinate) ?? moved;
        void persistEntry(published).catch(() => setError("The sheet is saved, but its library entry didn't reach a relay."));
        removeBigLocal(current.coordinate);
        void dropLocalBlobs(current.id).catch(() => {});
        return { entry: published, root };
      } catch (error) {
        uploadProgress.report({
          phase: "error",
          message: "The file was not moved.",
          error: error instanceof Error ? error.message : String(error),
          tabs: [],
          bytesDone: 0,
          bytesTotal: 0,
          blobsDone: 0,
          blobsTotal: holds.length,
          servers: targets,
        });
        throw error;
      }
    },
    [fetchServers, persistEntry, publishBigRoot, replaceEntries, signer],
  );

  const moveFileToCloud = useCallback(
    (entry: LibraryEntry): LibraryEntry => {
      const current = entriesRef.current.find((item) => item.coordinate === entry.coordinate) ?? entry;
      const { file: _file, ...rest } = current;
      const moved: LibraryEntry = { ...rest, draft: true, template: current.template === "file" ? "import" : current.template };
      replaceEntries(entriesRef.current.map((item) => (item.coordinate === moved.coordinate ? moved : item)));
      return moved;
    },
    [replaceEntries],
  );

  const fetchRemoteDocument = useCallback(
    async (entry: LibraryEntry) => {
      const event = await fetchLatestEvent(
        relays,
        { kinds: [KIND_SHEET], authors: [entry.editPubkey], "#d": [entry.id], limit: 1 },
        7000,
      );
      if (!event) return null;
      try {
        const doc = await decodeSheetEvent(
          event,
          entry.viewKey,
          entry.title,
          { servers: serversRef.current, reuse: reuseFor(entry.coordinate) },
          true,
          (bytes) => noteSize(entry.coordinate, bytes),
        );
        return { doc, event };
      } catch (error) {
        if (error instanceof BlobUnavailableError || error instanceof SheetTooLargeToOpenError) throw error;
        throw new Error("Couldn't decrypt the latest version. The access keys may have changed.");
      }
    },
    [relays, reuseFor],
  );

  // After a save is published, the files it replaced are deleted from the servers (one save later; see BlobJanitor).
  const janitorsRef = useRef(new Map<string, BlobJanitor>());
  const cleanUpAfterSave = useCallback(
    async (entry: LibraryEntry, before: BlobHold[], tabIds: string[]) => {
      // Collaborative sheets keep their old files: another writer's version may still point at them (a tab adopted in a
      // merge references the blobs of whoever made it), so deleting them could break someone else's sheet.
      if (!entry.editKey || isCollab(entry)) return;
      let janitor = janitorsRef.current.get(entry.coordinate);
      if (!janitor) {
        janitor = new BlobJanitor();
        janitor.restore(loadPendingDeletes(entry.coordinate));
        janitorsRef.current.set(entry.coordinate, janitor);
      }
      janitor.seed(before);
      const due = janitor.published(holdsOfMemory(reuseFor(entry.coordinate), tabIds));
      savePendingDeletes(entry.coordinate, janitor.pending());
      // Only files this person uploaded can be deleted by them (servers let the uploader delete); others are skipped.
      if (due.length > 0) await deleteBlobs(due, { signer: signer ?? editKeySigner(entry.editKey) });
    },
    [reuseFor, signer],
  );

  /** The files the latest published version of a sheet points at, read from its root only. */
  const publishedHolds = useCallback(
    async (entry: LibraryEntry): Promise<BlobHold[]> => {
      try {
        const event = await fetchLatestEvent(relays, { kinds: [KIND_SHEET], authors: [entry.editPubkey], "#d": [entry.id], limit: 1 }, 3000);
        if (!event) return [];
        const parsed: unknown = JSON.parse(decryptWithSecret(event.content, entry.viewKey));
        return isSheetRootV2(parsed) ? holdsOfRoot(parsed) : [];
      } catch {
        return [];
      }
    },
    [relays],
  );

  const saveDocument = useCallback(
    async (entry: LibraryEntry, document: SheetDocument) => {
      if (!canWrite(entry)) throw new Error("You have view-only access to this sheet.");
      // A file on this computer is saved to its file (saveLocalFile), never uploaded by mistake.
      if ((entriesRef.current.find((item) => item.coordinate === entry.coordinate) ?? entry).file) {
        throw new Error("This sheet is a file on this computer. Move it to the cloud first.");
      }
      const writer = isCollab(entry) ? await writerFor(entry, signer) : null;
      let before = holdsOfMemory(reuseFor(entry.coordinate));
      // Opened from this device's copy: which files the published version uses is not known yet. Read them from
      // its root (no download), so the files this save replaces are deleted later instead of staying forever.
      if (before.length === 0) before = await publishedHolds(entry);
      const now = Date.now();
      const nextDocument: SheetDocument = { ...document, updatedAt: now };
      const createdAt = Math.max(
        Math.floor(now / 1000),
        Math.floor((entry.lastEventAt ?? 0) / 1000) + 1,
      );
      // Keep the device copy first: building the event may upload to Blossom, and if that
      // fails the edits must survive a reload and be retried, like a failed relay publish.
      saveDocCache(entry, nextDocument, { savedAt: now, pending: true });
      let event: Event;
      try {
        event = await buildEvent(entry.coordinate, {
          sheetId: entry.id,
          document: nextDocument,
          viewKey: entry.viewKey,
          editKey: entry.editKey ?? (writer?.secret as string),
          createdAt,
          ...(writer ? { collab: { keys: sheetKeysOf(entry), epoch: entry.collab?.epoch ?? 1, secret: writer.secret, attestation: writer.attestation } } : {}),
        });
      } catch (err) {
        replaceEntries(
          entriesRef.current.map((item) =>
            item.coordinate === entry.coordinate ? { ...item, title: nextDocument.title, updatedAt: now } : item,
          ),
        );
        throw err;
      }

      try {
        const result = await publishEvent(event, relays);
        // "Saved" means a relay was asked and has it, not only that it said yes.
        if ((await confirmStored(event, result.relays)) === "missing") throw new Error(NOT_STORED_MESSAGE);
        saveDocCache(entry, nextDocument, {
          savedAt: now,
          eventCreatedAt: event.created_at * 1000,
          eventId: event.id,
          pending: false,
        });
        void cleanUpAfterSave(entry, before, nextDocument.sheets.map((sheet) => sheet.id)).catch(() => {});
        // Desktop: the sheet's .xlsx copy in Documents/Formstr Sheets follows every save.
        void writeFolderCopy(entry.coordinate, nextDocument).catch(() => {});
        const wasDraft = entriesRef.current.find((item) => item.coordinate === entry.coordinate)?.draft ?? entry.draft;
        const next = entriesRef.current.map((item) =>
          item.coordinate === entry.coordinate
            ? {
                ...item,
                title: nextDocument.title,
                updatedAt: now,
                lastEventAt: event.created_at * 1000,
                lastEventId: event.id,
                draft: undefined,
              }
            : item,
        );
        replaceEntries(next);
        // The first save is when the sheet joins the library on the relays (and so on the user's other devices).
        // A sheet made here has no roster yet: remembering that spares the first share a wait on the relays.
        if (wasDraft && isCollab(entry)) rostersRef.current.set(entry.coordinate, null);
        if (wasDraft) {
          const saved = next.find((item) => item.coordinate === entry.coordinate);
          if (saved) {
            void persistEntry(saved).catch(() => {
              setError("The sheet is saved, but its library entry didn't reach a relay. It will be retried on the next save.");
            });
          }
        }
        return { event, accepted: result.accepted };
      } catch (err) {
        saveDocCache(entry, nextDocument, {
          savedAt: now,
          eventCreatedAt: event.created_at * 1000,
          eventId: event.id,
          pending: true,
        });
        const next = entriesRef.current.map((item) =>
          item.coordinate === entry.coordinate
            ? { ...item, title: nextDocument.title, updatedAt: now, lastEventAt: event.created_at * 1000 }
            : item,
        );
        replaceEntries(next);
        throw err;
      }
    },
    [buildEvent, cleanUpAfterSave, persistEntry, publishedHolds, relays, replaceEntries, reuseFor],
  );

  /**
   * Desktop: uploads a file that is also kept on the user's servers (LocalFile.cloud) as its cloud sheet, from what
   * this device has stored for it: the device copy of a small file, the chunks of a big one. The file itself is not
   * read. Runs in the background; screens follow it through lib/storage/cloudSync.ts.
   */
  const syncOnce = useCallback(
    async (coordinate: string): Promise<"done" | "again"> => {
      const current = entriesRef.current.find((item) => item.coordinate === coordinate);
      if (!current?.file?.cloud) return "done";
      /** Still wanted right before anything is published: not deleted or switched off meanwhile. */
      const stillWanted = () => {
        const now = entriesRef.current.find((item) => item.coordinate === coordinate);
        if (!now?.file?.cloud) throw new UploadDropped();
        return now;
      };
      const fileName = current.file.path.split(/[\\/]/).pop() ?? current.title;
      setCloudUploadOwed(coordinate, true);
      setCloudSyncStatus(coordinate, { state: "uploading" });
      try {
        if (!current.editKey) throw new Error("You can only view this sheet.");
        if (!signer) throw new Error("Sign in to upload this file to your storage servers.");
        const servers = serversRef.current.length > 0 ? serversRef.current : await fetchServers();
        const targets = servers.filter((url) => !prefsRef.current.off.includes(url));
        if (targets.length === 0) throw new NoStorageServerError();

        if (current.file.big) {
          // A file still being read uploads once it has been read whole (the sheet shows and fills in meanwhile).
          const reading = openingFile(coordinate);
          if (reading && !reading.final) {
            setCloudSyncStatus(coordinate, { state: "uploading" });
            await reading.settled;
            if (reading.error) throw new Error(reading.error);
          }
          // The chunks are sent as they are stored here (already encrypted); only the ones a server hasn't had yet.
          await bigWorkSettled(coordinate);
          const state = await loadBigLocal(coordinate);
          if (!state) throw new Error("This file's working copy is gone. Open the file again.");
          const holds = await localHolds(state.root);
          const sentKey = `${coordinate}#cloud-sent`;
          const sent = (await readDocCopy<{ holds: string[]; servers: string[]; tried?: string[] }>(sentKey)) ?? { holds: [], servers: [] };
          const already = new Set(sent.holds);
          // A server added since the last upload has none of the earlier chunks: everything goes to it again. (One
          // that was tried then and refused stays out of the sheet's list, and doesn't make every save re-send all.)
          const fresh = targets.some((url) => !(sent.tried ?? sent.servers).includes(url));
          const todo = fresh ? holds : holds.filter((x) => !already.has(x));
          const holders = new Set<string>(targets);
          for (let from = 0; from < todo.length; from += MOVE_BATCH) {
            const batch: StagedBlob[] = await Promise.all(
              todo.slice(from, from + MOVE_BATCH).map(async (x) => {
                // Edits stored meanwhile can remove a chunk this version used: then upload the newer version instead.
                const bytes = await readLocalBlob(current.id, x).catch(async (error) => {
                  const latest = await loadBigLocal(coordinate).catch(() => null);
                  if (latest && latest.gen !== state.gen) throw new UploadOutdated();
                  throw error;
                });
                const ref: BlobRef = { x, n: bytes.byteLength, k: "", p: 0, c: 0, h: "" };
                return { ref, blob: new Blob([bytes]) };
              }),
            );
            setCloudSyncStatus(coordinate, { state: "uploading", done: from, total: todo.length });
            uploadProgress.report({
              phase: "uploading",
              message: `Uploading ${fileName} to your servers…`,
              tabs: [],
              bytesDone: 0,
              bytesTotal: 0,
              blobsDone: from,
              blobsTotal: todo.length,
              servers: targets,
            });
            const uploaded = await uploadStaged(batch, {
              servers: targets,
              replicas: targets.length,
              signer: editKeySigner(current.editKey),
              fallbackSigner: signer,
            });
            for (const server of targets) if (!uploaded.every((blob) => blob.servers.includes(server))) holders.delete(server);
          }
          // Only servers that hold every chunk the sheet uses are listed in it (earlier uploads count too).
          if (!fresh) for (const server of [...holders]) if (!sent.servers.includes(server)) holders.delete(server);
          if (holders.size === 0) throw new Error("No storage server took every part of the file.");
          const latest = await loadBigLocal(coordinate).catch(() => null);
          if (latest && latest.gen !== state.gen) throw new UploadOutdated();
          await publishBigRoot(stillWanted(), { ...state.root, servers: [...holders] });
          await writeDocCopyNow(sentKey, { holds, servers: [...holders], tried: targets });
          // Chunks of the previous upload that this version no longer uses come off the servers (not for a sheet
          // shared with others: a collaborator's device may still be reading the version they belong to).
          const now = new Set(holds);
          const replaced = sent.holds.filter((x) => !now.has(x)).map((x) => ({ x, servers: sent.servers }));
          const shared = current.sharedWith.length > 0 || current.collab?.mode === "link";
          if (replaced.length > 0 && !shared) {
            void deleteBlobs(replaced, { signer: editKeySigner(current.editKey) }).catch(() => {});
          }
        } else {
          const local = await loadDocCache(current);
          if (!local) throw new Error("This file's copy on this device is gone. Open the file again.");
          const writer = isCollab(current) ? await writerFor(current, signer) : null;
          let before = holdsOfMemory(reuseFor(coordinate));
          if (before.length === 0) before = await publishedHolds(current);
          const createdAt = Math.max(Math.floor(Date.now() / 1000), Math.floor((current.lastEventAt ?? 0) / 1000) + 1);
          const document = { ...local.doc, title: current.title };
          const event = await buildEvent(coordinate, {
            sheetId: current.id,
            document,
            viewKey: current.viewKey,
            editKey: current.editKey ?? (writer?.secret as string),
            createdAt,
            ...(writer ? { collab: { keys: sheetKeysOf(current), epoch: current.collab?.epoch ?? 1, secret: writer.secret, attestation: writer.attestation } } : {}),
          });
          stillWanted();
          const result = await publishEvent(event, relays);
          if ((await confirmStored(event, result.relays)) === "missing") throw new Error(NOT_STORED_MESSAGE);
          void cleanUpAfterSave(current, before, document.sheets.map((sheet) => sheet.id)).catch(() => {});
          replaceEntries(
            entriesRef.current.map((item) =>
              item.coordinate === coordinate ? { ...item, lastEventAt: event.created_at * 1000, lastEventId: event.id } : item,
            ),
          );
        }
        // Listed on the relays (as its cloud sheet), so it opens on the user's other devices: the first time, after
        // a listing that didn't reach a relay, and when its name changed (Save as).
        const listed = entriesRef.current.find((item) => item.coordinate === coordinate);
        if (listed && cloudListedAs(coordinate) !== listed.title) {
          await persistEntry(listed)
            .then(() => setCloudListedAs(coordinate, listed.title))
            .catch(() => {});
        }
        setCloudUploadOwed(coordinate, false);
        setCloudSyncStatus(coordinate, { state: "uploaded", at: Date.now() });
        if (current.file.big) {
          uploadProgress.report({ phase: "done", message: `${fileName} is on your servers too.`, tabs: [], bytesDone: 0, bytesTotal: 0, blobsDone: 0, blobsTotal: 0, servers: targets });
        }
      } catch (error) {
        if (error instanceof UploadOutdated) return "again";
        if (error instanceof UploadDropped) {
          setCloudSyncStatus(coordinate, undefined);
          return "done";
        }
        setCloudSyncStatus(coordinate, { state: "failed", error: error instanceof Error ? error.message : String(error) });
        if (current.file.big) {
          uploadProgress.report({
            phase: "error",
            message: `${fileName} wasn't uploaded. The file on this computer is saved.`,
            error: error instanceof Error ? error.message : String(error),
            tabs: [],
            bytesDone: 0,
            bytesTotal: 0,
            blobsDone: 0,
            blobsTotal: 0,
            servers: [],
          });
        }
      }
      return "done";
    },
    [buildEvent, cleanUpAfterSave, fetchServers, persistEntry, publishBigRoot, publishedHolds, relays, replaceEntries, reuseFor, signer],
  );

  /** One upload per sheet at a time; asked again while one runs, another follows it (with the newest state). */
  const cloudRunsRef = useRef(new Map<string, { again: boolean; done: Promise<void> }>());
  const syncFileToCloud = useCallback(
    (entry: LibraryEntry): Promise<void> => {
      const running = cloudRunsRef.current.get(entry.coordinate);
      if (running) {
        running.again = true;
        return running.done;
      }
      const run = { again: false, done: Promise.resolve() };
      run.done = (async () => {
        // A version outdated by edits stored while it uploaded is followed by the newer one (a few times at most).
        let outdated = 0;
        do {
          run.again = false;
          if ((await syncOnce(entry.coordinate)) === "again" && ++outdated <= 5) run.again = true;
        } while (run.again);
      })().finally(() => cloudRunsRef.current.delete(entry.coordinate));
      cloudRunsRef.current.set(entry.coordinate, run);
      return run.done;
    },
    [syncOnce],
  );
  syncFileToCloudRef.current = syncFileToCloud;

  /** Desktop: starts or stops keeping a file on the user's storage servers too. Starting uploads it now. */
  const setFileCloud = useCallback(
    (entry: LibraryEntry, on: boolean): LibraryEntry => {
      const current = entriesRef.current.find((item) => item.coordinate === entry.coordinate) ?? entry;
      if (!current.file) return current;
      const updated: LibraryEntry = { ...current, file: { ...current.file, cloud: on || undefined } };
      replaceEntries(entriesRef.current.map((item) => (item.coordinate === updated.coordinate ? updated : item)));
      if (on) {
        void syncFileToCloud(updated);
      } else {
        // The copy already on the servers stays (deleting the sheet removes it); it just stops following the file.
        setCloudUploadOwed(updated.coordinate, false);
        setCloudSyncStatus(updated.coordinate, undefined);
      }
      return updated;
    },
    [replaceEntries, syncFileToCloud],
  );

  const updateTitle = useCallback(
    async (entry: LibraryEntry, title: string) => {
      const current = entriesRef.current;
      const updated: LibraryEntry = { ...entry, title };
      const next = current.map((item) =>
        item.coordinate === entry.coordinate ? updated : item,
      );
      replaceEntries(next);
      if (entry.source !== "grant") {
        try {
          await persistEntry(updated);
        } catch {
          setError("The new title is saved locally, but its library metadata didn't reach a relay.");
        }
      }
    },
    [persistEntry, replaceEntries],
  );

  /**
   * Every file a sheet keeps on storage servers: what its latest version points at (including the chunk lists of
   * very large tabs, which sit in index files), what this device remembers, and replaced files still waiting to be
   * cleaned up after a save.
   */
  const storedFilesOf = useCallback(
    async (entry: LibraryEntry): Promise<BlobHold[]> => {
      const holds = new Map<string, BlobHold>();
      const add = (list: BlobHold[]) => {
        for (const hold of list) {
          const known = holds.get(hold.x);
          holds.set(hold.x, { x: hold.x, servers: [...new Set([...(known?.servers ?? []), ...hold.servers])] });
        }
      };
      add(holdsOfMemory(reuseFor(entry.coordinate)));
      add(loadPendingDeletes(entry.coordinate));
      try {
        const event = await fetchLatestEvent(relays, { kinds: [KIND_SHEET], authors: [entry.editPubkey], "#d": [entry.id], limit: 1 }, 5000);
        const parsed: unknown = event ? JSON.parse(decryptWithSecret(event.content, entry.viewKey)) : null;
        if (isSheetRootV2(parsed)) {
          add(holdsOfRoot(parsed));
          const fetchBody = (ref: Parameters<typeof downloadTabBody>[0], servers: string[], type?: number) =>
            downloadTabBody(ref, [...servers, ...serversRef.current], undefined, type);
          for (const tab of parsed.tabs) {
            if (!tab.chunks || Array.isArray(tab.chunks)) continue;
            const chunks = await resolveChunks(tab, parsed.servers, fetchBody).catch(() => []);
            add((chunks ?? []).map((chunk) => ({ x: chunk.ref.x, servers: [...parsed.servers] })));
          }
        }
      } catch {
        // Unreadable or unreachable: the files this device knows of are still deleted.
      }
      return [...holds.values()];
    },
    [relays, reuseFor],
  );

  const deleteSheet = useCallback(
    async (entry: LibraryEntry) => {
      // Never saved: nothing exists outside this device.
      if (entry.draft) {
        // A file on this computer only leaves the list: the file itself stays where it is. It leaves the list first,
        // so an upload of it still running sees that and publishes nothing more.
        if (entry.file) replaceEntries(entriesRef.current.filter((item) => item.coordinate !== entry.coordinate));
        removeDocCache(entry);
        if (entry.file?.big) {
          // Still being read: stop reading (its clean-up drops what it stored) before the rest goes.
          const reading = openingFile(entry.coordinate);
          if (reading) {
            reading.controller.abort();
            await reading.settled;
            setOpeningFile(entry.coordinate, null);
          }
          await bigWorkSettled(entry.coordinate);
          removeBigLocal(entry.coordinate);
          void dropLocalBlobs(entry.id).catch(() => {});
        }
        // A file uploaded to the user's servers at some point (even if uploading was switched off since): its copy
        // there goes too, below, with every version uploaded (the file itself stays).
        const uploaded = !!entry.file && !!entry.lastEventId;
        if (entry.file) {

          const sentKey = `${entry.coordinate}#cloud-sent`;
          const sent = await readDocCopy<{ holds: string[]; servers: string[] }>(sentKey).catch(() => null);
          if (uploaded && entry.editKey && sent && sent.holds.length > 0) {
            void deleteBlobs(sent.holds.map((x) => ({ x, servers: sent.servers })), { signer: editKeySigner(entry.editKey) }).catch(() => {});
          }
          setCloudUploadOwed(entry.coordinate, false);
          setCloudSyncStatus(entry.coordinate, undefined);
          setCloudListedAs(entry.coordinate, null);
          removeDocCopy(sentKey);
        }
        if (!uploaded) {
          replaceEntries(entriesRef.current.filter((item) => item.coordinate !== entry.coordinate));
          return;
        }
      }
      if (entry.role === "owner" && entry.editKey) {
        const files = await storedFilesOf(entry);
        try {
          const deletion = buildSheetDeletionEvent({
            sheetId: entry.id,
            editKey: entry.editKey,
            eventId: entry.lastEventId,
          });
          await publishEvent(deletion, relays);
        } catch {
          // Local removal still happens; relays may keep old ciphertext.
        }
        if (files.length > 0) {
          // Files are deleted by the key that uploaded them. The sheet's own key signs without a prompt; files the
          // account uploaded need the account's signer (one approval per batch of files).
          const byEditKey = await deleteBlobs(files, { signer: editKeySigner(entry.editKey) }).catch(() => ({ deleted: 0, failed: files.length }));
          if (byEditKey.failed > 0 && signer) await deleteBlobs(files, { signer }).catch(() => undefined);
        }
        savePendingDeletes(entry.coordinate, []);
        reuseRef.current.delete(entry.coordinate);
      }
      void removeFolderCopy(entry.coordinate).catch(() => {});
      removeDocCache(entry);
      const next = entriesRef.current.filter((item) => item.coordinate !== entry.coordinate);
      replaceEntries(next);
      if (entry.source !== "grant") {
        try {
          await persistEntry(entry, true);
        } catch {
          // Local cache still has the change.
        }
      } else if (pubkey) {
        const currentHidden = loadHiddenCoordinates(pubkey);
        saveHiddenCoordinates(pubkey, Array.from(new Set([...currentHidden, entry.coordinate])));
      }
    },
    [persistEntry, pubkey, relays, replaceEntries, signer, storedFilesOf],
  );

  // --- live collaboration (docs/collaboration.md, "Live events") ------------------------------------------------------

  const openLive = useCallback(
    (entry: LibraryEntry, onMessage: (message: LiveMessage) => void) => {
      const keys = sheetKeysOf(entry);
      const epoch = entry.collab?.epoch ?? 1;
      const viewKey = keys.viewKeys[epoch];
      const where = mergeRelays(relays, entry.relayHints ?? []);
      const mine = myAuthor(entry);
      const stop = subscribeLive(where, roomOf(viewKey), (event) => {
        if (event.pubkey === mine) return;
        const message = readLiveEvent(event, keys, epoch, rostersRef.current.get(entry.coordinate) ?? null);
        if (message) onMessage(message);
      });
      // Writing live needs my writer identity (an attestation the first time: one signer prompt, as for saving).
      const writer = canWrite(entry) ? writerFor(entry, signer).catch(() => null) : Promise.resolve(null);
      return {
        send: (payload: Omit<LivePayload, "v" | "att">) => {
          void writer.then((identity) => {
            if (!identity) return;
            const event = buildLiveEvent({ viewKey, secret: identity.secret, payload: { ...payload, v: 1, ...(identity.attestation ? { att: identity.attestation } : {}) } });
            if (event) sendQuietly(event, where);
          });
        },
        close: stop,
      };
    },
    [relays, signer],
  );

  // --- sharing a collaborative sheet (docs/collaboration.md) ---------------------------------------------------------

  const ownerOnly = (entry: LibraryEntry) => {
    if (!signer || !pubkey) throw new Error("Please sign in first.");
    if (entry.role !== "owner" || !entry.editKey || !entry.collab) throw new Error("Only the owner can manage access.");
    if (entry.draft) throw new Error("Save the sheet first, then share it.");
    return { signer, pubkey, editKey: entry.editKey, collab: entry.collab };
  };

  /** The roster as last published, or the one a sheet has before it is first shared (only the owner writes). */
  const rosterOf = useCallback(
    async (entry: LibraryEntry): Promise<Roster> => {
      const fresh = () => ({ v: 1 as const, epoch: entry.collab?.epoch ?? 1, mode: entry.collab?.mode ?? ("invited" as const), members: [] });
      // Known from opening the sheet (and kept current by its subscription): no wait on the relays.
      if (rostersRef.current.has(entry.coordinate)) return rostersRef.current.get(entry.coordinate) ?? fresh();
      const state = await fetchCollabState(mergeRelays(relays, entry.relayHints ?? []), entry, 5000);
      rosterAtRef.current.set(entry.coordinate, Math.max(rosterAtRef.current.get(entry.coordinate) ?? 0, state.rosterAt));
      return state.roster ?? fresh();
    },
    [relays],
  );

  const publishRoster = useCallback(
    async (entry: LibraryEntry, roster: Roster) => {
      // Strictly after the roster it replaces: relays keep one per sheet, and a tie may go to the older one.
      const createdAt = Math.max(Math.floor(Date.now() / 1000), (rosterAtRef.current.get(entry.coordinate) ?? 0) + 1);
      const event = buildRosterEvent({ keys: sheetKeysOf(entry), roster, anchorSecret: entry.editKey as string, createdAt });
      await publishEvent(event, mergeRelays(relays, entry.relayHints ?? []));
      rostersRef.current.set(entry.coordinate, roster);
      rosterAtRef.current.set(entry.coordinate, createdAt);
    },
    [relays],
  );

  /** Seals the sheet's keys (or, `revoked`, the news that access ended) to one person, on the relays they read. */
  const sendInvitation = useCallback(
    async (entry: LibraryEntry, to: string, role: "editor" | "viewer", revoked = false) => {
      if (!signer || !pubkey || !entry.collab) throw new Error("Please sign in first.");
      const invitation: Invitation = {
        sheetId: entry.id,
        anchor: entry.editPubkey,
        viewKeys: revoked ? {} : Object.fromEntries(Object.entries(entry.collab.viewKeys).map(([epoch, key]) => [Number(epoch), key])),
        epoch: entry.collab.epoch,
        role,
        title: revoked ? "" : entry.title,
        ownerPubkey: pubkey,
        ownerName: entry.ownerName,
        relays: entry.relayHints,
        color: entry.color,
        ...(revoked ? { revoked: true } : {}),
      };
      const wrap = await wrapInvitation(signer, to, invitation);
      await publishEvent(wrap, mergeRelays(relays, entry.relayHints ?? []));
      // Also to the relays they read (NIP-65), without making the owner wait for that lookup.
      void fetchUserRelays(relays, to)
        .then((inbox) => {
          const extra = inbox.filter((url) => !relays.includes(url));
          return extra.length ? publishEvent(wrap, extra) : undefined;
        })
        .catch(() => undefined);
    },
    [pubkey, relays, signer],
  );

  const updateEntry = useCallback(
    async (next: LibraryEntry) => {
      replaceEntries(entriesRef.current.map((item) => (item.coordinate === next.coordinate ? next : item)));
      await persistEntry(next);
    },
    [persistEntry, replaceEntries],
  );

  /**
   * The owner's version with every other writer's last edits merged in, as a document (null when the sheet is too big
   * to merge in memory; then the owner's version is kept as it is).
   */
  const mergedOwnerDocument = useCallback(
    async (entry: LibraryEntry, own: Version, others: Version[]): Promise<SheetDocument | null> => {
      try {
        assertOpenable(own.root);
      } catch {
        return null;
      }
      const fetchBody = (ref: Parameters<typeof downloadTabBody>[0], servers: string[], type?: number) => downloadTabBody(ref, [...servers, ...serversRef.current], undefined, type);
      const store = BigSheetStore.fromDocument(normalizeWorkbook(await parseRootV2(own.root, fetchBody), entry.title));
      await store.open();
      for (const version of others) await mergeVersion(store, theirVersion(version));
      return store.toDocument();
    },
    [theirVersion],
  );

  /**
   * A new epoch: a fresh view key, so whoever is removed (and every old link) can read nothing written from now on.
   * Everyone's last edits are merged into the owner's version first, which is then stored under the new key; the
   * roster moves to the new epoch; the people who stay get the new key; the removed are told their access ended.
   */
  const rotateKeys = useCallback(
    async (entry: LibraryEntry, removed: string[]): Promise<LibraryEntry> => {
      const { editKey, collab } = ownerOnly(entry);
      const where = mergeRelays(relays, entry.relayHints ?? []);
      const state = await fetchCollabState(where, entry);
      rosterAtRef.current.set(entry.coordinate, Math.max(rosterAtRef.current.get(entry.coordinate) ?? 0, state.rosterAt));
      const before = state.roster ?? { v: 1 as const, epoch: collab.epoch, mode: collab.mode ?? "invited", members: [] };
      const epoch = Math.max(before.epoch, collab.epoch) + 1;
      const viewKey = generateDocKeys().viewKey;
      const linkWriteKey = before.mode === "link" ? newAuthorKey() : undefined;
      const next: LibraryEntry = {
        ...entry,
        viewKey,
        collab: { ...collab, epoch, viewKeys: { ...collab.viewKeys, [epoch]: viewKey }, mode: before.mode, linkWriteKey },
        sharedWith: entry.sharedWith.filter((person) => !removed.includes(person.pubkey)),
      };
      const nextKeys = sheetKeysOf(next);
      const own = state.versions.find((version) => version.author === entry.editPubkey);
      if (own) {
        const others = state.versions.filter((version) => version !== own);
        const merged = others.length > 0 ? await mergedOwnerDocument(entry, own, others) : null;
        const event = merged
          ? await buildEvent(next.coordinate, { sheetId: entry.id, document: merged, viewKey, editKey, collab: { keys: nextKeys, epoch, secret: editKey } })
          : buildVersionEvent({ keys: nextKeys, epoch, root: own.root, secret: editKey });
        await publishEvent(event, where);
        next.lastEventAt = event.created_at * 1000;
        next.lastEventId = event.id;
      }
      const roster: Roster = {
        ...before,
        epoch,
        members: before.members.filter((member) => !removed.includes(member.pubkey)),
        ...(linkWriteKey ? { linkWriter: publicKeyOf(linkWriteKey) } : {}),
      };
      await publishRoster(next, roster);
      await Promise.all([
        ...roster.members.map((member) => sendInvitation(next, member.pubkey, member.role)),
        ...removed.map((person) => sendInvitation(next, person, "viewer", true)),
      ]);
      await updateEntry(next);
      return next;
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [buildEvent, mergedOwnerDocument, publishRoster, relays, sendInvitation, updateEntry],
  );

  /** Invites someone (or changes their role): the roster lists them, and an invitation brings them the keys. */
  const resetLinks = useCallback((entry: LibraryEntry) => rotateKeys(entry, []), [rotateKeys]);

  const shareCollaborative = useCallback(
    async (entry: LibraryEntry, collaborator: Collaborator, role: "viewer" | "editor") => {
      ownerOnly(entry);
      const roster = await rosterOf(entry);
      await publishRoster(entry, { ...roster, members: [...roster.members.filter((m) => m.pubkey !== collaborator.pubkey), { pubkey: collaborator.pubkey, role }] });
      await sendInvitation(entry, collaborator.pubkey, role);
      await updateEntry({
        ...entry,
        sharedWith: [...entry.sharedWith.filter((person) => person.pubkey !== collaborator.pubkey), { ...collaborator, role, grantedAt: Date.now() }],
      });
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [publishRoster, rosterOf, sendInvitation, updateEntry],
  );

  /** Turns editing by link on or off. Turning it on (or resetting it) makes a new edit link; old ones stop working. */
  const setLinkEditing = useCallback(
    async (entry: LibraryEntry, on: boolean) => {
      const { collab } = ownerOnly(entry);
      const roster = await rosterOf(entry);
      const linkWriteKey = on ? newAuthorKey() : undefined;
      await publishRoster(entry, { ...roster, mode: on ? "link" : "invited", ...(linkWriteKey ? { linkWriter: publicKeyOf(linkWriteKey) } : { linkWriter: undefined }) });
      const next: LibraryEntry = { ...entry, collab: { ...collab, mode: on ? "link" : "invited", linkWriteKey } };
      await updateEntry(next);
      return next;
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [publishRoster, rosterOf, updateEntry],
  );

  const shareSheet = useCallback(
    async (entry: LibraryEntry, collaborator: Collaborator, role: "viewer" | "editor") => {
      if (isCollab(entry)) return shareCollaborative(entry, collaborator, role);
      if (!signer || !pubkey) throw new Error("Please sign in first.");
      if (entry.role !== "owner") throw new Error("Only the owner can manage access.");
      const now = Date.now();
      const recipientRelays = await fetchUserRelays(relays, collaborator.pubkey).catch(() => []);
      const grantRelays = mergeRelays(relays, entry.relayHints ?? [], recipientRelays);
      const payload: SheetGrantPayload = {
        version: 1,
        sheetId: entry.id,
        coordinate: entry.coordinate,
        editPubkey: entry.editPubkey,
        viewKey: entry.viewKey,
        editKey: role === "editor" ? entry.editKey : undefined,
        title: entry.title,
        role,
        ownerPubkey: pubkey,
        ownerName: entry.ownerName,
        grantedAt: now,
        color: entry.color,
        relayHints: entry.relayHints,
      };
      const content = await signer.nip44Encrypt(collaborator.pubkey, JSON.stringify(payload));
      const signed = await signer.signEvent({
        kind: KIND_SHEET_GRANT,
        created_at: Math.floor(now / 1000),
        tags: [
          ["d", `${entry.id}:${collaborator.pubkey}`],
          ["p", collaborator.pubkey],
        ],
        content,
      });
      await publishEvent(signed, grantRelays);

      const nextCollaborator: Collaborator = {
        ...collaborator,
        role,
        grantedAt: now,
      };
      const updated: LibraryEntry = {
        ...entry,
        sharedWith: [
          ...entry.sharedWith.filter((person) => person.pubkey !== collaborator.pubkey),
          nextCollaborator,
        ],
      };
      const next = entriesRef.current.map((item) =>
        item.coordinate === entry.coordinate ? updated : item,
      );
      replaceEntries(next);
      await persistEntry(updated);
    },
    [persistEntry, pubkey, relays, replaceEntries, signer, shareCollaborative],
  );

  const revokeAccess = useCallback(
    async (entry: LibraryEntry, targetPubkey: string) => {
      // Removing someone from a collaborative sheet moves it to a new key they do not get.
      if (isCollab(entry)) {
        await rotateKeys(entry, [targetPubkey]);
        return;
      }
      if (!signer || !pubkey) throw new Error("Please sign in first.");
      if (entry.role !== "owner") throw new Error("Only the owner can manage access.");
      const recipientRelays = await fetchUserRelays(relays, targetPubkey).catch(() => []);
      const grantRelays = mergeRelays(relays, entry.relayHints ?? [], recipientRelays);
      const dTag = `${entry.id}:${targetPubkey}`;
      const existing = await fetchLatestEvent(
        grantRelays,
        {
          kinds: [KIND_SHEET_GRANT],
          authors: [pubkey],
          "#d": [dTag],
          limit: 1,
        },
        5000,
      );
      const now = Date.now();
      const createdAt = Math.max(
        Math.floor(now / 1000),
        (existing?.created_at ?? 0) + 1,
      );
      const payload: SheetGrantPayload = {
        version: 1,
        sheetId: entry.id,
        coordinate: entry.coordinate,
        editPubkey: entry.editPubkey,
        viewKey: entry.viewKey,
        title: entry.title,
        role: "viewer",
        ownerPubkey: pubkey,
        ownerName: entry.ownerName,
        grantedAt: now,
        revoked: true,
        color: entry.color,
        relayHints: entry.relayHints,
      };
      const content = await signer.nip44Encrypt(targetPubkey, JSON.stringify(payload));
      const signed = await signer.signEvent({
        kind: KIND_SHEET_GRANT,
        created_at: createdAt,
        tags: [
          ["d", dTag],
          ["p", targetPubkey],
        ],
        content,
      });
      await publishEvent(signed, grantRelays);

      const updated: LibraryEntry = {
        ...entry,
        sharedWith: entry.sharedWith.filter((person) => person.pubkey !== targetPubkey),
      };
      const next = entriesRef.current.map((item) =>
        item.coordinate === entry.coordinate ? updated : item,
      );
      replaceEntries(next);
      await persistEntry(updated);
    },
    [persistEntry, pubkey, relays, replaceEntries, signer, rotateKeys],
  );

  /**
   * Turns a sheet from before collaboration (one shared edit key) into a collaborative one. It gets fresh keys and a
   * new address, so whoever held the old shared edit key or an old link is cut off; its content moves over without
   * re-uploading a chunk (each chunk has its own key; only the small root is new). The old sheet is deleted, and the
   * people it was shared with are invited again with the same roles. Returns the new entry (the old one is gone).
   */
  const enableCollaboration = useCallback(
    async (entry: LibraryEntry): Promise<LibraryEntry> => {
      if (!signer || !pubkey) throw new Error("Please sign in first.");
      if (entry.role !== "owner" || !entry.editKey) throw new Error("Only the owner can turn on collaboration.");
      if (entry.collab) return entry;
      const { doc } = await loadDocument(entry);
      const keys = generateDocKeys();
      const coordinate = coordinateFor(keys.editPubkey, entry.id);
      reuseRef.current.set(coordinate, reuseFor(entry.coordinate));
      let next: LibraryEntry = {
        ...entry,
        coordinate,
        editPubkey: keys.editPubkey,
        editKey: keys.editKey,
        viewKey: keys.viewKey,
        collab: { epoch: 1, viewKeys: { "1": keys.viewKey } },
        sharedWith: [],
        lastEventAt: undefined,
        lastEventId: undefined,
      };
      replaceEntries([next, ...entriesRef.current.filter((item) => item.coordinate !== entry.coordinate)]);
      await saveDocument(next, doc);
      next = entriesRef.current.find((item) => item.coordinate === coordinate) ?? next;
      await persistEntry(next);
      // The people it was shared with: their old grant is withdrawn, and they are invited to the new sheet.
      for (const person of entry.sharedWith) {
        await revokeAccess(entry, person.pubkey).catch(() => undefined);
      }
      for (const person of entry.sharedWith) {
        await shareCollaborative(next, person, person.role);
        next = entriesRef.current.find((item) => item.coordinate === coordinate) ?? next;
      }
      // The old sheet goes: its event is deleted and its library entry tombstoned.
      try {
        await publishEvent(buildSheetDeletionEvent({ sheetId: entry.id, editKey: entry.editKey, eventId: entry.lastEventId }), relays);
      } catch {
        // Relays may keep old ciphertext; nobody can write it any more without the old key's holders.
      }
      await persistEntry(entry, true).catch(() => undefined);
      removeDocCache(entry);
      replaceEntries(entriesRef.current.filter((item) => item.coordinate !== entry.coordinate));
      return next;
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [loadDocument, persistEntry, pubkey, relays, replaceEntries, reuseFor, revokeAccess, saveDocument, shareCollaborative, signer],
  );

  const subscribeToEntry = useCallback(
    (entry: LibraryEntry, onEvent: (event: Event) => void) =>
      isCollab(entry)
        ? subscribeCollab(mergeRelays(relays, entry.relayHints ?? []), entry.editPubkey, entry.id, onEvent)
        : subscribeSheet(mergeRelays(relays, entry.relayHints ?? []), entry.editPubkey, entry.id, onEvent),
    [relays],
  );

  const buildShareLink = useCallback(
    (entry: LibraryEntry, mode: "view" | "edit") => {
      const naddr = nip19.naddrEncode({
        kind: KIND_SHEET,
        pubkey: entry.editPubkey,
        identifier: entry.id,
        relays: entry.relayHints?.slice(0, 3) ?? relays.slice(0, 3),
      });
      // A collaborative sheet's links never carry the anchor key (that is the owner's alone): see linkKeys.
      const keys: Record<string, string> = isCollab(entry) ? linkKeys(entry, mode) : { viewKey: entry.viewKey };
      if (!isCollab(entry) && mode === "edit" && entry.editKey) keys.editKey = entry.editKey;
      return `${publicOrigin()}/s/${naddr}${SHARE_HASH_PREFIX}${encodeNKeys(keys)}`;
    },
    [relays],
  );

  const value = useMemo<LibraryContextValue>(
    () => ({
      entries: entries.map((entry) => (entry.storedBytes ? entry : { ...entry, storedBytes: sizesRef.current.get(entry.coordinate) })),
      loading,
      error,
      refresh,
      createSheet,
      importDocument,
      importStreamed,
      bigSheetUpload,
      publishBigRoot,
      getEntry,
      getEntryByNaddr,
      parseShareLink,
      addLinkEntry,
      loadDocument,
      loadCachedDocument,
      openLocalFile,
      saveLocalFile,
      moveFileToCloud,
      syncFileToCloud,
      setFileCloud,
      noteLocalFile,
      storeBigFile,
      bigFileState,
      moveBigFileToCloud,
      fetchRemoteDocument,
      saveDocument,
      updateTitle,
      deleteSheet,
      shareSheet,
      revokeAccess,
      setLinkEditing,
      resetLinks,
      enableCollaboration,
      subscribeToEntry,
      collabVersions,
      readIncoming,
      openLive,
      buildShareLink,
      blossomServers,
      refreshBlossomServers: fetchServers,
      saveBlossomServers,
      uploadPrefs,
      saveUploadPrefs,
    }),
    [
      entries,
      loading,
      error,
      refresh,
      createSheet,
      importDocument,
      importStreamed,
      bigSheetUpload,
      publishBigRoot,
      getEntry,
      getEntryByNaddr,
      parseShareLink,
      addLinkEntry,
      loadDocument,
      loadCachedDocument,
      openLocalFile,
      saveLocalFile,
      moveFileToCloud,
      syncFileToCloud,
      setFileCloud,
      noteLocalFile,
      storeBigFile,
      bigFileState,
      moveBigFileToCloud,
      fetchRemoteDocument,
      saveDocument,
      updateTitle,
      deleteSheet,
      shareSheet,
      revokeAccess,
      setLinkEditing,
      resetLinks,
      enableCollaboration,
      subscribeToEntry,
      collabVersions,
      readIncoming,
      openLive,
      buildShareLink,
      blossomServers,
      fetchServers,
      saveBlossomServers,
      uploadPrefs,
      saveUploadPrefs,
    ],
  );

  return <LibraryContext.Provider value={value}>{children}</LibraryContext.Provider>;
}

export function useLibrary(): LibraryContextValue {
  const context = useContext(LibraryContext);
  if (!context) throw new Error("useLibrary must be used within LibraryProvider");
  return context;
}
