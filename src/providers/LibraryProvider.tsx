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
import { dataLayer } from "@formstr/local-relay";
import type { Sheet } from "../lib/legacy/fortuneFormat";
import {
  CLIENT_TAG,
  KIND_APP_DATA,
  KIND_BLOSSOM_SERVERS,
  UPLOAD_PREFS_D,
  KIND_SHEET,
  KIND_SHEET_GRANT,
  KIND_SHEET_META,
  KIND_SHEET_ROSTER,
  SHARE_HASH_PREFIX,
} from "../lib/constants";
import {
  buildSheetDeletionEvent,
  buildSheetEvent,
  buildSheetRoot,
  decodeSheetEvent,
  decryptWithSecret,
  generateDocKeys,
  sheetCopyTemplate,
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
  subscribeSheet,
} from "../lib/nostr";
import { createWorkbookFromFortune } from "../lib/workbook";
import { BlobUnavailableError, isSheetRootV2, NoStorageServerError, SheetTooLargeToOpenError, type SheetRootV2 } from "../lib/v2/root";
import { deleteBlobs, editKeySigner, mergeServers } from "../lib/v2/blossom";
import { BlobJanitor, holdsOfMemory, holdsOfRoot, loadPendingDeletes, savePendingDeletes, type BlobHold } from "../lib/v2/cleanup";
import { uploadProgress } from "../lib/v2/progress";
import { templateById } from "../lib/templates";
import {
  loadDocCache,
  loadHiddenCoordinates,
  loadLibraryCache,
  loadUploadPrefs,
  saveUploadPrefs as persistUploadPrefs,
  type UploadPrefs,
  saveDocCache,
  saveHiddenCoordinates,
  saveLibraryCache,
} from "../lib/local";
import { mergeRelays, randomId, toNpub } from "../lib/utils";
import { encodeNKeys, decodeNKeys } from "../lib/nkeys";
import {
  canWrite as rosterCanWrite,
  copiesFilter,
  decodeRoster,
  isAllowedCopy,
  readableCopies,
  removeMember,
  rootAddress,
  rosterD,
  rosterTemplate,
  ROSTER_CHANGED_EVENT,
  selectTip,
  upsertMember,
  type SheetRoster,
} from "../lib/sharing";
import { collabRoom } from "../lib/collab/sessionKeys";
import { canEditEntry } from "../lib/types";
import type {
  Collaborator,
  LibraryEntry,
  LoadedDocument,
  SheetDocument,
  SheetGrantPayload,
  SheetIndexPayload,
  SheetMetaPayload,
} from "../lib/types";
import type { FileSigner } from "@formstr/drive-sdk";
import { useAuth, type ActiveSigner } from "./AuthProvider";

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
  importStreamed: (title: string, file: File, signal?: AbortSignal) => Promise<{ entry: LibraryEntry; dropped: string[] }>;
  getEntry: (idOrCoordinate: string) => LibraryEntry | undefined;
  getEntryByNaddr: (naddr: string) => LibraryEntry | undefined;
  parseShareLink: (naddr: string, hash: string) => LibraryEntry | null;
  addLinkEntry: (entry: LibraryEntry) => void;
  loadDocument: (entry: LibraryEntry) => Promise<LoadedDocument>;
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
  subscribeToEntry: (entry: LibraryEntry, onEvent: (event: Event) => void) => () => void;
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
  /** Signs a big sheet's updated root (its edit key, or the writer's own key on a multi-writer sheet) and publishes it. */
  publishBigRoot: (entry: LibraryEntry, root: SheetRootV2) => Promise<void>;
  /** Multi-writer sheets: the owner's roster (who may write), read from the relays; null when there is none. */
  rosterFor: (entry: LibraryEntry, fresh?: boolean) => Promise<SheetRoster | null>;
  /** Multi-writer sheets, owner only: "Anyone with the link can edit" on or off (the roster's mode). */
  setLinkEditing: (entry: LibraryEntry, open: boolean) => Promise<void>;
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
    ...(item.access === "roster" ? { access: "roster" as const } : {}),
  };
}

function grantToEntry(event: Event, payload: SheetGrantPayload): LibraryEntry | null {
  // An older sheet's revoked grant removes it. On a multi-writer sheet the person still holds the view key (as in
  // Pages), so it stays in their library as view-only; the roster no longer lets them write.
  if (payload.revoked && payload.access !== "roster") return null;
  if (payload.revoked) payload = { ...payload, role: "viewer" };
  if (!isHexKey(payload.viewKey) || !isHexKey(payload.editPubkey)) return null;
  if (payload.role !== "viewer" && payload.role !== "editor") return null;
  const coordinate = payload.coordinate || coordinateFor(payload.editPubkey, payload.sheetId);
  const id = payload.sheetId || parseCoordinate(coordinate)?.id;
  if (!id) return null;
  const editKey =
    payload.access !== "roster" && payload.role === "editor" && isHexKey(payload.editKey) ? payload.editKey : undefined;
  const roster = payload.access === "roster";
  return {
    id,
    coordinate,
    editPubkey: payload.editPubkey,
    viewKey: payload.viewKey,
    editKey,
    title: payload.title || "Shared spreadsheet",
    // A multi-writer sheet's role is what the owner said; the roster decides whether they can write.
    role: roster ? payload.role : editKey ? "editor" : "viewer",
    ...(roster ? { access: "roster" as const } : {}),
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
    timestamps.set(d, Math.max(timestamps.get(d) ?? 0, event.created_at));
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
      if (meta.deleted) {
        deleted.add(d);
        entries.delete(d);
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
      (() => {
        try {
          return Object.entries(JSON.parse(window.localStorage.getItem("formstr-sheets:sizes") ?? "{}") as Record<string, number>);
        } catch {
          return [];
        }
      })(),
    ),
  );
  const noteSize = useCallback(
    (coordinate: string, bytes: number) => {
      sizesRef.current.set(coordinate, bytes);
      try {
        window.localStorage.setItem("formstr-sheets:sizes", JSON.stringify(Object.fromEntries(sizesRef.current)));
      } catch {
        // Sizes are a convenience; the card just shows none.
      }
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
    const missing = entries.filter((entry) => !entry.storedBytes && !sizesRef.current.has(entry.coordinate) && !sizeLookups.current.has(entry.coordinate));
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

  // --- multi-writer sheets (Formstr Pages model) -------------------------------------------------
  /** Rosters as last read, by root address. */
  const rostersRef = useRef(new Map<string, SheetRoster | null>());
  /** The latest copy of each allowed writer, as last read, by root address (used to keep their files). */
  const copiesRef = useRef(new Map<string, Event[]>());

  const ownerOf = (entry: LibraryEntry) => parseCoordinate(entry.coordinate)?.pubkey ?? entry.editPubkey;
  const relaysOf = useCallback((entry: LibraryEntry) => mergeRelays(relays, entry.relayHints ?? []), [relays]);

  const rosterFor = useCallback(
    async (entry: LibraryEntry, fresh = false): Promise<SheetRoster | null> => {
      if (!fresh && rostersRef.current.has(entry.coordinate)) return rostersRef.current.get(entry.coordinate) ?? null;
      const owner = ownerOf(entry);
      const event = await fetchLatestEvent(
        relaysOf(entry),
        { kinds: [KIND_SHEET_ROSTER], authors: [owner], "#d": [rosterD(owner, entry.id)], limit: 1 },
        5000,
      );
      const roster = event ? decodeRoster(event, entry.viewKey) : null;
      rostersRef.current.set(entry.coordinate, roster);
      return roster;
    },
    [relaysOf],
  );

  /** Reads the roster, then the latest copy of every writer it allows, and picks the newest (Pages' resolution). */
  const resolveCopies = useCallback(
    async (entry: LibraryEntry): Promise<{ roster: SheetRoster | null; tip: Event | null; writer: boolean }> => {
      const owner = ownerOf(entry);
      const roster = await rosterFor(entry, true);
      const found = await fetchEvents(relaysOf(entry), copiesFilter(owner, entry.id, roster, entry.viewKey), 7000);
      // Relays keep one event per writer for a replaceable address; keep the newest of each in case they sent more.
      const latest = new Map<string, Event>();
      for (const event of readableCopies(found, entry.id, entry.viewKey)) {
        if (!isAllowedCopy(event, owner, roster)) continue;
        const known = latest.get(event.pubkey);
        if (!known || event.created_at > known.created_at) latest.set(event.pubkey, event);
      }
      const copies = [...latest.values()];
      copiesRef.current.set(entry.coordinate, copies);
      return { roster, tip: selectTip(copies), writer: rosterCanWrite(owner, roster, pubkey) };
    },
    [pubkey, relaysOf, rosterFor],
  );

  /** Is this a multi-writer sheet? Known from the entry, or found out from a roster (a view link carries only the view key). */
  const isRosterSheet = useCallback(
    async (entry: LibraryEntry): Promise<boolean> => {
      if (entry.access === "roster") return true;
      if (entry.editKey) return false;
      return (await rosterFor(entry)) !== null;
    },
    [rosterFor],
  );

  /** Marks a library entry as multi-writer and remembers whether this person may write. */
  const noteAccess = useCallback(
    (entry: LibraryEntry, writer: boolean) => {
      const current = entriesRef.current.find((item) => item.coordinate === entry.coordinate);
      if (!current || (current.access === "roster" && current.canWrite === writer)) return;
      const role = current.role === "owner" ? "owner" : writer ? "editor" : "viewer";
      replaceEntries(entriesRef.current.map((item) => (item.coordinate === entry.coordinate ? { ...item, access: "roster", canWrite: writer, role } : item)));
    },
    [replaceEntries],
  );

  /** The newest saved version: the sheet's one event (older sheets), or the newest allowed copy (multi-writer). */
  const latestVersion = useCallback(
    async (entry: LibraryEntry): Promise<{ event: Event | null; writer?: boolean }> => {
      if (await isRosterSheet(entry)) {
        const { tip, writer } = await resolveCopies(entry);
        noteAccess(entry, writer);
        return { event: tip, writer };
      }
      const event = await fetchLatestEvent(
        relaysOf(entry),
        { kinds: [KIND_SHEET], authors: [entry.editPubkey], "#d": [entry.id], limit: 1 },
        7000,
      );
      return { event };
    },
    [isRosterSheet, noteAccess, relaysOf, resolveCopies],
  );

  const buildEvent = useCallback(
    async (coordinate: string, params: Omit<Parameters<typeof buildSheetEvent>[0], "blossom" | "editKey"> & { editKey?: string }) => {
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
        if (params.editKey) return buildSheetEvent({ ...params, editKey: params.editKey, onSize: (bytes) => noteSize(coordinate, bytes), blossom });
        // A multi-writer sheet: this writer's own copy, signed with their own key.
        if (!signer) throw new Error("Sign in to save this sheet.");
        const root = await buildSheetRoot({ document: params.document, blossom, onSize: (bytes) => noteSize(coordinate, bytes) });
        const template = sheetCopyTemplate(
          { sheetId: params.sheetId, viewKey: params.viewKey, createdAt: params.createdAt ?? Math.floor(Date.now() / 1000), room: collabRoom(params.viewKey) },
          root,
        );
        return (await signer.signEvent(template)) as Event;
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
      if (!signer || !pubkey || entry.source === "grant") return;
      const payload: SheetMetaPayload = {
        version: 1,
        entry,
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
        tags: [
          ["d", entry.coordinate],
          ["client", CLIENT_TAG],
          ["encrypted", "nip44"],
        ],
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
        loadGrantEntries(signer, pubkey, relays),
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

      const merged = [...indexEntries, ...grantEntries].sort(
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


  // A sheet shared with this person while the app is open shows up in "Shared with me" without a reload.
  const refreshRef = useRef(refresh);
  refreshRef.current = refresh;
  useEffect(() => {
    if (!pubkey) return;
    const since = Math.floor(Date.now() / 1000) - 5;
    let timer: number | undefined;
    const handle = dataLayer.observe(
      [{ kinds: [KIND_SHEET_GRANT], "#p": [pubkey], since }],
      {
        onEvent: (event) => {
          if ((event as Event).created_at < since) return;
          // Several grants can arrive together: refresh once.
          window.clearTimeout(timer);
          timer = window.setTimeout(() => void refreshRef.current(), 800);
        },
      },
      { relays },
    );
    return () => {
      window.clearTimeout(timer);
      handle.unobserve();
    };
  }, [pubkey, relays]);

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
      // A new sheet is multi-writer (Formstr Pages model): the owner's own copy at the owner's address, plus a roster.
      const viewKey = generateDocKeys().viewKey;
      const id = randomId(12);
      const coordinate = rootAddress(pubkey, id);
      const now = Date.now();
      const finalDocument: SheetDocument = {
        ...document,
        title,
        createdAt: now,
        updatedAt: now,
      };
      const event = await buildEvent(coordinate, {
        sheetId: id,
        document: finalDocument,
        viewKey,
        createdAt: Math.floor(now / 1000),
      });
      const roster: SheetRoster = { v: 2, mode: "restricted", title, members: [] };
      const rosterEvent = (await signer.signEvent(rosterTemplate(pubkey, id, roster, viewKey, Math.floor(now / 1000)))) as Event;
      rostersRef.current.set(coordinate, roster);
      const ownerProfile = profileFor(pubkey);
      const entry: LibraryEntry = {
        id,
        coordinate,
        editPubkey: pubkey,
        viewKey,
        access: "roster",
        canWrite: true,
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
        lastEventAt: event.created_at * 1000,
        lastEventId: event.id,
        source: "owned",
        storedBytes: sizesRef.current.get(coordinate),
      };

      saveDocCache(entry, finalDocument, {
        savedAt: now,
        eventCreatedAt: event.created_at * 1000,
        eventId: event.id,
        pending: true,
      });

      const next = [entry, ...entriesRef.current.filter((item) => item.coordinate !== entry.coordinate)];
      replaceEntries(next);
      void publishEvent(event, relays).catch(() => {});
      void publishEvent(rosterEvent, relays).catch(() => {});
      void persistEntry(entry).catch(() => {
        setError("The sheet is saved on this device, but its library metadata didn't reach a relay.");
      });
      return entry;
    },
    [buildEvent, persistEntry, profileFor, pubkey, relays, replaceEntries, signer],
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
      return createFromDocument(title, document, "import", "#FF5A36");
    },
    [createFromDocument],
  );

  const importStreamed = useCallback(
    async (title: string, file: File, signal?: AbortSignal): Promise<{ entry: LibraryEntry; dropped: string[] }> => {
      if (!signer || !pubkey) throw new Error("Please sign in first.");
      const servers = serversRef.current.length > 0 ? serversRef.current : await fetchServers();
      // Unticked servers are never uploaded to; every ticked one gets every blob.
      const targets = servers.filter((url) => !prefsRef.current.off.includes(url));
      const viewKey = generateDocKeys().viewKey;
      const id = randomId(12);
      const { root, summary } = await importXlsxToBlossom(file, {
        title,
        servers: targets,
        replicas: targets.length,
        signer,
        onProgress: uploadProgress.report,
        signal,
      });
      // A multi-writer sheet: the owner's copy and the roster.
      const coordinate = rootAddress(pubkey, id);
      const now = Math.floor(Date.now() / 1000);
      const event = (await signer.signEvent(sheetCopyTemplate({ sheetId: id, viewKey, createdAt: now, room: collabRoom(viewKey) }, root))) as Event;
      const roster: SheetRoster = { v: 2, mode: "restricted", title, members: [] };
      const rosterEvent = (await signer.signEvent(rosterTemplate(pubkey, id, roster, viewKey, now))) as Event;
      rostersRef.current.set(coordinate, roster);
      // No local copy of a streamed sheet exists (it would not fit), so the event must reach a relay.
      await publishEvent(event, relays);
      void publishEvent(rosterEvent, relays).catch(() => {});
      const ownerProfile = profileFor(pubkey);
      const entry: LibraryEntry = {
        id,
        coordinate,
        editPubkey: pubkey,
        viewKey,
        access: "roster",
        canWrite: true,
        title,
        role: "owner",
        ownerPubkey: pubkey,
        ownerName: ownerProfile?.displayName || ownerProfile?.name,
        ownerPicture: ownerProfile?.picture,
        createdAt: root.createdAt,
        updatedAt: root.updatedAt,
        sharedWith: [],
        template: "import",
        color: "#FF5A36",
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
      if (!canEditEntry(entry)) throw new Error("You can only view this sheet.");
      const ticked = serversRef.current.filter((url) => !prefsRef.current.off.includes(url));
      const targets = ticked.length > 0 ? ticked : holdersFor(entry.coordinate);
      const uploadSigner = signer ?? (entry.editKey ? editKeySigner(entry.editKey) : null);
      if (!uploadSigner) throw new Error("Sign in to save this sheet.");
      return {
        servers: targets,
        replicas: targets.length,
        signer: uploadSigner,
      };
    },
    [holdersFor, signer],
  );

  const publishBigRoot = useCallback(
    async (entry: LibraryEntry, root: SheetRootV2) => {
      if (!canEditEntry(entry)) throw new Error("You can only view this sheet.");
      const previous = entry.lastEventAt ? Math.floor(entry.lastEventAt / 1000) : 0;
      const createdAt = Math.max(Math.floor(Date.now() / 1000), previous + 1);
      let event: Event;
      if (entry.editKey) {
        event = sheetEventFromRoot({ sheetId: entry.id, viewKey: entry.viewKey, editKey: entry.editKey, createdAt }, root);
      } else {
        // A multi-writer sheet: this writer's own copy, signed with their own key.
        if (!signer) throw new Error("Sign in to save this sheet.");
        event = (await signer.signEvent(sheetCopyTemplate({ sheetId: entry.id, viewKey: entry.viewKey, createdAt, room: collabRoom(entry.viewKey) }, root))) as Event;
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
      return existing ?? null;
    } catch {
      return null;
    }
  }, []);

  const addLinkEntry = useCallback(
    (entry: LibraryEntry) => {
      const current = entriesRef.current;
      const existing = current.find((item) => item.coordinate === entry.coordinate);
      if (existing) {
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

  const loadDocument = useCallback(
    async (entry: LibraryEntry): Promise<LoadedDocument> => {
      const local = loadDocCache(entry);
      if (local?.pending && Date.now() - local.savedAt < 15_000) {
        return { doc: local.doc, event: null, localOnly: true, pending: true };
      }
      const { event, writer } = await latestVersion(entry);
      const access = writer === undefined ? {} : { canWrite: writer };

      if (event) {
        const remoteTime = event.created_at * 1000;
        if (
          local &&
          (local.pending ||
            (local.savedAt > remoteTime && local.doc.updatedAt >= remoteTime))
        ) {
          return { doc: local.doc, event, localOnly: false, pending: !!local.pending, ...access };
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
        saveDocCache(entry, remoteDocument, {
          savedAt: remoteTime,
          eventCreatedAt: remoteTime,
          eventId: event.id,
          pending: false,
        });
        return { doc: remoteDocument, event, localOnly: false, pending: false, ...access };
      }

      if (local) {
        return { doc: local.doc, event: null, localOnly: true, pending: !!local.pending, ...access };
      }
      throw new Error("This sheet has no saved data yet.");
    },
    [latestVersion, replaceEntries, reuseFor],
  );

  const fetchRemoteDocument = useCallback(
    async (entry: LibraryEntry) => {
      const { event } = await latestVersion(entry);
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
    [latestVersion, reuseFor],
  );

  // After a save is published, the files it replaced are deleted from the servers (one save later; see BlobJanitor).
  const janitorsRef = useRef(new Map<string, BlobJanitor>());
  const cleanUpAfterSave = useCallback(
    async (entry: LibraryEntry, before: BlobHold[], tabIds: string[]) => {
      if (!canEditEntry(entry)) return;
      const deleteSigner = signer ?? (entry.editKey ? editKeySigner(entry.editKey) : null);
      if (!deleteSigner) return;
      let janitor = janitorsRef.current.get(entry.coordinate);
      if (!janitor) {
        janitor = new BlobJanitor();
        janitor.restore(loadPendingDeletes(entry.coordinate));
        janitorsRef.current.set(entry.coordinate, janitor);
      }
      janitor.seed(before);
      const due = janitor.published(holdsOfMemory(reuseFor(entry.coordinate), tabIds));
      savePendingDeletes(entry.coordinate, janitor.pending());
      // On a multi-writer sheet another writer's latest copy may still use a file: those are never deleted.
      const othersUse = new Set<string>();
      if (entry.access === "roster") {
        for (const copy of copiesRef.current.get(entry.coordinate) ?? []) {
          if (copy.pubkey === pubkey) continue;
          try {
            const parsed: unknown = JSON.parse(decryptWithSecret(copy.content, entry.viewKey));
            if (isSheetRootV2(parsed)) for (const hold of holdsOfRoot(parsed)) othersUse.add(hold.x);
          } catch {
            // Unreadable copies hold nothing we know of.
          }
        }
      }
      const safe = due.filter((hold) => !othersUse.has(hold.x));
      // Only files this person uploaded can be deleted by them (servers let the uploader delete); others are skipped.
      if (safe.length > 0) await deleteBlobs(safe, { signer: deleteSigner });
    },
    [pubkey, reuseFor, signer],
  );

  /** The files the latest published version of a sheet points at, read from its root only. */
  const publishedHolds = useCallback(
    async (entry: LibraryEntry): Promise<BlobHold[]> => {
      try {
        // A multi-writer sheet: this writer's own previous copy (the files they replace are theirs).
        const author = entry.access === "roster" ? pubkey : entry.editPubkey;
        if (!author) return [];
        const event = await fetchLatestEvent(relays, { kinds: [KIND_SHEET], authors: [author], "#d": [entry.id], limit: 1 }, 3000);
        if (!event) return [];
        const parsed: unknown = JSON.parse(decryptWithSecret(event.content, entry.viewKey));
        return isSheetRootV2(parsed) ? holdsOfRoot(parsed) : [];
      } catch {
        return [];
      }
    },
    [pubkey, relays],
  );

  const saveDocument = useCallback(
    async (entry: LibraryEntry, document: SheetDocument) => {
      if (!canEditEntry(entry)) throw new Error("You have view-only access to this sheet.");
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
          editKey: entry.editKey,
          createdAt,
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
        const next = entriesRef.current.map((item) =>
          item.coordinate === entry.coordinate
            ? {
                ...item,
                title: nextDocument.title,
                updatedAt: now,
                lastEventAt: event.created_at * 1000,
                lastEventId: event.id,
              }
            : item,
        );
        replaceEntries(next);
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
    [buildEvent, cleanUpAfterSave, publishedHolds, relays, replaceEntries, reuseFor],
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

  const deleteSheet = useCallback(
    async (entry: LibraryEntry) => {
      if (entry.role === "owner" && entry.access === "roster" && signer) {
        // A multi-writer sheet: the owner asks relays to drop the sheet (every copy is under the root address).
        try {
          const deletion = (await signer.signEvent({
            kind: 5,
            created_at: Math.floor(Date.now() / 1000),
            tags: [["a", entry.coordinate], ["k", String(KIND_SHEET)], ...(entry.lastEventId ? [["e", entry.lastEventId]] : [])],
            content: "Delete spreadsheet",
          })) as Event;
          await publishEvent(deletion, relays);
        } catch {
          // Local removal still happens.
        }
      } else if (entry.role === "owner" && entry.editKey) {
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
      }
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
    [persistEntry, pubkey, relays, replaceEntries, signer],
  );

  /** Owner only: publishes a changed roster (members, mode), keeping the title. */
  const publishRoster = useCallback(
    async (entry: LibraryEntry, change: (roster: SheetRoster) => SheetRoster) => {
      if (!signer || !pubkey) throw new Error("Please sign in first.");
      if (ownerOf(entry) !== pubkey) throw new Error("Only the owner can manage access.");
      const current = (await rosterFor(entry, true)) ?? { v: 2 as const, mode: "restricted" as const, members: [] };
      const next = change({ ...current, title: entry.title });
      const event = (await signer.signEvent(rosterTemplate(pubkey, entry.id, next, entry.viewKey, Math.floor(Date.now() / 1000)))) as Event;
      await publishEvent(event, relaysOf(entry));
      rostersRef.current.set(entry.coordinate, next);
      // Open live sessions re-read who may write now instead of within a minute (see useSheetCollab).
      window.dispatchEvent(new CustomEvent(ROSTER_CHANGED_EVENT, { detail: { coordinate: entry.coordinate } }));
    },
    [pubkey, relaysOf, rosterFor, signer],
  );

  const setLinkEditing = useCallback(
    // Unlike Pages, turning "anyone with the link can edit" on keeps the list of editors.
    (entry: LibraryEntry, open: boolean) => publishRoster(entry, (roster) => ({ ...roster, mode: open ? "open" : "restricted" })),
    [publishRoster],
  );

  const shareSheet = useCallback(
    async (entry: LibraryEntry, collaborator: Collaborator, role: "viewer" | "editor") => {
      if (!signer || !pubkey) throw new Error("Please sign in first.");
      if (entry.role !== "owner") throw new Error("Only the owner can manage access.");
      const roster = entry.access === "roster";
      const recipientLookup = fetchUserRelays(relays, collaborator.pubkey).catch(() => [] as string[]);
      // A multi-writer sheet: the roster decides who writes (adding an editor makes the sheet restricted, as in Pages).
      if (roster) {
        await publishRoster(entry, (current) => ({
          ...current,
          mode: role === "editor" ? "restricted" : current.mode,
          members: upsertMember(current.members, collaborator.pubkey, role),
        }));
      }
      const now = Date.now();
      const recipientRelays = await recipientLookup;
      const grantRelays = mergeRelays(relays, entry.relayHints ?? [], recipientRelays);
      const payload: SheetGrantPayload = {
        version: 1,
        sheetId: entry.id,
        coordinate: entry.coordinate,
        editPubkey: entry.editPubkey,
        viewKey: entry.viewKey,
        editKey: !roster && role === "editor" ? entry.editKey : undefined,
        title: entry.title,
        role,
        ...(roster ? { access: "roster" as const } : {}),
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
          ["a", entry.coordinate],
          ["t", "sheet-grant"],
          ["client", CLIENT_TAG],
          ["encrypted", "nip44"],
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
    [persistEntry, publishRoster, pubkey, relays, replaceEntries, signer],
  );

  const revokeAccess = useCallback(
    async (entry: LibraryEntry, targetPubkey: string) => {
      if (!signer || !pubkey) throw new Error("Please sign in first.");
      if (entry.role !== "owner") throw new Error("Only the owner can manage access.");
      // A multi-writer sheet: taken off the roster, their copies stop counting and live edits are refused.
      if (entry.access === "roster") {
        // Readers ignore every copy of a removed writer. If theirs is the newest, the owner keeps that work by publishing
        // the same version as the owner's own copy first (it points at the same files), so nothing they did is lost.
        const { tip } = await resolveCopies(entry);
        if (tip && tip.pubkey === targetPubkey) {
          try {
            const root: unknown = JSON.parse(decryptWithSecret(tip.content, entry.viewKey));
            if (isSheetRootV2(root)) {
              const createdAt = Math.max(Math.floor(Date.now() / 1000), tip.created_at + 1);
              const kept = (await signer.signEvent(sheetCopyTemplate({ sheetId: entry.id, viewKey: entry.viewKey, createdAt, room: collabRoom(entry.viewKey) }, root))) as Event;
              await publishEvent(kept, relaysOf(entry));
            }
          } catch {
            // Their work could not be kept; removing them still goes ahead.
          }
        }
        await publishRoster(entry, (current) => ({ ...current, members: removeMember(current.members, targetPubkey) }));
      }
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
        ...(entry.access === "roster" ? { access: "roster" as const } : {}),
      };
      const content = await signer.nip44Encrypt(targetPubkey, JSON.stringify(payload));
      const signed = await signer.signEvent({
        kind: KIND_SHEET_GRANT,
        created_at: createdAt,
        tags: [
          ["d", dTag],
          ["p", targetPubkey],
          ["a", entry.coordinate],
          ["t", "sheet-grant"],
          ["revoked", "1"],
          ["client", CLIENT_TAG],
          ["encrypted", "nip44"],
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
    [persistEntry, publishRoster, pubkey, relays, relaysOf, replaceEntries, resolveCopies, signer],
  );

  const subscribeToEntry = useCallback(
    (entry: LibraryEntry, onEvent: (event: Event) => void) => {
      if (entry.access !== "roster") return subscribeSheet(relaysOf(entry), entry.editPubkey, entry.id, onEvent);
      // A multi-writer sheet: new copies by anyone the roster allows (by author, or by room in open mode).
      let stopped = false;
      let handle: { unobserve: () => void } | null = null;
      void rosterFor(entry).then((roster) => {
        if (stopped) return;
        const owner = ownerOf(entry);
        handle = dataLayer.observe(
          [copiesFilter(owner, entry.id, roster, entry.viewKey)],
          {
            onEvent: (raw) => {
              const event = raw as Event;
              if (readableCopies([event], entry.id, entry.viewKey).length === 0) return;
              if (!isAllowedCopy(event, owner, rostersRef.current.get(entry.coordinate) ?? roster)) return;
              onEvent(event);
            },
          },
          { relays: relaysOf(entry) },
        );
      });
      return () => {
        stopped = true;
        handle?.unobserve();
      };
    },
    [relaysOf, rosterFor],
  );

  const buildShareLink = useCallback(
    (entry: LibraryEntry, mode: "view" | "edit") => {
      const naddr = nip19.naddrEncode({
        kind: KIND_SHEET,
        pubkey: ownerOf(entry),
        identifier: entry.id,
        relays: entry.relayHints?.slice(0, 3) ?? relays.slice(0, 3),
      });
      // A multi-writer sheet's link carries only the view key: the roster says who may edit (as in Pages).
      const keys: Record<string, string> = { viewKey: entry.viewKey };
      if (mode === "edit" && entry.editKey && entry.access !== "roster") keys.editKey = entry.editKey;
      return `${window.location.origin}/s/${naddr}${SHARE_HASH_PREFIX}${encodeNKeys(keys)}`;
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
      fetchRemoteDocument,
      saveDocument,
      updateTitle,
      deleteSheet,
      shareSheet,
      revokeAccess,
      subscribeToEntry,
      buildShareLink,
      blossomServers,
      refreshBlossomServers: fetchServers,
      saveBlossomServers,
      uploadPrefs,
      saveUploadPrefs,
      rosterFor,
      setLinkEditing,
    }),
    [
      rosterFor,
      setLinkEditing,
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
      fetchRemoteDocument,
      saveDocument,
      updateTitle,
      deleteSheet,
      shareSheet,
      revokeAccess,
      subscribeToEntry,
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
