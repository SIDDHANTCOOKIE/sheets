import type { Event } from "nostr-tools";
import type { WorkbookDocument } from "./workbook";

export interface UserRef {
  pubkey: string;
  npub: string;
  name?: string;
  picture?: string;
}

export type SheetRole = "owner" | "editor" | "viewer";

export type SheetDocument = WorkbookDocument;

export interface Collaborator {
  pubkey: string;
  npub: string;
  name?: string;
  picture?: string;
  role: "viewer" | "editor";
  grantedAt?: number;
}

export interface LibraryEntry {
  id: string;
  coordinate: string;
  editPubkey: string;
  viewKey: string;
  editKey?: string;
  title: string;
  role: SheetRole;
  ownerPubkey: string;
  ownerName?: string;
  ownerPicture?: string;
  createdAt: number;
  updatedAt: number;
  lastOpenedAt?: number;
  sharedWith: Collaborator[];
  template?: string;
  color?: string;
  relayHints?: string[];
  lastEventAt?: number;
  lastEventId?: string;
  source?: "owned" | "grant" | "link";
  /** Bytes the sheet takes in storage (encrypted root plus its Blossom blobs), as last seen. */
  storedBytes?: number;
  /**
   * Made on this device and never saved: nothing about it is on relays or storage servers yet. The first save
   * uploads it and publishes its library entry; deleting it before then leaves no trace anywhere.
   */
  draft?: boolean;
  /**
   * Desktop: a spreadsheet on disk, edited in place like in Excel. Saving writes the file; nothing goes to relays or
   * storage servers unless the user moves it to the cloud (which drops this and makes it an ordinary draft).
   * Always a draft as well, so the rest of the app keeps it on this device. size/modified: the file as last
   * read or written here, to notice it was changed outside the app.
   */
  file?: LocalFile;
  /**
   * A collaborative (multi-writer) sheet: everyone writes their own version, merged cell by cell
   * (docs/collaboration.md). Absent on sheets from before collaboration, which keep one shared edit key.
   */
  collab?: CollabKeys;
}

export interface LocalFile {
  path: string;
  format: "xlsx" | "csv" | "xls";
  size: number;
  modified: number;
  /**
   * Too big to hold in memory: its rows are kept in chunks on this computer (lib/storage/bigLocal.ts) and read as
   * the sheet scrolls, and Ctrl+S streams the file back out a part at a time.
   */
  big?: boolean;
  /**
   * Desktop: also kept on the user's storage servers. The file stays the one being edited; after it is opened and
   * after every save, the same sheet is uploaded as a cloud sheet, so it is backed up and opens on other devices.
   * See lib/storage/cloudSync.ts.
   */
  cloud?: boolean;
}

export interface CollabKeys {
  /** The current epoch; `viewKey` is its key. */
  epoch: number;
  /** View keys by epoch (older ones still open versions written before a key change). */
  viewKeys: Record<string, string>;
  /** Holds the edit link's write key: may write when the owner allows link writers. */
  linkWriteKey?: string;
  /** The sharing mode as last seen in the roster. */
  mode?: "invited" | "link";
}

export interface SheetIndexPayload {
  version: 1;
  entries: LibraryEntry[];
}

export interface SheetMetaPayload {
  version: 1;
  entry: LibraryEntry;
  deleted?: boolean;
}

export interface SheetGrantPayload {
  version: 1;
  sheetId: string;
  coordinate: string;
  editPubkey: string;
  viewKey: string;
  editKey?: string;
  title: string;
  role: "viewer" | "editor";
  ownerPubkey: string;
  ownerName?: string;
  grantedAt: number;
  revoked?: boolean;
  color?: string;
  relayHints?: string[];
}

export interface GrantRecord {
  event: Event;
  payload: SheetGrantPayload;
}

export interface Profile {
  pubkey: string;
  name?: string;
  displayName?: string;
  about?: string;
  picture?: string;
  nip05?: string;
  lud16?: string;
  updatedAt?: number;
}

export interface DocCache {
  doc: SheetDocument;
  savedAt: number;
  eventCreatedAt?: number;
  eventId?: string;
  pending?: boolean;
}

export interface LoadedDocument {
  doc: SheetDocument;
  event: Event | null;
  localOnly: boolean;
  pending: boolean;
  /** Collaborative sheets: the other writers' versions, to merge into `doc` once it is open. */
  versions?: import("./collab/merge").TheirVersion[];
  /**
   * Set when `doc` is this device's copy, opened without asking the relays: the version it was last saved or loaded
   * as. The caller checks the relays in the background (loadDocument) and swaps in anything newer.
   */
  cached?: { eventId?: string; eventCreatedAt?: number };
}

export interface SheetTemplate {
  id: string;
  name: string;
  description: string;
  color: string;
  build: (title: string) => WorkbookDocument;
}

export type SaveState = "idle" | "draft" | "unsaved" | "saving" | "saved" | "offline" | "readonly";
