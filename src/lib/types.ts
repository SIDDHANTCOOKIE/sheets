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
   * "roster": a multi-writer sheet (Formstr Pages model). `coordinate` is the owner's root address, every writer saves
   * their own copy signed with their own key, and the owner's roster says who may write. There is no edit key.
   * Absent: an older sheet, written by whoever holds its edit key.
   */
  access?: "roster";
  /** Multi-writer sheets: may this person save (owner, listed editor, or open mode)? Known once the roster is read. */
  canWrite?: boolean;
}

/** May this person change the sheet? An older sheet needs its edit key; a multi-writer sheet asks its roster. */
export function canEditEntry<T extends Pick<LibraryEntry, "editKey" | "access" | "canWrite">>(entry: T | null | undefined): entry is T {
  if (!entry) return false;
  return entry.access === "roster" ? !!entry.canWrite : !!entry.editKey;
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
  /** "roster": a multi-writer sheet; the role is informational and the owner's roster decides who may write. */
  access?: "roster";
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
  /** Multi-writer sheets: may this person save (from the roster)? Absent for older sheets (the edit key decides). */
  canWrite?: boolean;
}

export interface SheetTemplate {
  id: string;
  name: string;
  description: string;
  color: string;
  build: (title: string) => WorkbookDocument;
}

export type SaveState = "idle" | "unsaved" | "saving" | "saved" | "offline" | "readonly";
