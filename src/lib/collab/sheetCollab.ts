// The app's side of collaboration: keys of a collaborative sheet, who may write it, how this person writes it
// (their author key and the attestation that vouches for it), and reading the roster and versions from relays.

import type { Event } from "nostr-tools";
import { KIND_SHEET } from "../constants";
import { fetchEventsMany } from "../nostr";
import type { LibraryEntry } from "../types";
import { kvGetJson, kvSetJson } from "../storage/kv";
import {
  KIND_ROSTER,
  attestAsPerson,
  attestWithLink,
  coordinateOf,
  currentRoster,
  latestAccepted,
  lockedOut,
  newAuthorKey,
  publicKeyOf,
  type PersonSigner,
  type Roster,
  type SheetKeys,
  type Version,
} from "./versions";

export function isCollab(entry: Pick<LibraryEntry, "collab">): boolean {
  return !!entry.collab;
}

export function sheetKeysOf(entry: Pick<LibraryEntry, "id" | "editPubkey" | "viewKey" | "collab">): SheetKeys {
  const viewKeys: Record<number, string> = {};
  for (const [epoch, key] of Object.entries(entry.collab?.viewKeys ?? {})) viewKeys[Number(epoch)] = key;
  viewKeys[entry.collab?.epoch ?? 1] = entry.viewKey;
  return { sheetId: entry.id, anchor: entry.editPubkey, viewKeys };
}

/** May this person change the sheet? The owner (and holders of a legacy shared edit key), editors, and edit-link holders. */
export function canWrite(entry: Pick<LibraryEntry, "editKey" | "collab" | "role">): boolean {
  if (entry.editKey) return true;
  if (!entry.collab) return false;
  return entry.role === "editor" || !!entry.collab.linkWriteKey;
}

// ---- my writer identity -------------------------------------------------------------------------------------------

interface StoredWriter {
  secret: string;
  attestation?: Event;
}

const WRITERS_KEY = "formstr-sheets:writers";

function loadWriters(): Record<string, StoredWriter> {
  return kvGetJson<Record<string, StoredWriter>>(WRITERS_KEY) ?? {};
}

function saveWriter(coordinate: string, writer: StoredWriter): void {
  // Storage full: a new author key is made next time (a second version of the same person; harmless).
  kvSetJson(WRITERS_KEY, { ...loadWriters(), [coordinate]: writer });
}

/** The secret of this device's author key for a sheet, made now if there is none yet (no attestation needed to sign uploads). */
export function storedWriterSecret(coordinate: string): string {
  const stored = loadWriters()[coordinate];
  if (stored) return stored.secret;
  const secret = newAuthorKey();
  saveWriter(coordinate, { secret });
  return secret;
}

/** The author key this device writes a sheet with (the owner writes with the anchor key itself). */
export function myAuthor(entry: Pick<LibraryEntry, "coordinate" | "editKey" | "editPubkey">): string | null {
  if (entry.editKey) return entry.editPubkey;
  const stored = loadWriters()[entry.coordinate];
  return stored ? publicKeyOf(stored.secret) : null;
}

/**
 * What signs this person's version and what vouches for it. Made once per sheet and device; the first time, a
 * person signs an attestation (one signer prompt). The owner signs with the anchor key and needs no attestation.
 */
export async function writerFor(
  entry: Pick<LibraryEntry, "coordinate" | "id" | "editKey" | "collab" | "source">,
  signer: PersonSigner | null,
): Promise<{ secret: string; attestation?: Event }> {
  if (entry.editKey) return { secret: entry.editKey };
  const stored = loadWriters()[entry.coordinate] ?? { secret: newAuthorKey() };
  const author = publicKeyOf(stored.secret);
  const valid = stored.attestation?.tags.some((tag) => tag[0] === "d" && tag[1] === `${entry.id}:${author}`);
  if (!valid) {
    // Someone who has the sheet from an edit link writes as the link even when signed in: the roster lets the link
    // write, not them by name, so a version they vouched for themselves would be turned away.
    if (entry.source === "link" && entry.collab?.linkWriteKey) stored.attestation = attestWithLink(entry.collab.linkWriteKey, entry.id, author);
    else if (signer) stored.attestation = await attestAsPerson(signer, entry.id, author);
    else if (entry.collab?.linkWriteKey) stored.attestation = attestWithLink(entry.collab.linkWriteKey, entry.id, author);
    else throw new Error("Sign in to edit this sheet.");
    saveWriter(entry.coordinate, stored);
  }
  return stored;
}

// ---- reading the roster and versions -------------------------------------------------------------------------------

export interface CollabState {
  roster: Roster | null;
  /** The newest accepted version of each writer. */
  versions: Version[];
  /** A newer roster exists that we cannot read: we were removed from the sheet. */
  lockedOut: boolean;
  /** When the newest roster was published (seconds; 0 for none): the next one must be later, or relays may keep this one. */
  rosterAt: number;
}

export async function fetchCollabState(relays: string[], entry: LibraryEntry, timeoutMs = 7000): Promise<CollabState> {
  const keys = sheetKeysOf(entry);
  const coordinate = coordinateOf(keys.anchor, keys.sheetId);
  // One subscription for everything: a sheet that was never shared has no roster, and a query of its own for that
  // would wait out its whole timeout.
  const events = await fetchEventsMany(
    relays,
    [
      { kinds: [KIND_ROSTER], authors: [keys.anchor], "#d": [keys.sheetId] },
      { kinds: [KIND_SHEET], "#a": [coordinate] },
      { kinds: [KIND_SHEET], authors: [keys.anchor], "#d": [keys.sheetId] },
    ],
    timeoutMs,
  );
  const rosters = events.filter((event) => event.kind === KIND_ROSTER);
  const versions = events.filter((event) => event.kind === KIND_SHEET);
  const roster = currentRoster(rosters, keys)?.roster ?? null;
  return { roster, versions: latestAccepted(versions, keys, roster), lockedOut: lockedOut(rosters, keys), rosterAt: Math.max(0, ...rosters.map((event) => event.created_at)) };
}
