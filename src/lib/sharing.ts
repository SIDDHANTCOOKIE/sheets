// Multi-writer sharing, as Formstr Pages does it (formstr-hq/nostr-docs, src/nostr/sharedDoc.ts and shareV2.ts).
//
// - Reading needs the view key (it is in the link). Nothing else grants reading.
// - Every writer saves their own copy of the sheet: a kind 33460 event at `33460:<writer>:<d>`, signed with their
//   own key, encrypted with the view key and tagged ["a", room]. No key is shared for writing.
// - The owner publishes a roster saying who may write: "restricted" (the owner plus editors listed by pubkey) or
//   "open" (anyone holding the view key).
// - A reader fetches the roster, then the latest copy of every allowed writer, keeps the ones that decrypt and shows
//   the newest (`selectTip`).
// The one difference from Pages: the roster has its own kind (33463) instead of sharing a slot with the owner's
// private metadata, where the two overwrite each other.

import type { Event, EventTemplate, Filter } from "nostr-tools";
import { KIND_SHEET, KIND_SHEET_ROSTER } from "./constants";
import { decryptWithSecret, encryptWithSecret } from "./crypto";
import { collabRoom } from "./collab/sessionKeys";

export type RosterMode = "restricted" | "open";
export type RosterRole = "editor" | "viewer";

export interface RosterMember {
  pubkey: string;
  role: RosterRole;
}

export interface SheetRoster {
  v: 2;
  mode: RosterMode;
  title?: string;
  members: RosterMember[];
}

/** Fired on window (detail: { coordinate }) when this person changed a sheet's roster, or a live session learned of a change. */
export const ROSTER_CHANGED_EVENT = "formstr-sheets:roster-changed";

/** Future timestamps count as at most this far ahead when picking the newest copy (as in Pages). */
export const MAX_CLOCK_SKEW_SEC = 300;

const HEX = /^[0-9a-f]{64}$/i;

/** The address every copy belongs to: the owner's `33460:<owner>:<d>`. */
export function rootAddress(owner: string, d: string): string {
  return `${KIND_SHEET}:${owner}:${d}`;
}

/** The roster's `d` tag: the root address. */
export function rosterD(owner: string, d: string): string {
  return rootAddress(owner, d);
}

export function encodeRoster(roster: SheetRoster, viewKey: string): string {
  return encryptWithSecret(JSON.stringify(roster), viewKey);
}

/** Reads a roster event; null when it does not decrypt or is not a roster. Malformed members are dropped. */
export function decodeRoster(event: Pick<Event, "content">, viewKey: string): SheetRoster | null {
  try {
    const parsed = JSON.parse(decryptWithSecret(event.content, viewKey)) as Partial<SheetRoster> & { members?: unknown };
    if (!parsed || typeof parsed !== "object") return null;
    const members = Array.isArray(parsed.members) ? parsed.members : [];
    const valid = members
      .filter(
        (member): member is RosterMember =>
          !!member &&
          typeof (member as RosterMember).pubkey === "string" &&
          HEX.test((member as RosterMember).pubkey) &&
          ((member as RosterMember).role === "editor" || (member as RosterMember).role === "viewer"),
      )
      .map((member) => ({ pubkey: member.pubkey.toLowerCase(), role: member.role }));
    return {
      v: 2,
      mode: parsed.mode === "open" ? "open" : "restricted",
      ...(typeof parsed.title === "string" ? { title: parsed.title } : {}),
      members: valid,
    };
  } catch {
    return null;
  }
}

/** The roster event, signed by the owner. */
export function rosterTemplate(owner: string, d: string, roster: SheetRoster, viewKey: string, createdAt: number): EventTemplate {
  return {
    kind: KIND_SHEET_ROSTER,
    created_at: createdAt,
    tags: [["d", rosterD(owner, d)]],
    content: encodeRoster(roster, viewKey),
  };
}

/** Who may write in "restricted" mode: the owner and every editor. (In "open" mode anyone with the view key.) */
export function authorSet(owner: string, roster: SheetRoster | null): string[] {
  const authors = new Set([owner]);
  for (const member of roster?.members ?? []) if (member.role === "editor") authors.add(member.pubkey);
  return [...authors];
}

export function isOpen(roster: SheetRoster | null): boolean {
  return roster?.mode === "open";
}

/** Can this person save their own copy? The owner always; else open mode, or being a listed editor. */
export function canWrite(owner: string, roster: SheetRoster | null, me: string | null | undefined): boolean {
  if (!me) return false;
  if (me === owner) return true;
  return isOpen(roster) || authorSet(owner, roster).includes(me);
}

/** Adds or changes one member (Pages' upsertMember). */
export function upsertMember(members: RosterMember[], pubkey: string, role: RosterRole): RosterMember[] {
  const key = pubkey.toLowerCase();
  return [...members.filter((member) => member.pubkey !== key), { pubkey: key, role }];
}

export function removeMember(members: RosterMember[], pubkey: string): RosterMember[] {
  const key = pubkey.toLowerCase();
  return members.filter((member) => member.pubkey !== key);
}

/** The newest copy: newest created_at (future times clamped), ties broken by the lowest event id, so everyone agrees. */
export function selectTip<T extends Pick<Event, "id" | "created_at">>(events: T[], now = Date.now()): T | null {
  if (events.length === 0) return null;
  const max = Math.floor(now / 1000) + MAX_CLOCK_SKEW_SEC;
  const at = (event: T) => Math.min(event.created_at, max);
  return [...events].sort((a, b) => (at(a) !== at(b) ? at(b) - at(a) : a.id < b.id ? -1 : a.id > b.id ? 1 : 0))[0];
}

/** Where to look for the copies: by author in restricted mode, by room in open mode (unknown writers are allowed). */
export function copiesFilter(owner: string, d: string, roster: SheetRoster | null, viewKey: string): Filter {
  if (isOpen(roster)) return { kinds: [KIND_SHEET], "#a": [collabRoom(viewKey)] };
  return { kinds: [KIND_SHEET], authors: authorSet(owner, roster), "#d": [d] };
}

/** Only copies of this sheet that decrypt with the view key count (open mode must not let others inject junk). */
export function readableCopies(events: Event[], d: string, viewKey: string): Event[] {
  return events.filter((event) => {
    if (event.tags.find((tag) => tag[0] === "d")?.[1] !== d) return false;
    try {
      decryptWithSecret(event.content, viewKey);
      return true;
    } catch {
      return false;
    }
  });
}

/** Is this event a copy someone allowed to write may have made (used for live updates)? */
export function isAllowedCopy(event: Pick<Event, "pubkey">, owner: string, roster: SheetRoster | null): boolean {
  return isOpen(roster) || authorSet(owner, roster).includes(event.pubkey);
}
