// Ported from Formstr Pages (formstr-hq/nostr-docs, src/collab/sessionKeys.ts).
import { finalizeEvent, generateSecretKey, getPublicKey, nip44, verifyEvent, type Event, type EventTemplate } from "nostr-tools";
import { bytesToHex, hexToBytes } from "nostr-tools/utils";

/** Never published: carried inside the encrypted live-edit payloads. Same kind as Formstr Pages. */
export const KIND_SESSION_ATTESTATION = 34581;

/** How long a session key's attestation is valid before a fresh signer prompt. */
const SESSION_TTL_SEC = 12 * 60 * 60;
const SESSION_STORAGE_PREFIX = "formstr-sheets-collab-session:";

/** The room every live message is tagged with: derived from the view key, so only people who can read the sheet can find it. */
export function collabRoom(viewKey: string): string {
  return getPublicKey(hexToBytes(viewKey));
}

/** Live messages are encrypted to the room with the view key (a symmetric NIP-44 key). */
export function viewKeyConversationKey(viewKey: string): Uint8Array {
  const secret = hexToBytes(viewKey);
  return nip44.getConversationKey(secret, getPublicKey(secret));
}

/** Signs an attestation with the person's own account (one prompt per session for an extension). */
export type AttestSigner = { getPublicKey(): Promise<string>; signEvent(template: EventTemplate): Promise<Event> };

/**
 * A per-tab collaboration session. Every live message is signed by `sessionSecretKey` (no prompts).
 * `attestation` (signed by the person's own key) says who the session is; `editAttestation` (signed by the
 * sheet's edit key, locally) proves the session may edit. Both travel inside the encrypted payloads.
 */
export interface Session {
  sheet: string;
  room: string;
  sessionSecretKey: Uint8Array;
  sessionPubkey: string;
  realPubkey: string | null;
  expiresAt: number;
  attestation: Event | null;
  editAttestation: Event | null;
}

interface StoredSession {
  sessionSecretKey: string;
  sessionPubkey: string;
  realPubkey: string | null;
  expiresAt: number;
  attestation: Event | null;
  editAttestation?: Event | null;
}

function attestationTemplate(room: string, sessionPubkey: string, realPubkey: string, expiresAt: number): EventTemplate {
  return {
    kind: KIND_SESSION_ATTESTATION,
    tags: [["d", `${room}:${sessionPubkey}`]],
    content: JSON.stringify({ realPubkey, expiresAt }),
    created_at: Math.floor(Date.now() / 1000),
  };
}

const sessionCache = new Map<string, Session>();
const attestAttempts = new WeakMap<Session, Promise<void>>();

function load(sheet: string, room: string): Session | null {
  try {
    const raw = sessionStorage.getItem(SESSION_STORAGE_PREFIX + sheet);
    if (!raw) return null;
    const stored = JSON.parse(raw) as StoredSession;
    if (stored.expiresAt * 1000 <= Date.now()) return null;
    return {
      sheet,
      room,
      sessionSecretKey: hexToBytes(stored.sessionSecretKey),
      sessionPubkey: stored.sessionPubkey,
      realPubkey: stored.realPubkey,
      expiresAt: stored.expiresAt,
      attestation: stored.attestation ?? null,
      editAttestation: stored.editAttestation ?? null,
    };
  } catch {
    return null;
  }
}

function save(session: Session): void {
  try {
    const stored: StoredSession = {
      sessionSecretKey: bytesToHex(session.sessionSecretKey),
      sessionPubkey: session.sessionPubkey,
      realPubkey: session.realPubkey,
      expiresAt: session.expiresAt,
      attestation: session.attestation,
      editAttestation: session.editAttestation,
    };
    sessionStorage.setItem(SESSION_STORAGE_PREFIX + session.sheet, JSON.stringify(stored));
  } catch {
    // sessionStorage unavailable: the in-memory cache still covers this page.
  }
}

/** Adds the person's own attestation (who they are) once per session; a refusal is not asked again. */
export function attestIfPossible(session: Session, signer: AttestSigner | null): Promise<void> {
  if (session.attestation || !signer) return Promise.resolve();
  let attempt = attestAttempts.get(session);
  if (!attempt) {
    attempt = (async () => {
      try {
        const realPubkey = await signer.getPublicKey();
        session.attestation = await signer.signEvent(attestationTemplate(session.room, session.sessionPubkey, realPubkey, session.expiresAt));
        session.realPubkey = realPubkey;
        save(session);
      } catch {
        // Refused or unavailable: the session shows as "Someone".
      }
    })();
    attestAttempts.set(session, attempt);
  }
  return attempt;
}

/** This tab's session for a sheet, minted when needed. With the edit key the session is also attested by it (no prompt). */
export function getOrCreateSession(sheet: string, viewKey: string, editKey?: string): Session {
  const room = collabRoom(viewKey);
  const cached = sessionCache.get(sheet) ?? load(sheet, room);
  let session: Session;
  if (cached && cached.expiresAt * 1000 > Date.now() && cached.room === room) {
    session = cached;
  } else {
    const sessionSecretKey = generateSecretKey();
    session = {
      sheet,
      room,
      sessionSecretKey,
      sessionPubkey: getPublicKey(sessionSecretKey),
      realPubkey: null,
      expiresAt: Math.floor(Date.now() / 1000) + SESSION_TTL_SEC,
      attestation: null,
      editAttestation: null,
    };
  }
  if (editKey && !session.editAttestation) {
    const editSecret = hexToBytes(editKey);
    session.editAttestation = finalizeEvent(attestationTemplate(room, session.sessionPubkey, getPublicKey(editSecret), session.expiresAt), editSecret);
  }
  sessionCache.set(sheet, session);
  save(session);
  return session;
}

/**
 * The pubkey an embedded attestation vouches for, or null. It must be for exactly this room and for the session
 * key that signed the message carrying it, so a token copied from someone else's traffic can't be reused.
 */
export function verifyAttestation(token: unknown, room: string, sessionPubkey: string): string | null {
  try {
    const event = token as Event;
    if (!event || event.kind !== KIND_SESSION_ATTESTATION || !verifyEvent(event)) return null;
    if (event.tags.find((tag) => tag[0] === "d")?.[1] !== `${room}:${sessionPubkey}`) return null;
    const parsed = JSON.parse(event.content) as { realPubkey?: unknown; expiresAt?: unknown };
    if (typeof parsed.realPubkey !== "string" || typeof parsed.expiresAt !== "number") return null;
    if (parsed.realPubkey !== event.pubkey) return null;
    if (parsed.expiresAt * 1000 <= Date.now()) return null;
    return parsed.realPubkey;
  } catch {
    return null;
  }
}
