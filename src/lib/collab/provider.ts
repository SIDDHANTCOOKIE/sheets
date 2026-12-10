// Ported from Formstr Pages (formstr-hq/nostr-docs, src/collab/NostrYjsProvider.ts). Same design: relays are
// pub/sub for view-key-encrypted Yjs sync messages and awareness updates, signed by per-tab session keys.
// Who may write comes from a write policy, as in Pages: the roster's open mode, or its authors (the owner and the listed
// editors); an older sheet's author is its edit key.
import type * as Y from "yjs";
import { Awareness, applyAwarenessUpdate, encodeAwarenessUpdate, removeAwarenessStates } from "y-protocols/awareness";
import { messageYjsSyncStep1, readSyncMessage, writeSyncStep1, writeUpdate } from "y-protocols/sync";
import * as encoding from "lib0/encoding";
import * as decoding from "lib0/decoding";
import { finalizeEvent, nip44, verifyEvent, type Event } from "nostr-tools";
import { dataLayer } from "@formstr/local-relay";
import { publishEvent } from "../nostr";
import { attestIfPossible, collabRoom, verifyAttestation, viewKeyConversationKey, type AttestSigner, type Session } from "./sessionKeys";

/** Ephemeral (never stored by relays): Yjs sync messages and presence for a sheet. */
export const KIND_SHEET_CRDT_OP = 22460;
export const KIND_SHEET_PRESENCE = 24460;

const REMOTE_ORIGIN = Symbol("sheets-collab-remote");
const SYNC_STEP_INTERVAL_MS = 60_000;
const PRESENCE_HEARTBEAT_MS = 15_000;
const PRESENCE_THROTTLE_MS = 200;
/** Minimum gap between policy reloads asked for by an unknown writer. */
const POLICY_RECHECK_MS = 5_000;

/** Who may change the sheet live: anyone with the view key (open), else a session attested by one of `authors`. */
export interface WritePolicy {
  open: boolean;
  authors: Set<string>;
}

function toBase64(bytes: Uint8Array): string {
  let text = "";
  for (let i = 0; i < bytes.length; i += 0x8000) text += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(text);
}

function fromBase64(text: string): Uint8Array {
  const raw = atob(text);
  const bytes = new Uint8Array(raw.length);
  for (let i = 0; i < raw.length; i++) bytes[i] = raw.charCodeAt(i);
  return bytes;
}

export interface CollabProviderOptions {
  ydoc: Y.Doc;
  viewKey: string;
  /** Loads who may write; re-run every minute so roster changes (an editor removed) apply. */
  loadWritePolicy: () => Promise<WritePolicy>;
  relays: string[];
  session: Session;
  /** The person's own signer, used once for the "who am I" attestation (optional). */
  signer: AttestSigner | null;
}

export class CollabProvider {
  readonly awareness: Awareness;
  readonly sessionPubkey: string;
  /** Session key -> the real pubkey it attested, for showing names. */
  readonly identities = new Map<string, string>();
  lastSyncRequestAt: number | null = null;
  onIdentity?: () => void;

  private readonly room: string;
  private readonly ydoc: Y.Doc;
  private readonly relays: string[];
  private readonly session: Session;
  private readonly signer: AttestSigner | null;
  private readonly loadWritePolicy: () => Promise<WritePolicy>;
  /** Until the first policy loads, nobody else may write. */
  private writePolicy: Promise<WritePolicy> = Promise.resolve({ open: false, authors: new Set() });
  private lastPolicyRecheck = 0;
  private readonly conversationKey: Uint8Array;
  private readonly clientOwners = new Map<number, string>();
  private unobserve: (() => void) | null = null;
  private syncInterval: ReturnType<typeof setInterval> | null = null;
  private heartbeatInterval: ReturnType<typeof setInterval> | null = null;
  private presenceThrottle: ReturnType<typeof setTimeout> | null = null;
  private pendingPresence = new Set<number>();
  private destroyed = false;

  private readonly onDocUpdate = (update: Uint8Array, origin: unknown) => {
    if (origin === REMOTE_ORIGIN) return;
    const encoder = encoding.createEncoder();
    writeUpdate(encoder, update);
    this.publish(KIND_SHEET_CRDT_OP, encoding.toUint8Array(encoder));
  };

  private readonly onOnline = () => this.sendSyncStep1();

  private readonly onAwarenessChange = ({ removed }: { removed: number[] }) => {
    for (const id of removed) if (id !== this.ydoc.clientID) this.clientOwners.delete(id);
  };

  private readonly onAwarenessUpdate = (change: { added: number[]; updated: number[]; removed: number[] }, origin: unknown) => {
    if (origin === REMOTE_ORIGIN) return;
    for (const id of [...change.added, ...change.updated, ...change.removed]) this.pendingPresence.add(id);
    if (this.presenceThrottle) return;
    this.presenceThrottle = setTimeout(() => {
      this.presenceThrottle = null;
      const clients = [...this.pendingPresence];
      this.pendingPresence.clear();
      if (clients.length > 0) this.publish(KIND_SHEET_PRESENCE, encodeAwarenessUpdate(this.awareness, clients));
    }, PRESENCE_THROTTLE_MS);
  };

  constructor(options: CollabProviderOptions) {
    this.room = collabRoom(options.viewKey);
    this.ydoc = options.ydoc;
    this.relays = options.relays;
    this.session = options.session;
    this.signer = options.signer;
    this.loadWritePolicy = options.loadWritePolicy;
    this.conversationKey = viewKeyConversationKey(options.viewKey);
    this.sessionPubkey = options.session.sessionPubkey;
    this.awareness = new Awareness(this.ydoc);
    this.awareness.setLocalStateField("user", { sessionPubkey: this.sessionPubkey });
    this.clientOwners.set(this.ydoc.clientID, this.sessionPubkey);
    if (this.session.realPubkey) this.identities.set(this.sessionPubkey, this.session.realPubkey);
  }

  connect(): void {
    this.ydoc.on("update", this.onDocUpdate);
    this.awareness.on("update", this.onAwarenessUpdate);
    this.awareness.on("change", this.onAwarenessChange);
    const handle = dataLayer.observe(
      [{ kinds: [KIND_SHEET_CRDT_OP, KIND_SHEET_PRESENCE], "#a": [this.room] }],
      { onEvent: (event) => void this.handleIncoming(event as Event) },
      { relays: this.relays },
    );
    this.unobserve = () => handle.unobserve();
    this.refreshWritePolicy();
    void attestIfPossible(this.session, this.signer).then(() => {
      if (this.session.realPubkey) {
        this.identities.set(this.sessionPubkey, this.session.realPubkey);
        this.onIdentity?.();
      }
    });
    this.sendSyncStep1();
    this.syncInterval = setInterval(() => {
      this.refreshWritePolicy();
      this.sendSyncStep1();
    }, SYNC_STEP_INTERVAL_MS);
    window.addEventListener("online", this.onOnline);
    this.heartbeatInterval = setInterval(
      () => this.publish(KIND_SHEET_PRESENCE, encodeAwarenessUpdate(this.awareness, [this.ydoc.clientID])),
      PRESENCE_HEARTBEAT_MS,
    );
  }

  private refreshWritePolicy(): Promise<WritePolicy> {
    const previous = this.writePolicy;
    // A failed reload (relays unreachable) keeps the previous policy.
    this.writePolicy = this.loadWritePolicy().catch(() => previous);
    return this.writePolicy;
  }

  /** The roster changed: re-read who may write now (not at the next minute). */
  refreshPolicyNow(): void {
    this.refreshWritePolicy();
  }

  /** An attested writer we don't know may have just been added: reload (rate limited) and, if allowed, ask again. */
  private recheckPolicyFor(pubkeys: string[]): void {
    const now = Date.now();
    if (now - this.lastPolicyRecheck < POLICY_RECHECK_MS) return;
    this.lastPolicyRecheck = now;
    void this.refreshWritePolicy().then((policy) => {
      if (!this.destroyed && (policy.open || pubkeys.some((key) => policy.authors.has(key)))) this.sendSyncStep1();
    });
  }

  /** Asks the others for what this tab is missing (also answered by them with their state). */
  sendSyncStep1(): void {
    const encoder = encoding.createEncoder();
    writeSyncStep1(encoder, this.ydoc);
    this.publish(KIND_SHEET_CRDT_OP, encoding.toUint8Array(encoder));
    this.lastSyncRequestAt = Date.now();
  }

  private applyPresence(bytes: Uint8Array, sender: string): void {
    const decoder = decoding.createDecoder(bytes);
    const count = decoding.readVarUint(decoder);
    const clients: number[] = [];
    for (let i = 0; i < count; i++) {
      const id = decoding.readVarUint(decoder);
      decoding.readVarUint(decoder);
      const state = JSON.parse(decoding.readVarString(decoder)) as { user?: { sessionPubkey?: unknown } } | null;
      const owner = this.clientOwners.get(id);
      if (owner !== undefined && owner !== sender) return;
      if (state !== null && state.user?.sessionPubkey !== sender) return;
      clients.push(id);
    }
    for (const id of clients) this.clientOwners.set(id, sender);
    applyAwarenessUpdate(this.awareness, bytes, REMOTE_ORIGIN);
  }

  private async handleIncoming(event: Event): Promise<void> {
    if (this.destroyed || event.pubkey === this.sessionPubkey) return;
    if (!verifyEvent(event)) return;
    let bytes: Uint8Array;
    let realPubkey: string | null = null;
    let editPubkey: string | null = null;
    try {
      const parsed = JSON.parse(nip44.decrypt(event.content, this.conversationKey)) as { a?: Event; e?: Event; m?: unknown };
      if (typeof parsed.m !== "string") return;
      if (parsed.a) realPubkey = verifyAttestation(parsed.a, this.room, event.pubkey);
      if (parsed.e) editPubkey = verifyAttestation(parsed.e, this.room, event.pubkey);
      bytes = fromBase64(parsed.m);
    } catch {
      return;
    }
    if (realPubkey && this.identities.get(event.pubkey) !== realPubkey) {
      this.identities.set(event.pubkey, realPubkey);
      this.onIdentity?.();
    }
    // Decrypting only proves the sender can read the sheet. Changing it (or showing up as a collaborator) needs the
    // write policy: open mode, or an attestation by the owner, a listed editor, or (older sheets) the edit key.
    const policy = await this.writePolicy;
    if (this.destroyed) return;
    const canWrite = policy.open || (!!realPubkey && policy.authors.has(realPubkey)) || (!!editPubkey && policy.authors.has(editPubkey));
    if (!canWrite && (realPubkey || editPubkey)) this.recheckPolicyFor([realPubkey, editPubkey].filter((key): key is string => !!key));
    if (event.kind === KIND_SHEET_PRESENCE) {
      if (!canWrite) return;
      try {
        this.applyPresence(bytes, event.pubkey);
      } catch {
        // malformed presence
      }
      return;
    }
    try {
      const type = decoding.readVarUint(decoding.createDecoder(bytes));
      if (type !== messageYjsSyncStep1 && !canWrite) return;
      const reply = encoding.createEncoder();
      readSyncMessage(decoding.createDecoder(bytes), reply, this.ydoc, REMOTE_ORIGIN, () => {});
      if (encoding.hasContent(reply)) this.publish(KIND_SHEET_CRDT_OP, encoding.toUint8Array(reply));
    } catch {
      // malformed message
    }
  }

  private publish(kind: number, bytes: Uint8Array): void {
    if (this.destroyed && kind !== KIND_SHEET_PRESENCE) return;
    const payload = JSON.stringify({
      a: this.session.attestation,
      ...(this.session.editAttestation ? { e: this.session.editAttestation } : {}),
      m: toBase64(bytes),
    });
    const event = finalizeEvent(
      { kind, tags: [["a", this.room]], content: nip44.encrypt(payload, this.conversationKey), created_at: Math.floor(Date.now() / 1000) },
      this.session.sessionSecretKey,
    );
    // Losing an ephemeral message is fine: the periodic sync round-trip catches up.
    publishEvent(event, this.relays).catch(() => {});
  }

  destroy(): void {
    if (this.destroyed) return;
    if (this.syncInterval) clearInterval(this.syncInterval);
    if (this.heartbeatInterval) clearInterval(this.heartbeatInterval);
    if (this.presenceThrottle) clearTimeout(this.presenceThrottle);
    this.ydoc.off("update", this.onDocUpdate);
    this.awareness.off("update", this.onAwarenessUpdate);
    this.awareness.off("change", this.onAwarenessChange);
    window.removeEventListener("online", this.onOnline);
    removeAwarenessStates(this.awareness, [this.ydoc.clientID], "tab closed");
    this.publish(KIND_SHEET_PRESENCE, encodeAwarenessUpdate(this.awareness, [this.ydoc.clientID]));
    this.destroyed = true;
    this.awareness.destroy();
    this.unobserve?.();
    this.unobserve = null;
  }
}
