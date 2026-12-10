import { useCallback, useEffect, useRef, useState } from "react";
import * as Y from "yjs";
import type { BigSheetStore, CellAddress } from "../v2/bigSheet";
import type { LibraryEntry } from "../types";
import { mergeRelays } from "../utils";
import { CollabProvider, type WritePolicy } from "./provider";
import { authorSet, isOpen, ROSTER_CHANGED_EVENT, type SheetRoster } from "../sharing";
import { SheetBinding } from "./sheetBinding";
import { getOrCreateSession, type AttestSigner } from "./sessionKeys";

/** How long someone stays listed after their presence timed out (a background tab still being there). */
const PEER_GRACE_MS = 2 * 60_000;

/** Someone else in the sheet right now. */
export interface Peer {
  clientId: number;
  sessionPubkey: string;
  /** Their account, when they attested it. */
  pubkey: string | null;
  /** Can they edit (attested by the sheet's edit key)? Viewers are not shown. */
  tabId: string | null;
  selection: { r1: number; c1: number; r2: number; c2: number } | null;
}

interface PresenceState {
  user?: { sessionPubkey?: string };
  tab?: string;
  sel?: { r1: number; c1: number; r2: number; c2: number };
}

/**
 * Live collaboration for an open sheet (the Formstr Pages design): everyone with the view key joins a room derived
 * from it; people with the edit key can change cells, everyone sees changes as they happen.
 */
export function useSheetCollab(options: {
  entry: LibraryEntry;
  store: BigSheetStore;
  ready: boolean;
  /** May this person write? A viewer's edits never enter the shared document. */
  canWrite: boolean;
  relays: string[];
  signer: AttestSigner | null;
  /** Multi-writer sheets: the owner's roster, read fresh (decides who may write live). */
  rosterFor: (entry: LibraryEntry, fresh?: boolean) => Promise<SheetRoster | null>;
  onRemoteCells: (cells: CellAddress[]) => void;
  onReloadNeeded: () => void;
  onLocalStructure: () => void;
}) {
  const { entry, store, ready, relays } = options;
  const [peers, setPeers] = useState<Peer[]>([]);
  const providerRef = useRef<CollabProvider | null>(null);
  const bindingRef = useRef<SheetBinding | null>(null);
  const callbacks = useRef(options);
  callbacks.current = options;
  const relayKey = mergeRelays(entry.relayHints ?? [], relays).join(",");
  const enabled = !!entry.viewKey && /^[0-9a-f]{64}$/i.test(entry.viewKey);

  useEffect(() => {
    if (!enabled) return;
    const ydoc = new Y.Doc();
    const binding = new SheetBinding(ydoc);
    binding.onRemoteCells = (cells) => callbacks.current.onRemoteCells(cells);
    binding.onReloadNeeded = () => callbacks.current.onReloadNeeded();
    binding.onLocalStructure = () => callbacks.current.onLocalStructure();
    binding.writable = callbacks.current.canWrite;
    // The owner changed the roster: everyone re-reads it now, and the page re-checks this person's own access.
    binding.onRosterChanged = () => {
      provider.refreshPolicyNow();
      window.dispatchEvent(new CustomEvent(ROSTER_CHANGED_EVENT, { detail: { coordinate: entry.coordinate, fromSession: true } }));
    };
    const onRosterChanged = (event: Event) => {
      const detail = (event as CustomEvent<{ coordinate?: string; fromSession?: boolean }>).detail;
      if (detail?.coordinate !== entry.coordinate || detail.fromSession) return;
      provider.refreshPolicyNow();
      binding.rosterChanged();
    };
    window.addEventListener(ROSTER_CHANGED_EVENT, onRosterChanged);
    const session = getOrCreateSession(entry.coordinate, entry.viewKey, entry.editKey);
    const owner = entry.coordinate.split(":")[1] ?? entry.editPubkey;
    // As in Pages: a multi-writer sheet's roster says who may write; an older sheet's only author is its edit key.
    const loadWritePolicy = async (): Promise<WritePolicy> => {
      if (entry.access !== "roster") return { open: false, authors: new Set([entry.editPubkey]) };
      const roster = await callbacks.current.rosterFor(entry, true);
      return { open: isOpen(roster), authors: new Set(authorSet(owner, roster)) };
    };
    const provider = new CollabProvider({
      ydoc,
      viewKey: entry.viewKey,
      loadWritePolicy,
      relays: relayKey.split(","),
      session,
      signer: callbacks.current.signer,
    });
    // Who was last seen, and when. A background tab's timers are slowed to about once a minute, so its presence can
    // time out (30 s) while the person is still there: they stay listed for PEER_GRACE_MS unless they really left.
    const known = new Map<number, { state: PresenceState; seenAt: number }>();
    const update = () => {
      const now = Date.now();
      provider.awareness.getStates().forEach((raw, clientId) => {
        if (clientId !== ydoc.clientID) known.set(clientId, { state: raw as PresenceState, seenAt: now });
      });
      const list: Peer[] = [];
      for (const [clientId, { state, seenAt }] of known) {
        const live = provider.awareness.getStates().has(clientId);
        if (!live && now - seenAt > PEER_GRACE_MS) {
          known.delete(clientId);
          continue;
        }
        const sessionPubkey = state.user?.sessionPubkey;
        if (!sessionPubkey) continue;
        // A reloaded tab keeps its session key but gets a new client id: show it once (the newest).
        const twin = list.findIndex((peer) => peer.sessionPubkey === sessionPubkey);
        if (twin >= 0) {
          if (!live) continue;
          list.splice(twin, 1);
        }
        list.push({
          clientId,
          sessionPubkey,
          pubkey: provider.identities.get(sessionPubkey) ?? null,
          tabId: state.tab ?? null,
          selection: state.sel ?? null,
        });
      }
      setPeers(list);
    };
    const onPresence = ({ removed }: { removed: number[] }, origin: unknown) => {
      // Removed by a timeout here: keep them for the grace period. Removed by their own message: they left.
      if (origin !== "timeout") for (const id of removed) known.delete(id);
      update();
    };
    provider.awareness.on("update", onPresence);
    provider.onIdentity = update;
    const sweep = window.setInterval(update, 20_000);
    provider.connect();
    if (import.meta.env.DEV) (window as unknown as Record<string, unknown>).__sheetsCollab = { provider, binding, ydoc };
    providerRef.current = provider;
    bindingRef.current = binding;
    return () => {
      provider.awareness.off("update", onPresence);
      window.clearInterval(sweep);
      window.removeEventListener(ROSTER_CHANGED_EVENT, onRosterChanged);
      provider.destroy();
      binding.destroy();
      ydoc.destroy();
      providerRef.current = null;
      bindingRef.current = null;
      setPeers([]);
    };
    // A new session for another sheet or other keys only.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [enabled, entry.coordinate, entry.viewKey, entry.editKey, entry.editPubkey, entry.access, relayKey]);

  // Each store (the sheet reopened) gets what the session already holds.
  useEffect(() => {
    const binding = bindingRef.current;
    if (!binding || !ready) return;
    let stopped = false;
    void binding.attach(store).then((changed) => {
      if (!stopped && changed.length > 0) callbacks.current.onRemoteCells(changed);
    });
    return () => {
      stopped = true;
      binding.detach();
    };
  }, [store, ready, enabled, entry.coordinate, entry.viewKey, relayKey]);

  useEffect(() => {
    if (bindingRef.current) bindingRef.current.writable = options.canWrite;
  }, [options.canWrite]);

  /** Tells the others which tab and cells this person has selected. */
  const setPresence = useCallback((tabId: string | null, selection: Peer["selection"]) => {
    const provider = providerRef.current;
    if (!provider) return;
    provider.awareness.setLocalStateField("tab", tabId ?? undefined);
    provider.awareness.setLocalStateField("sel", selection ?? undefined);
  }, []);

  /** A structural change made here is saved: the others reload. */
  const structureSaved = useCallback(() => bindingRef.current?.structureSaved(), []);

  return { enabled, peers, setPresence, structureSaved };
}
