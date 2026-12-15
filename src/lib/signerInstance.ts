import { createSigner, type AndroidSignerPlugin } from "@formstr/signer";
import { Capacitor } from "@capacitor/core";
import { NostrSignerPlugin } from "nostr-signer-capacitor-plugin";
import { APP_NAME } from "./constants";
import { publicOrigin } from "./platform";
import { kvGet, kvRemove, kvSet } from "./storage/kv";

const STORAGE_PREFIX = "formstr-sheets:signer:";

/** NIP-55 signer apps (Amber and the like) exist only in the Android app. */
export const nip55Available = Capacitor.getPlatform() === "android";

export const signerInstance = createSigner({
  appName: APP_NAME,
  appUrl: publicOrigin(),
  storageKeyPrefix: STORAGE_PREFIX,
  // Same keys as the signer's own localStorage adapter on the website; files (encrypted) in the desktop app.
  storage: {
    get: (key) => kvGet(STORAGE_PREFIX + key),
    set: (key, value) => void kvSet(STORAGE_PREFIX + key, value),
    remove: (key) => kvRemove(STORAGE_PREFIX + key),
  },
  // Only on Android: on the web the plugin's bridge injects a cross-origin element React 19 crashes on (as Calendar found).
  ...(nip55Available ? { androidSignerPlugin: NostrSignerPlugin as unknown as AndroidSignerPlugin } : {}),
});
