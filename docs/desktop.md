# Desktop app (Tauri)

The desktop app is the same Vite build as the website in a native window (Tauri 2: WebView2 on Windows,
WKWebView on macOS, WebKitGTK on Linux). What differs is in `src-tauri/` (Rust) and `src/lib/storage/` and
`src/lib/platform.ts` (the page).

## Where it keeps things

Nothing goes to the web view's IndexedDB or localStorage. Everything this device stores is a file in the app's
data folder:

| OS      | Folder |
|---------|--------|
| Windows | `%APPDATA%\app.formstr.sheets\` |
| macOS   | `~/Library/Application Support/app.formstr.sheets/` |
| Linux   | `~/.local/share/app.formstr.sheets/` |

| File | Holds | Web build equivalent |
|------|-------|----------------------|
| `kv.json` | preferences and caches (theme, profiles, hidden sheets, upload servers, sizes, files waiting to be deleted) | localStorage |
| `secrets.bin` | accounts (encrypted nsec, NIP-46 client key), the library with each sheet's keys, writer keys, invitations; encrypted with XChaCha20-Poly1305 | localStorage |
| `docs/<sha256>.json` | this device's copy of each sheet (drafts never saved, unsaved edits); no size limit | localStorage (big sheets skipped) |
| `relay.db` | the local relay's cache: Nostr events and the outbox of unsent publishes (SQLite) | IndexedDB |
| `blobs/<sheet id>/<sha256>` | the rows of big files edited in place, in encrypted chunks (see Big files below) | — (cloud sheets keep these on Blossom servers) |
| `storage.key` | only when there is no OS keychain (see below) | — |

The key for `secrets.bin` is in the OS keychain: Windows Credential Manager, macOS Keychain, or the Secret
Service on Linux (GNOME Keyring, KWallet). On a Linux desktop without one, and only on first start (before any
secrets exist), it is kept in `storage.key`, readable only by the user. Once `secrets.bin` exists, a keychain that
can't be read (locked, prompt dismissed) stops the app with a message instead of making a new key, which would
leave the accounts unreadable. A `kv.json` or `secrets.bin` that can't be read is renamed `*.unreadable-<time>`,
never deleted, and the app starts without it; a damaged `relay.db` is set aside the same way and a new cache
started (the relays hold everything in it). If the data folder can't be opened at all, the app says so instead of
falling back to the web view's storage.

Writes that fail (a file briefly locked by an antivirus or indexer) are retried, and never put back over a newer
value. Closing the window or quitting (including Cmd+Q) first writes everything still in memory.

How the page reaches the files:

- `src/lib/storage/kv.ts`: every small key goes through `kvGet` / `kvSet` / `kvRemove`. Desktop: all keys are
  loaded at start-up (`initStorage`, before the app's modules load, in `src/main.tsx`), reads are from memory,
  writes are batched to disk 150 ms later and before the window closes. Keys matching `signer:`, `writers`,
  `library:` or `invitations:` go to `secrets.bin`.
- `src/lib/storage/docs.ts`: sheet copies, one file each, written in order per sheet.
- `src/lib/storage/relayStorage.ts`: the relay worker can't call the app, so it asks the page over a
  `BroadcastChannel` and the page calls SQLite.
- In the desktop app `window.localStorage` and `sessionStorage` are replaced by a stand-in that writes to
  `kv.json` (a library using them directly still keeps its data in the app's files), and `window.indexedDB` is
  removed.
- `pnpm test` runs `tools/check-storage.mjs` first, which fails if code outside `src/lib/storage/` uses
  `localStorage`, `sessionStorage` or `indexedDB`.

## Files and links

Two kinds of sheet, as with Excel and OneDrive:

- **Files on this computer** (edited in place). Open file (Ctrl+O), a double-click on a `.xlsx`/`.csv` once the app
  is installed, Open with, or a drop on the window opens the file itself; the dashboard lists it as "On this
  computer" (recent files). Ctrl+S writes the file; Save as (Ctrl+Shift+S) continues in a new file. Between saves,
  edits go to a recovery copy on this device every few seconds (like Office's AutoRecover), so closing the app
  without saving loses nothing: the file reopens with its unsaved changes. The first save over an existing file
  says what isn't kept (charts, pictures, comments, conditional formatting; a `.csv` holds one sheet's values).
  An old `.xls` is saved through Save as, as `.xlsx`. The file never goes to relays or storage servers unless the
  user picks Move to the cloud. If the file changes outside the app (edited in Excel), the editor offers to load it.
  Removing it from the list leaves the file on disk.
- **Big files** (an `.xlsx` or `.csv` over 8 MB) open in place too, without ever being read into memory whole.
  The file is read a few MB at a time and cut into the same encrypted chunks a big cloud sheet keeps on Blossom
  servers, stored in `blobs/<sheet id>/` instead (`src/lib/storage/localBlobs.ts` answers the big-sheet code's
  Blossom requests from there, under the reserved host `local.invalid`, so no request can leave the computer).
  Scrolling reads chunks from disk; edits are stored in new chunks after 20 s without typing, when the window hides,
  and before the app closes; the chunk list is written before old chunks are deleted, so a crash leaves the last
  stored state whole. Ctrl+S streams the file back out a chunk at a time into a temporary file that replaces it
  when complete. A `.csv` has no row limit (Excel stops at 1,048,576) and round-trips exactly: a field becomes a
  number only when it writes back as the same text, so `007`, `1.50` and 20-digit IDs stay as they were. An `.xlsx`
  can't hold more than 1,048,576 rows, 16,384 columns or 4 GB of sheet data; saving one past that is refused before
  anything is written (Save as `.csv` keeps everything). Move to the cloud copies the encrypted chunks as they are.
  Not kept from the original `.xlsx`: charts, pictures, comments, pivot tables, macros (the first save says so).
  Structural undo (inserted or deleted rows) reaches back only to the last time edits were stored.
  Benchmark: `BENCH=1 npx vitest run src/lib/storage/bigLocalFile.bench.test.ts`.
- **Cloud sheets** (on the user's relays and Blossom servers) also keep a real `.xlsx` copy in
  `Documents/Formstr Sheets`, written after each save and whenever a newer version is opened. Renaming the sheet
  renames the file; deleting the sheet deletes it. Double-clicking a copy opens its sheet. A copy edited outside
  the app is never overwritten: the editor offers to load those changes (they are then saved to the cloud) or
  ignore them. Copies appear for sheets opened or saved on this device.

Opening is instant: a sheet this device has a copy of opens from it, then the relays are checked in the background.
Nothing is uploaded until that check has confirmed the relays' latest version, so a stale copy never replaces a
newer one saved elsewhere. A newer version replaces the copy if it wasn't edited, or is offered in a banner if it
was (and nothing uploads until the user picks). If the check fails (offline, a relay timing out) the sheet shows
as offline and is checked again before the next upload. This applies to the website too.

- **Import** (New spreadsheet → Import file) still makes a new cloud sheet from a file, through a native Open dialog.
- **Export** (xlsx, csv, big sheets, recovery files): a native Save dialog, written in 8 MB pieces.
- The page can only read or write paths the user picked in a dialog, dropped, or opened with the app, and
  spreadsheets directly inside `Documents/Formstr Sheets` (`src-tauri/src/files.rs`). Picked paths are
  remembered across restarts (`opened-files.json`, the last 500) so recent files open again. Every write goes to
  a temporary file that replaces the target only when complete.
- **Links**: `formstr-sheets://s/<naddr>#nkeys=…` opens the sheet in the app (the installers register the scheme;
  a dev build registers it on start on Windows and Linux). Links to `https://sheets.formstr.app/…` clicked inside
  the app stay in the app; every other link opens in the browser.
- Sign-in: nsec (encrypted with a passphrase), a new account, or a bunker:// remote signer. There are no browser
  extensions in the app.

## Develop

Needs Rust 1.77.2 or newer (`rustup update stable`) and the platform's prerequisites
(<https://v2.tauri.app/start/prerequisites/>): on Windows the MSVC Build Tools ("Desktop development with C++")
and WebView2 (part of Windows 10/11); on Linux the WebKitGTK packages listed in `docker/desktop.Dockerfile`.

```
pnpm install
pnpm desktop:dev      # the app, with the Vite dev server and hot reload
pnpm desktop:test     # Rust unit tests (storage, files)
pnpm desktop:build    # installers for this OS in src-tauri/target/release/bundle/
```

## Build for every OS with Docker

`docker/desktop.Dockerfile` builds from one Linux image; installers are copied to `release/<target>/`:

```
pnpm desktop:docker:linux          # release/linux-amd64: .deb, .rpm, .AppImage
pnpm desktop:docker:linux-arm64    # release/linux-arm64 (under QEMU on an x64 machine: slow)
pnpm desktop:docker:windows        # release/windows-x64: NSIS setup .exe (cross-compiled with cargo-xwin)
pnpm desktop:docker:rust-test      # the Rust unit tests on Linux
pnpm desktop:docker:all
```

For arm64 on an x64 machine, enable emulation once: `docker run --privileged --rm tonistiigi/binfmt --install arm64`.

macOS can't be built in a container (Apple's SDK only runs on macOS), and the Windows `.msi` needs WiX, which only
runs on Windows. `.github/workflows/desktop.yml` builds those on macOS and Windows runners, and the Docker targets
on Linux runners (arm64 on a native arm64 runner).

## Not done yet

- Code signing and notarisation (Windows Authenticode, Apple Developer ID) need certificates kept as CI secrets.
  Unsigned builds show SmartScreen / Gatekeeper warnings.
- Auto-update (`tauri-plugin-updater`) needs a signing key and a place to publish releases.
