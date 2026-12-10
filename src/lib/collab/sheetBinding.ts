import * as Y from "yjs";
import type { BigSheetStore, CellAddress, TabLayout } from "../v2/bigSheet";
import type { WorkbookCell } from "../workbook";

/** Marks transactions made here, so the observers skip them. */
const LOCAL = Symbol("sheets-collab-local");

/**
 * Keeps a sheet's store and a shared Yjs document in step during live collaboration.
 *
 * - `cells`: "<gen>|<tabId>|<row>|<col>" -> the cell as JSON ("" = cleared). Yjs resolves two people writing the
 *   same cell (one value wins on every device).
 * - `layouts`: "<gen>|<tabId>" -> the tab's look as JSON (sizes, merges, borders...).
 * - `meta.gen`: goes up after someone inserts or deletes rows or columns, or changes tabs, and saved it. Cell
 *   positions from before no longer apply, so everyone reloads the saved sheet and only newer entries count.
 */
export class SheetBinding {
  readonly ydoc: Y.Doc;
  private readonly cells: Y.Map<string>;
  private readonly layouts: Y.Map<string>;
  private readonly meta: Y.Map<unknown>;
  private store: BigSheetStore | null = null;
  private stopStore: (() => void) | null = null;

  /** Cells another person changed were written into the store (refresh formulas and redraw). */
  onRemoteCells?: (cells: CellAddress[]) => void;
  /** Someone changed rows, columns or tabs and saved: reload the latest saved sheet. */
  onReloadNeeded?: () => void;
  /** This person changed rows, columns or tabs: save now, then call `structureSaved()`. */
  onLocalStructure?: () => void;
  /** Someone changed who may write: re-read the roster now. */
  onRosterChanged?: () => void;
  /** Only someone who may write puts their edits into the shared document (a viewer's edits never enter it). */
  writable = true;

  constructor(ydoc: Y.Doc) {
    this.ydoc = ydoc;
    this.cells = ydoc.getMap<string>("cells");
    this.layouts = ydoc.getMap<string>("layouts");
    this.meta = ydoc.getMap<unknown>("meta");
    this.cells.observe(this.onCells);
    this.layouts.observe(this.onLayouts);
    this.meta.observe(this.onMeta);
  }

  get gen(): number {
    const value = this.meta.get("gen");
    return typeof value === "number" ? value : 0;
  }

  /** Connects a store (a new one each time the sheet is reopened) and writes what the session already holds into it. */
  attach(store: BigSheetStore): Promise<CellAddress[]> {
    this.detach();
    this.store = store;
    store.onLocalCells = (changes) => {
      if (!this.writable) return;
      const gen = this.gen;
      this.ydoc.transact(() => {
        for (const change of changes) {
          const id = store.tabMeta(change.tab).id;
          this.cells.set(`${gen}|${id}|${change.row}|${change.col}`, change.cell ? JSON.stringify(change.cell) : "");
        }
      }, LOCAL);
    };
    store.onLocalLayout = (tab, layout) => {
      if (!this.writable) return;
      this.ydoc.transact(() => this.layouts.set(`${this.gen}|${store.tabMeta(tab).id}`, JSON.stringify(layout)), LOCAL);
    };
    store.onLocalStructure = () => this.onLocalStructure?.();
    this.stopStore = () => {
      store.onLocalCells = undefined;
      store.onLocalLayout = undefined;
      store.onLocalStructure = undefined;
    };
    return this.replay();
  }

  detach(): void {
    this.stopStore?.();
    this.stopStore = null;
    this.store = null;
  }

  /** The structural change made here is saved: everyone else reloads, and older cell positions stop counting. */
  structureSaved(): void {
    this.ydoc.transact(() => this.meta.set("gen", this.gen + 1), LOCAL);
  }

  /** The owner changed the roster: tells everyone in the session to re-read it now. */
  rosterChanged(): void {
    this.ydoc.transact(() => this.meta.set("roster", Date.now()), LOCAL);
  }

  destroy(): void {
    this.detach();
    this.cells.unobserve(this.onCells);
    this.layouts.unobserve(this.onLayouts);
    this.meta.unobserve(this.onMeta);
  }

  /** Writes every entry of the current generation into the store (after joining, or after a reload). */
  async replay(): Promise<CellAddress[]> {
    const store = this.store;
    if (!store) return [];
    const changed = await this.writeCells(store, [...this.cells.keys()]);
    for (const key of this.layouts.keys()) await this.writeLayout(store, key);
    return changed;
  }

  private parseCellKey(key: string, store: BigSheetStore): { tab: number; row: number; col: number } | null {
    const [gen, id, row, col] = key.split("|");
    if (Number(gen) !== this.gen) return null;
    const tab = store.tabIndexById(id);
    if (tab < 0) return null;
    return { tab, row: Number(row), col: Number(col) };
  }

  private async writeCells(store: BigSheetStore, keys: string[]): Promise<CellAddress[]> {
    const changes: { tab: number; row: number; col: number; cell: () => WorkbookCell | undefined }[] = [];
    for (const key of keys) {
      const at = this.parseCellKey(key, store);
      if (!at) continue;
      // Read when written (after any download): a newer value, local or remote, may have arrived meanwhile.
      const cell = () => {
        const raw = this.cells.get(key);
        try {
          return raw ? (JSON.parse(raw) as WorkbookCell) : undefined;
        } catch {
          return undefined;
        }
      };
      changes.push({ ...at, cell });
    }
    return changes.length > 0 ? store.applyRemoteCells(changes) : [];
  }

  private async writeLayout(store: BigSheetStore, key: string): Promise<void> {
    const [gen, id] = key.split("|");
    if (Number(gen) !== this.gen) return;
    const tab = store.tabIndexById(id);
    const raw = this.layouts.get(key);
    if (tab < 0 || !raw) return;
    try {
      await store.applyRemoteLayout(tab, JSON.parse(raw) as TabLayout);
    } catch {
      // A look that doesn't fit this version of the tab is skipped.
    }
  }

  private readonly onCells = (event: Y.YMapEvent<string>, transaction: Y.Transaction) => {
    if (transaction.origin === LOCAL || !this.store) return;
    const store = this.store;
    void this.writeCells(store, [...event.keysChanged]).then((changed) => {
      if (changed.length > 0 && this.store === store) this.onRemoteCells?.(changed);
    });
  };

  private readonly onLayouts = (event: Y.YMapEvent<string>, transaction: Y.Transaction) => {
    if (transaction.origin === LOCAL || !this.store) return;
    const store = this.store;
    void (async () => {
      for (const key of event.keysChanged) await this.writeLayout(store, key);
    })();
  };

  private readonly onMeta = (event: Y.YMapEvent<unknown>, transaction: Y.Transaction) => {
    if (transaction.origin === LOCAL) return;
    if (event.keysChanged.has("gen")) this.onReloadNeeded?.();
    if (event.keysChanged.has("roster")) this.onRosterChanged?.();
  };
}
