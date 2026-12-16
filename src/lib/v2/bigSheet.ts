// A big sheet, read (and optionally edited) a chunk at a time, never whole.
//
// The root lists every tab's chunks with the rows they hold (rowStart/rowCount), so finding the
// chunk for a row is a binary search and showing rows 5,000,000-5,000,040 downloads one chunk.
// Decoded chunks sit in a small LRU cache; edited ("dirty") chunks are pinned until saved.
//
// Saving re-encrypts only the dirty chunks (plus a tab's index blob when its chunk list lives in
// one) and uploads them under ONE signed authorization, then returns the updated root. Formulas
// are not recalculated: an edit stores the typed value.
import { WORKBOOK_SCHEMA, type WorkbookCell, type WorkbookConditionalRule, type WorkbookDocument, type WorkbookSheet } from "../workbook";
import { encryptFrame, uploadStaged, type BlossomEnv, type StagedBlob, type UploadOptions } from "./blossom";
import { concatRuns, deleteRuns, insertRuns, legacyRows, mintRows, newDeviceTag, padCols, padRuns, rowCountOf, rowIdAt, sliceRuns, type RowRun } from "../workbook/ids";
import { readChunk, writeChunk, type ChunkBody as StoredChunkBody } from "./chunks";
import { frame } from "./codec";
import { downloadTabBody } from "./blossom";
import { editLayout, type StructEdit } from "./layoutEdit";
import type { ColumnFilter } from "./bigFilter";
import { ArrayAxis, RunAxis, dropSheetRefs, formulaFromIds, formulaToIds, hasIdRefs, tombstonesFor, type RefContext, type Tombstones } from "./idRefs";
import { FRAME_TYPE_TAB_INDEX, ROOT_SCHEMA, ROOT_VERSION, resolveChunks, type ChunkEntry, type RootStamps, type RootTab, type SheetRootV2 } from "./root";
import { randomId } from "../utils";
import { BlobJanitor, type BlobHold } from "./cleanup";
import { HybridClock, type Stamp } from "../collab/hlc";
import { idSetOf, pushRun, splitBySet, withImplicitOrigins, type AxisState } from "../collab/order";
import { colAxisOf, isTombstone, pinOrigin, stamped, theirsWins, withoutStamp } from "../collab/rules";
import type { TabSeq } from "../workbook/types";

/** A decoded chunk: cells are positional ("<row - chunk start>:<column index>"), rows are its row ids. */
interface ChunkBody {
  rows?: RowRun[];
  cells?: Record<string, WorkbookCell>;
  rowCount?: number;
  colCount?: number;
  [layout: string]: unknown;
}

/** Decoded chunks kept in memory (each is ~6 MB compressed, a few tens of MB as objects). */
const CACHE_CHUNKS = 6;
/** Largest selection one toolbar action may change (it may have to download several chunks). */
export const MAX_EDIT_CELLS = 200_000;
const MAX_COLUMNS = 16_384;
const MAX_INSERT_ROWS = 100_000;
const UNDO_STEPS = 100;
/** A tab's chunk list bigger than this (as JSON) is stored in an index blob instead of in the root. */
const INDEX_AT_BYTES = 16 * 1024;

export interface CellAddress {
  tab: number;
  row: number;
  col: number;
}

/** An undo step: the cells a change touched, or a function that puts back a whole earlier state (insert/delete, tabs). */
type UndoStep = Change[] | { restore: () => void };

/** Structural steps keep a copy of the state before them, so only the latest few can be undone. */
const MAX_STRUCTURAL_UNDO = 5;

interface Snapshot {
  tabs: { tab: BigTab; name: string; chunks: ChunkEntry[]; indexed: boolean; rows: number; cols: number; colIds: string[]; layout: TabLayout }[];
  tabRoots: RootTab[];
  bodies: { key: string; body: ChunkBody; cells: Record<string, WorkbookCell>; rows?: RowRun[]; layout: Record<string, unknown> }[];
  dirty: Set<string>;
  metaDirty: boolean;
}

interface Change {
  tab: number;
  row: number;
  col: number;
  before?: WorkbookCell;
  after?: WorkbookCell;
}

/** What a tab remembers about its look besides cell contents (stored with the tab's first chunk). */
export interface TabLayout {
  columnWidths?: Record<number, number>;
  rowHeights?: Record<number, number>;
  hiddenRows?: number[];
  hiddenColumns?: number[];
  frozen?: { rows: number; columns: number };
  /** 1 = 100%. */
  zoom?: number;
  conditionalFormats?: WorkbookConditionalRule[];
  /** A filter by the values of one column: its `hidden` rows are hidden on top of rows hidden by hand. */
  filter?: ColumnFilter;
  merges?: { r: number; c: number; rs: number; cs: number }[];
  /** Rows and columns that were deleted (the neighbours they had), so formulas stored by id can still resolve. */
  tombs?: { rows: Tombstones; cols: Tombstones };
  /** Pictures floating over the cells, each anchored to a cell. */
  images?: { id: string; src: string; row: number; col: number; dx: number; dy: number; width: number; height: number }[];
  borders?: { r1: number; c1: number; r2: number; c2: number; type: "all" | "outside" | "inside" | "top" | "bottom" | "left" | "right" | "none"; color?: string; style?: string }[];
  /** Collaboration: origins of inserted rows/columns and the ids deleted (collab/order.ts). */
  seq?: TabSeq;
  /** Collaboration: when each layout key (or each column width / row height / hidden flag) last changed. */
  lt?: Record<string, Stamp>;
}

const LAYOUT_KEYS = ["columnWidths", "rowHeights", "hiddenRows", "hiddenColumns", "frozen", "zoom", "conditionalFormats", "filter", "merges", "borders", "images", "tombs", "seq", "lt"] as const;
/** Layout keys whose changes are stamped per column/row instead of as a whole (see stampLayout). */
const PER_ENTRY_LAYOUT = { columnWidths: "w", rowHeights: "h", hiddenRows: "hr", hiddenColumns: "hc" } as const;

export interface BigTab {
  layout: TabLayout;
  name: string;
  chunks: ChunkEntry[];
  /** Chunk list stored in an index blob (must be re-uploaded when a chunk changes). */
  indexed: boolean;
  rows: number;
  cols: number;
  /** Column ids in order (legacy ids for columns that predate ids). Written back on save. */
  colIds: string[];
}

export class BigSheetStore {
  /** The root this store was opened from (replaced only by `grow` at the end of an import). */
  root: SheetRootV2;
  tabs: BigTab[] = [];
  /** The root's tab entries as edited here (names, colours, order); they replace the root's on save. */
  private tabRoots: RootTab[] = [];
  private metaDirty = false;
  private readonly servers: string[];
  private readonly env: BlossomEnv;
  private cache = new Map<string, ChunkBody>();
  private loading = new Map<string, Promise<ChunkBody>>();
  private dirty = new Set<string>();
  /** Counts every real change (a cell, the look, a tab, an insert or delete, an undo); loading chunks and scrolling do not count. */
  private changes = 0;
  /** When (as a `changes` count) each edited chunk was last changed, and when the tabs last were: a save clears what it wrote unless it changed again meanwhile. */
  private dirtyAt = new Map<string, number>();
  private metaAt = 0;
  /** Chunks a structural edit has loaded and is still working on: the cache must not evict them (they are not dirty yet). */
  private held = new Set<string>();
  private undoStack: UndoStep[] = [];
  /** Was the last undo() a structural one (rows, columns, tabs)? Then the caller has to rebuild what it shows. */
  structuralUndo = false;
  private redoStack: Change[][] = [];
  private listeners = new Set<() => void>();
  /** Called each time a chunk finishes loading (the formula index learns its formulas here). */
  onChunkLoaded?: (tab: number, chunk: number) => void;
  /** Ids for rows and columns this device adds. */
  private readonly idTag = newDeviceTag();
  private idCounter = 0;
  /** Stamps every edit made here (docs/collaboration.md, "Stamps"). Ends its stamps with this device's id tag. */
  readonly clock = new HybridClock(this.idTag);
  /** When the title changed and which tabs were deleted; saved in the root. */
  rootStamps: RootStamps = {};
  /** Other writers' versions merged into this store: author pubkey -> event id; saved in the root. */
  seen: Record<string, string> = {};
  /**
   * Told about every change made HERE (not about what merges bring in), by id, so live collaboration can send it:
   * cells (row and column ids), a tab's row/column order, a tab's layout, or tabs/title (`meta`).
   */
  onLocalChange?: (change: LocalChange) => void;
  /** Bumped by every insert or delete of rows or columns; tells loaded chunks whose formulas still use the old positions. */
  private epoch = 0;
  private bodyEpoch = new Map<string, number>();
  /** Tabs whose chunk list must be written on the next save even though none of their chunks changed. */
  private forceTabs = new Set<number>();
  /** The workbook's "formulas by id" flag as this store has it. It reaches the root only when saved: the root object may be shared with other stores. */
  private byId: boolean;
  /** True while `open` reads the first chunks: they are not converted yet (see open). */
  private opening = false;

  constructor(root: SheetRootV2, servers: string[], env: BlossomEnv = {}) {
    this.root = root;
    this.byId = root.refs === "id";
    this.rootStamps = structuredClone(root.stamps ?? {});
    this.seen = { ...(root.seen ?? {}) };
    this.clock.observe(root.stamps?.title);
    for (const stamp of Object.values(root.stamps?.deletedTabs ?? {})) this.clock.observe(stamp);
    for (const tab of root.tabs) for (const stamp of Object.values(tab.st ?? {})) this.clock.observe(stamp);
    this.servers = [...root.servers, ...servers];
    this.env = env;
  }

  /** Chunk bodies of a store that lives in memory (a small sheet kept inline); then nothing is downloaded. */
  private memory?: Map<string, StoredChunkBody>;

  private fetchBody = (ref: ChunkEntry["ref"], servers: string[], type?: number) =>
    this.memory ? Promise.resolve(this.memory.get(ref.x) as StoredChunkBody) : downloadTabBody(ref, [...servers, ...this.servers], this.env, type);

  /** True when this store holds a whole small sheet in memory (saved inline as a document, not as chunks). */
  get inMemory(): boolean {
    return !!this.memory;
  }

  /**
   * A store over a sheet that is held whole in memory: one chunk per tab, nothing downloaded, saved by
   * turning it back into a document (`toDocument`). It lets small, inline sheets use the big-sheet grid.
   */
  static fromDocument(document: WorkbookDocument): BigSheetStore {
    const memory = new Map<string, StoredChunkBody>();
    const tabs: RootTab[] = [];
    const entries: ChunkEntry[][] = [];
    document.sheets.forEach((sheet, index) => {
      const rowCount = Math.max(sheet.rowCount, 1);
      const colCount = Math.max(sheet.colCount, 1);
      const colIds = padCols(sheet.colIds, colCount);
      const layout: Record<string, unknown> = { rowCount, colCount };
      for (const key of LAYOUT_KEYS) {
        const value = (sheet as unknown as Record<string, unknown>)[key];
        if (value !== undefined) layout[key] = structuredClone(value);
      }
      // The real row ids are kept even when they are fewer than the rows shown (a deleted row, a minimum row count): rows
      // past them are blank and get ids when saved. Replacing them by positions would give rows the wrong identity.
      const rows = sheet.rowIds ? sliceRuns(sheet.rowIds, 0, rowCount) : legacyRows(0, rowCount);
      const stored = rowCountOf(rows);
      const ref = { x: `mem-${index}`, k: "", n: 0, p: 0, c: 0, h: "" };
      memory.set(ref.x, writeChunk({ rows, cells: structuredClone(sheet.cells), layout, hasIds: true }, colIds));
      const { id, name, order, hidden, color, showGridLines, st } = sheet;
      tabs.push({ id, name, order, hidden, color, showGridLines, cols: colIds, ...(st ? { st } : {}) });
      entries.push([{ id: `mem-${index}`, ref, rowStart: 0, rowCount: stored, runs: rows }]);
    });
    const root: SheetRootV2 = {
      schema: ROOT_SCHEMA,
      v: ROOT_VERSION,
      title: document.title,
      activeSheetId: document.activeSheetId,
      createdAt: document.createdAt,
      updatedAt: document.updatedAt,
      epoch: 0,
      servers: [],
      tabs: tabs.map((tab, index) => ({ ...tab, chunks: entries[index] })),
      ...(document.collab?.stamps ? { stamps: structuredClone(document.collab.stamps) } : {}),
      ...(document.collab?.seen ? { seen: { ...document.collab.seen } } : {}),
    };
    const store = new BigSheetStore(root, []);
    store.memory = memory;
    return store;
  }

  /** The whole workbook as a document (every tab, every loaded or edited chunk). For stores made by `fromDocument`. */
  async toDocument(): Promise<WorkbookDocument> {
    const sheets: WorkbookSheet[] = [];
    for (let t = 0; t < this.tabs.length; t++) {
      const tab = this.tabs[t];
      const meta = this.tabRoots[t];
      const cells: Record<string, WorkbookCell> = {};
      const runs: RowRun[][] = [];
      for (let c = 0; c < tab.chunks.length; c++) {
        const body = await this.load(t, c);
        const start = tab.chunks[c].rowStart;
        runs.push(body.rows ?? legacyRows(start, tab.chunks[c].rowCount));
        for (const [key, cell] of Object.entries(body.cells ?? {})) {
          const at = key.indexOf(":");
          cells[`${Number(key.slice(0, at)) + start}:${key.slice(at + 1)}`] = cell;
        }
      }
      let rowIds = concatRuns(...runs);
      // Rows added past the stored ones (typing below the last row) get real ids now, with their origin, as a save of
      // a chunked sheet gives them: ids made up later from positions would be the same for different people's rows.
      const missing = tab.rows - rowCountOf(rowIds);
      if (missing > 0 && tab.chunks.length > 0) {
        const last = rowIds[rowIds.length - 1];
        const after = last ? `${last[0]}.${last[1] + last[2] - 1}` : "";
        const minted = mintRows(this.idTag, this.idCounter, missing);
        const seq: TabSeq = structuredClone(tab.layout.seq ?? {});
        (seq.rows ??= { o: {}, d: [] }).o[`${this.idTag}.${this.idCounter}`] = [after, this.clock.next()];
        this.idCounter += missing;
        tab.layout.seq = seq;
        const lastChunk = tab.chunks.length - 1;
        const body = await this.load(t, lastChunk);
        body.rows = concatRuns(padRuns(body.rows ?? [], tab.chunks[lastChunk].rowCount), minted);
        tab.chunks[lastChunk] = { ...tab.chunks[lastChunk], rowCount: tab.chunks[lastChunk].rowCount + missing, runs: body.rows };
        const head = await this.load(t, 0);
        head.seq = seq;
        rowIds = concatRuns(rowIds, minted);
      }
      const sheet: WorkbookSheet = {
        id: meta.id,
        name: meta.name,
        order: meta.order,
        rowCount: tab.rows,
        colCount: tab.cols,
        cells,
        rowIds,
        colIds: [...tab.colIds],
      };
      if (meta.hidden) sheet.hidden = true;
      if (meta.color) sheet.color = meta.color;
      if (meta.st) sheet.st = { ...meta.st };
      if (meta.showGridLines !== undefined) sheet.showGridLines = meta.showGridLines;
      for (const key of LAYOUT_KEYS) if (tab.layout[key] !== undefined) (sheet as unknown as Record<string, unknown>)[key] = structuredClone(tab.layout[key]);
      // A document always holds A1 formulas and has no use for the record of deleted rows (see parseRootV2).
      delete (sheet as { tombs?: unknown }).tombs;
      sheets.push(sheet);
    }
    const collab = {
      ...(Object.keys(this.rootStamps).length > 0 ? { stamps: structuredClone(this.rootStamps) } : {}),
      ...(Object.keys(this.seen).length > 0 ? { seen: { ...this.seen } } : {}),
    };
    return {
      schema: WORKBOOK_SCHEMA,
      version: 1,
      title: this.root.title,
      activeSheetId: this.root.activeSheetId,
      createdAt: this.root.createdAt,
      updatedAt: Date.now(),
      sheets,
      ...(Object.keys(collab).length > 0 ? { collab } : {}),
    };
  }

  /** Reads every tab's chunk list and each tab's first chunk (it carries the size and layout). */
  async open(): Promise<void> {
    this.tabs = [];
    this.tabRoots = this.root.tabs.map((tab) => ({ ...tab }));
    for (const tab of this.root.tabs) {
      // Our own copies: the store changes chunk entries as rows move, and the root must stay as it was saved.
      const chunks = ((await resolveChunks(tab, this.root.servers, this.fetchBody)) ?? []).map((entry) => ({ ...entry }));
      const last = chunks[chunks.length - 1];
      this.tabs.push({
        name: tab.name,
        chunks,
        indexed: !!tab.chunks && !Array.isArray(tab.chunks),
        rows: last ? last.rowStart + last.rowCount : 0,
        cols: 26,
        colIds: [],
        layout: {},
      });
    }
    // The first chunks are read before anything is known about the columns and deleted rows of the tabs
    // (they sit in these very chunks), so their formulas are converted afterwards.
    this.opening = true;
    try {
      await Promise.all(
        this.tabs.map(async (tab, index) => {
          if (tab.chunks.length === 0) return;
          const head = await this.load(index, 0);
          tab.rows = Math.max(tab.rows, head.rowCount ?? 0, 100);
          tab.cols = Math.max(tab.cols, head.colCount ?? 0, this.tabRoots[index].cols?.length ?? 0);
          tab.colIds = padCols(this.tabRoots[index].cols, tab.cols);
          for (const key of LAYOUT_KEYS) if (head[key] !== undefined) (tab.layout as Record<string, unknown>)[key] = head[key];
        }),
      );
    } finally {
      this.opening = false;
    }
    if (this.refsById) {
      this.tabs.forEach((tab, index) => {
        const head = this.cache.get(this.key(index, 0));
        if (head && tab.chunks.length > 0) head.cells = this.fromStoredCells(index, head.cells ?? {});
      });
    }
    this.janitor.seed(this.blobHolds());
  }

  /**
   * A file still being read (streamImport's onPartial): takes a newer partial root, and at the end (`final`) the real
   * one, which this store then works on. Tabs keep their places (new ones come after); chunks that changed are read
   * again; the rest stay as loaded. Only for a store nothing was edited in: the sheet is read-only meanwhile.
   */
  async grow(next: SheetRootV2, final = false): Promise<void> {
    if (this.hasChanges) throw new Error("This sheet was edited while its file was still being read.");
    for (let index = 0; index < next.tabs.length; index++) {
      const entry = next.tabs[index];
      let tab = this.tabs[index];
      // Chunks that did not change keep their entry objects: a download in flight for them still lands.
      const chunks = ((await resolveChunks(entry, next.servers, this.fetchBody)) ?? []).map((chunk, k) =>
        tab?.chunks[k]?.ref.x === chunk.ref.x ? tab.chunks[k] : { ...chunk },
      );
      if (!tab) {
        tab = { name: entry.name, chunks: [], indexed: false, rows: 0, cols: 26, colIds: [], layout: {} };
        this.tabs.push(tab);
        this.tabRoots.push({ ...entry });
      }
      const headChanged = chunks.length > 0 && tab.chunks[0]?.ref.x !== chunks[0].ref.x;
      for (let k = 0; k < Math.max(chunks.length, tab.chunks.length); k++) {
        if (tab.chunks[k]?.ref.x === chunks[k]?.ref.x) continue;
        const key = this.key(index, k);
        this.cache.delete(key);
        this.loading.delete(key);
        this.bodyEpoch.delete(key);
      }
      tab.chunks = chunks;
      tab.name = entry.name;
      tab.indexed = !!entry.chunks && !Array.isArray(entry.chunks);
      this.tabRoots[index] = { ...entry };
      const last = chunks[chunks.length - 1];
      tab.rows = Math.max(tab.rows, last ? last.rowStart + last.rowCount : 0);
      if (entry.cols && entry.cols.length > tab.cols) {
        tab.cols = entry.cols.length;
        tab.colIds = padCols(entry.cols, tab.cols);
      }
      if (headChanged) {
        const head = await this.load(index, 0);
        tab.layout = {};
        tab.rows = Math.max(tab.rows, (head.rowCount as number | undefined) ?? 0, 100);
        tab.cols = Math.max(tab.cols, (head.colCount as number | undefined) ?? 0, entry.cols?.length ?? 0);
        tab.colIds = padCols(entry.cols, tab.cols);
        for (const key of LAYOUT_KEYS) if (head[key] !== undefined) (tab.layout as Record<string, unknown>)[key] = head[key];
      }
    }
    if (final) {
      this.root = next;
      this.byId = next.refs === "id";
      for (const server of next.servers) if (!this.servers.includes(server)) this.servers.push(server);
      this.janitor.seed(this.blobHolds());
    }
    this.emit();
  }

  // --- old files on the servers ----------------------------------------------------------------

  private readonly janitor = new BlobJanitor();

  /** Every stored file this sheet's chunk lists point at now (chunks, and the index files of long chunk lists). */
  blobHolds(): BlobHold[] {
    const servers = [...this.root.servers];
    const holds = new Map<string, BlobHold>();
    const add = (ref: { x: string }) => holds.set(ref.x, { x: ref.x, servers });
    for (const tab of this.tabs) for (const chunk of tab.chunks) add(chunk.ref);
    for (const tab of this.tabRoots) {
      if (tab.chunks && !Array.isArray(tab.chunks)) add(tab.chunks.index);
      if (tab.blob) add(tab.blob);
    }
    return [...holds.values()];
  }

  /**
   * Call after the root a save returned has been published. Returns the files that earlier saves stopped using
   * and that are now safe to delete (one save later than they were replaced; none that the sheet still uses).
   */
  publishedBlobs(): BlobHold[] {
    return this.janitor.published(this.blobHolds());
  }

  // --- formulas stored by id (spec 4.1) ------------------------------------------------------
  //
  // In memory a formula is always A1 text, so the grid and the calculation engine do not change. When the
  // workbook stores formulas by id (root.refs), they are converted when a chunk is read and when it is
  // saved. An insert or delete then needs no rewrite of the chunks that are not open.

  /** Set to false to keep a workbook on positional formulas (rewritten in every chunk on each insert or delete). */
  allowRefsById = true;

  /** Does this workbook store formulas by id? */
  get refsById(): boolean {
    return this.byId;
  }

  /** The row ids of a tab in order, from the chunk list (a chunk without recorded ids has the legacy ones). */
  private runsOf(tab: number): RowRun[] {
    return concatRuns(...this.tabs[tab].chunks.map((entry) => entry.runs ?? legacyRows(entry.rowStart, entry.rowCount)));
  }

  /** What is needed to convert formulas between A1 and ids, as of now. `current` is the tab the formula lives on. */
  refContext(current: number): RefContext {
    return {
      current: this.tabRoots[current].id,
      tabs: this.tabs.map((info, i) => ({
        id: this.tabRoots[i].id,
        name: info.name,
        rows: new RunAxis(this.runsOf(i), info.layout.tombs?.rows),
        cols: new ArrayAxis(padCols(info.colIds, info.cols), info.layout.tombs?.cols),
      })),
    };
  }

  private fromStoredCells(tab: number, cells: Record<string, WorkbookCell>): Record<string, WorkbookCell> {
    let ctx: RefContext | undefined;
    let out = cells;
    for (const [key, cell] of Object.entries(cells)) {
      if (!cell.formula || !hasIdRefs(cell.formula)) continue;
      ctx ??= this.refContext(tab);
      if (out === cells) out = { ...cells };
      out[key] = { ...cell, formula: formulaFromIds(cell.formula, ctx) };
    }
    return out;
  }

  private toStoredCells(tab: number, cells: Record<string, WorkbookCell>): Record<string, WorkbookCell> {
    let ctx: RefContext | undefined;
    let out = cells;
    for (const [key, cell] of Object.entries(cells)) {
      if (!cell.formula) continue;
      ctx ??= this.refContext(tab);
      if (out === cells) out = { ...cells };
      out[key] = { ...cell, formula: formulaToIds(cell.formula, ctx) };
    }
    return out;
  }

  /**
   * Switches the workbook to formulas stored by id. It needs every chunk's row ids (so every chunk is read
   * once) and the chunks that hold formulas are rewritten on the next save. Returns false, changing nothing,
   * when more than `maxFormulaChunks` chunks hold formulas (they would all have to stay in memory until saved).
   */
  async enableRefsById(maxFormulaChunks: number, onProgress?: (done: number, total: number) => void): Promise<boolean> {
    if (this.refsById) return true;
    const total = this.tabs.reduce((sum, tab) => sum + tab.chunks.length, 0);
    const runs: { tab: number; chunk: number; runs: RowRun[] }[] = [];
    const withFormulas = new Map<string, ChunkBody>();
    let done = 0;
    for (let t = 0; t < this.tabs.length; t++) {
      for (let c = 0; c < this.tabs[t].chunks.length; c++) {
        const entry = this.tabs[t].chunks[c];
        const body = await this.load(t, c);
        runs.push({ tab: t, chunk: c, runs: entry.rowCount > 0 ? padRuns(body.rows ?? [], entry.rowCount) : [] });
        if (Object.values(body.cells ?? {}).some((cell) => cell.formula)) {
          withFormulas.set(this.key(t, c), body);
          if (withFormulas.size > maxFormulaChunks) return false;
        }
        onProgress?.(++done, total);
      }
    }
    // Ids must be unique within a tab, or a row id would name two rows.
    for (let t = 0; t < this.tabs.length; t++) {
      if (hasDuplicateIds(concatRuns(...runs.filter((item) => item.tab === t).map((item) => item.runs)))) return false;
    }
    for (const item of runs) {
      const entry = this.tabs[item.tab].chunks[item.chunk];
      this.tabs[item.tab].chunks[item.chunk] = { ...entry, runs: item.runs };
    }
    this.byId = true;
    // The chunks with formulas must be written again (with ids); they stay in memory until then.
    for (const [key, body] of withFormulas) {
      this.cache.set(key, body);
      this.bodyEpoch.set(key, this.epoch);
      this.touch(key);
    }
    for (let t = 0; t < this.tabs.length; t++) this.forceTabs.add(t);
    this.metaDirty = true; this.metaAt = ++this.changes;
    this.emit();
    return true;
  }

  /**
   * After an insert or delete: rewrites the formulas of every chunk that was open before it (their text still
   * names the old positions) with `rewrite`. Chunks read after it were converted with the new positions.
   * Does not mark anything as changed: the ids they are saved with did not change.
   */
  rewriteStaleFormulas(rewrite: (tab: number, formula: string) => string): void {
    for (const [key, body] of this.cache) {
      if ((this.bodyEpoch.get(key) ?? -1) >= this.epoch) continue;
      const tab = Number(key.slice(0, key.indexOf(":")));
      // New cell objects, not changes in place: an undo snapshot still holds the old ones.
      const cells = body.cells ?? {};
      for (const [cellKey, cell] of Object.entries(cells)) {
        if (cell.formula) cells[cellKey] = { ...cell, formula: rewrite(tab, cell.formula) };
      }
      this.bodyEpoch.set(key, this.epoch);
    }
  }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private emit(): void {
    for (const listener of this.listeners) listener();
  }

  /** Index of the chunk holding `row` (the last chunk takes rows past the end). */
  chunkFor(tab: number, row: number): number {
    const chunks = this.tabs[tab].chunks;
    let lo = 0;
    let hi = chunks.length - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (chunks[mid].rowStart <= row) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  }

  private key = (tab: number, chunk: number) => `${tab}:${chunk}`;

  /** Downloads and decodes a chunk (once), evicting the least recently used clean chunks. */
  load(tab: number, chunk: number): Promise<ChunkBody> {
    const key = this.key(tab, chunk);
    const hit = this.cache.get(key);
    if (hit) {
      this.cache.delete(key);
      this.cache.set(key, hit);
      return Promise.resolve(hit);
    }
    let pending = this.loading.get(key);
    if (!pending && chunk > 0 && this.tabs[tab].chunks[chunk]?.rowCount === 0) {
      // Every row of this chunk was deleted: its blob still holds them, but they are gone.
      const empty: ChunkBody = { rows: [], cells: {} };
      this.cache.set(key, empty);
      this.bodyEpoch.set(key, this.epoch);
      return Promise.resolve(empty);
    }
    if (!pending) {
      const entry = this.tabs[tab].chunks[chunk];
      pending = (this.fetchBody(entry.ref, this.root.servers) as Promise<StoredChunkBody>).then((stored) => {
        // Tabs may have been deleted or reordered while this downloaded: then it no longer belongs at this key.
        const current = this.tabs[tab]?.chunks[chunk];
        if (!current || current.ref !== entry.ref) {
          this.loading.delete(key);
          this.emit();
          return { rows: [], cells: {} } as ChunkBody;
        }
        // The current column ids (they change when columns are inserted or deleted).
        const colIds = this.tabs[tab].colIds.length > 0 ? this.tabs[tab].colIds : this.tabRoots[tab].cols;
        const read = readChunk(stored, entry.rowStart, entry.rowCount, colIds);
        const body: ChunkBody = { ...read.layout, rows: read.rows, cells: this.refsById && !this.opening ? this.fromStoredCells(tab, read.cells) : read.cells };
        this.observeStamps(body);
        this.cache.set(key, body);
        this.bodyEpoch.set(key, this.epoch);
        this.loading.delete(key);
        for (const old of this.cache.keys()) {
          if (this.cache.size <= CACHE_CHUNKS) break;
          if (!this.dirty.has(old) && !this.held.has(old) && old !== key) this.cache.delete(old);
        }
        this.onChunkLoaded?.(tab, chunk);
        this.emit();
        return body;
      });
      pending.catch(() => {
        this.loading.delete(key);
        this.emit(); // the "loading" status goes away even when the download failed
      });
      this.loading.set(key, pending);
      this.emit(); // ... and comes on as soon as a download starts
    }
    return pending;
  }

  /** Moves this store's clock past every stamp in a chunk, so an edit made after seeing it wins over it. */
  private observeStamps(body: ChunkBody): void {
    let latest: Stamp = "";
    for (const cell of Object.values(body.cells ?? {})) if (cell.t && cell.t > latest) latest = cell.t;
    for (const stamp of Object.values((body.lt as Record<string, Stamp> | undefined) ?? {})) if (stamp > latest) latest = stamp;
    const seq = body.seq as TabSeq | undefined;
    for (const [, stamp] of Object.values(seq?.rows?.o ?? {})) if (stamp > latest) latest = stamp;
    for (const [, stamp] of Object.values(seq?.cols?.o ?? {})) if (stamp > latest) latest = stamp;
    this.clock.observe(latest);
  }

  // --- collaboration: taking in other writers' changes (docs/collaboration.md, "Merging") -------------

  /** A tab's rows as the order CRDT sees them: visible ids, deleted ids, insert origins. */
  rowAxis(tab: number): AxisState {
    const seq = this.tabs[tab].layout.seq;
    return withImplicitOrigins({ order: this.runsOf(tab), deleted: (seq?.rows?.d ?? []).map((run) => [...run] as RowRun), origins: { ...(seq?.rows?.o ?? {}) } });
  }

  /** A tab's columns as the order CRDT sees them (each column id is its own run `[id, 0, 1]`). */
  colAxis(tab: number): AxisState {
    const info = this.tabs[tab];
    return colAxisOf(padCols(info.colIds, info.cols), info.layout.seq);
  }

  /** Every loaded chunk's formulas as id text (before an order change) or back to A1 text (after it). */
  private convertLoadedFormulas(to: "ids" | "a1"): void {
    const contexts = new Map<number, RefContext>();
    for (const [key, body] of this.cache) {
      const tab = Number(key.slice(0, key.indexOf(":")));
      if (tab >= this.tabs.length) continue;
      for (const [cellKey, cell] of Object.entries(body.cells ?? {})) {
        if (!cell.formula) continue;
        let ctx = contexts.get(tab);
        if (!ctx) contexts.set(tab, (ctx = this.refContext(tab)));
        const formula = to === "ids" ? formulaToIds(cell.formula, ctx) : hasIdRefs(cell.formula) ? formulaFromIds(cell.formula, ctx) : cell.formula;
        if (formula !== cell.formula) (body.cells as Record<string, WorkbookCell>)[cellKey] = { ...cell, formula };
      }
    }
  }

  /**
   * Makes a tab's row order `target` (the result of mergeAxis): ids missing from it are deleted, ids it adds are
   * inserted (empty; their cells come with the merge). Ids are taken as given, never minted, and the order record
   * is not touched (the caller sets the merged one). Returns whether anything changed.
   */
  async applyRowOrder(tab: number, target: readonly RowRun[]): Promise<boolean> {
    const current = this.runsOf(tab);
    const targetSet = idSetOf(target as RowRun[]);
    const currentSet = idSetOf(current);
    const deletes: [number, number][] = [];
    let at = 0;
    for (const run of current) {
      for (const piece of splitBySet(run, targetSet)) {
        if (!piece.inside) deletes.push([at, piece.run[2]]);
        at += piece.run[2];
      }
    }
    const inserts: [number, RowRun][] = [];
    at = 0;
    for (const run of target) {
      for (const piece of splitBySet(run as RowRun, currentSet)) {
        if (!piece.inside) inserts.push([at, piece.run]);
        at += piece.run[2];
      }
    }
    if (deletes.length === 0 && inserts.length === 0) return false;
    await this.load(tab, 0);
    this.convertLoadedFormulas("ids");
    const info = this.tabs[tab];
    // Deleted rows leave tombstones so formulas that named them still resolve (to #REF! or a smaller range).
    for (let i = deletes.length - 1; i >= 0; i--) {
      const [index, count] = deletes[i];
      const edit: StructEdit = { kind: "delete", axis: "row", index, count };
      const tombs = tombstonesFor(new RunAxis(this.runsOf(tab)), index, count);
      await this.deleteRows(tab, edit);
      const have = info.layout.tombs ?? { rows: {}, cols: {} };
      info.layout = { ...editLayout(info.layout, edit), tombs: { ...have, rows: { ...have.rows, ...tombs } } };
    }
    for (const [index, run] of inserts) {
      await this.insertRowsWithIds(tab, index, run);
      info.layout = editLayout(info.layout, { kind: "insert", axis: "row", index, count: run[2] });
    }
    this.epoch++;
    this.convertLoadedFormulas("a1");
    this.writeHead(tab);
    this.emit();
    return true;
  }

  /** Like insertRows, but with the given ids (an insert someone else made), and also at the very end. */
  private async insertRowsWithIds(tab: number, index: number, run: RowRun): Promise<void> {
    const info = this.tabs[tab];
    const last = info.chunks[info.chunks.length - 1];
    const coverage = last.rowStart + last.rowCount;
    const at = Math.min(index, coverage);
    const k = at < coverage ? this.chunkFor(tab, at) : info.chunks.length - 1;
    const body = await this.load(tab, k);
    const entry = info.chunks[k];
    const local = at - entry.rowStart;
    body.cells = moveCells(body.cells, (row, col) => [row >= local ? row + run[2] : row, col]);
    body.rows = insertRuns(padRuns(body.rows ?? [], entry.rowCount), local, [run]);
    info.chunks[k] = { ...entry, rowCount: entry.rowCount + run[2], runs: body.rows };
    for (let j = k + 1; j < info.chunks.length; j++) info.chunks[j] = { ...info.chunks[j], rowStart: info.chunks[j].rowStart + run[2] };
    info.rows += run[2];
    this.touch(this.key(tab, k));
  }

  /** Makes a tab's column order `target` (column ids), the same way as applyRowOrder. */
  async applyColOrder(tab: number, target: readonly string[]): Promise<boolean> {
    const info = this.tabs[tab];
    const current = padCols(info.colIds, info.cols);
    const keep = new Set(target);
    const have = new Set(current);
    if (current.length === target.length && current.every((id, i) => id === target[i])) return false;
    await this.load(tab, 0);
    this.convertLoadedFormulas("ids");
    for (let index = current.length - 1; index >= 0; index--) {
      if (keep.has(current[index])) continue;
      const edit: StructEdit = { kind: "delete", axis: "col", index, count: 1 };
      const tombs = tombstonesFor(new ArrayAxis(padCols(info.colIds, info.cols)), index, 1);
      this.deleteCols(tab, edit);
      const old = info.layout.tombs ?? { rows: {}, cols: {} };
      info.layout = { ...editLayout(info.layout, edit), tombs: { ...old, cols: { ...old.cols, ...tombs } } };
    }
    target.forEach((id, index) => {
      if (have.has(id)) return;
      info.colIds = [...padCols(info.colIds, info.cols).slice(0, index), id, ...padCols(info.colIds, info.cols).slice(index)];
      info.cols += 1;
      this.mapLoadedCells(tab, (row, col) => [row, col >= index ? col + 1 : col]);
      info.layout = editLayout(info.layout, { kind: "insert", axis: "col", index, count: 1 });
    });
    this.epoch++;
    this.convertLoadedFormulas("a1");
    this.writeHead(tab);
    this.emit();
    return true;
  }

  /** Sets a tab's order record (after a merge). */
  setSeq(tab: number, seq: TabSeq): void {
    this.tabs[tab].layout = { ...this.tabs[tab].layout, seq };
    this.writeHead(tab);
  }

  /** Copies the tab's layout into its first chunk (which must be loaded) and marks it changed. */
  private writeHead(tab: number): void {
    const head = this.cache.get(this.key(tab, 0));
    if (!head) return;
    const layout = this.tabs[tab].layout;
    for (const key of LAYOUT_KEYS) {
      const value = layout[key];
      if (value === undefined) delete head[key];
      else head[key] = value;
    }
    this.touch(this.key(tab, 0));
  }

  /**
   * Takes someone else's version of one cell when it is newer (docs/collaboration.md, "Merging" 4). Equal stamps
   * are settled by comparing the content, so every client keeps the same one. `cell` holds A1 formulas.
   * Returns whether the store changed. Not an undo step.
   */
  async mergeCell(tab: number, row: number, col: number, cell: WorkbookCell): Promise<boolean> {
    await this.load(tab, this.chunkFor(tab, row));
    const mine = this.rawCell(tab, row, col);
    if (mine && !theirsWins(mine, cell)) return false;
    this.clock.observe(cell.t);
    this.apply([{ tab, row, col, before: mine, after: cell }], "after");
    return true;
  }

  /** Puts a merged layout (positions in this store's order, with merged stamps). Not an undo step. */
  async putMergedLayout(tab: number, layout: TabLayout): Promise<void> {
    await this.load(tab, 0);
    const info = this.tabs[tab];
    // Personal and bookkeeping keys stay as they are.
    const next: TabLayout = { ...layout, zoom: info.layout.zoom, tombs: info.layout.tombs, seq: info.layout.seq };
    for (const key of Object.keys(next) as (keyof TabLayout)[]) if (next[key] === undefined) delete next[key];
    if (JSON.stringify(next) === JSON.stringify(info.layout)) return;
    info.layout = next;
    this.writeHead(tab);
    this.emit();
  }

  /** Reports edited cells by id (positions move; ids do not). */
  private reportCells(changes: readonly Change[]): void {
    if (!this.onLocalChange) return;
    const runsByTab = new Map<number, RowRun[]>();
    const cells: { tab: string; row: string; col: string }[] = [];
    for (const { tab, row, col } of changes) {
      let runs = runsByTab.get(tab);
      if (!runs) runsByTab.set(tab, (runs = padRuns(this.runsOf(tab), this.tabs[tab].rows)));
      const rowId = rowIdAt(runs, row);
      const colId = padCols(this.tabs[tab].colIds, this.tabs[tab].cols)[col];
      if (rowId && colId) cells.push({ tab: this.tabRoots[tab].id, row: rowId, col: colId });
    }
    if (cells.length) this.onLocalChange({ kind: "cells", cells });
  }

  /** Tabs or the title change after the current call (the change itself is not known yet at the start). */
  private reportMetaSoon(): void {
    if (this.onLocalChange) queueMicrotask(() => this.onLocalChange?.({ kind: "meta" }));
  }

  /** The cell as stored (a tombstone included), for sending it live. */
  storedCell(tab: number, row: number, col: number): WorkbookCell | undefined {
    return this.rawCell(tab, row, col);
  }

  /**
   * Insert/delete steps can no longer be undone (they were sent to collaborators live: undoing them here only would make
   * the copies disagree). Cell edits stay undoable: an undo is a new, stamped edit that travels like any other.
   */
  forgetStructuralUndo(): void {
    let last = -1;
    this.undoStack.forEach((step, i) => {
      if (!Array.isArray(step)) last = i;
    });
    if (last >= 0) this.undoStack.splice(0, last + 1);
    this.emit();
  }

  /** Makes sure at least `count` blank rows follow the stored ones (a merge keeps the larger tail). */
  ensureBlankRows(tab: number, count: number): boolean {
    const info = this.tabs[tab];
    const last = info.chunks[info.chunks.length - 1];
    const coverage = last ? last.rowStart + last.rowCount : 0;
    if (info.rows >= coverage + count) return false;
    info.rows = coverage + count;
    this.metaDirty = true;
    this.metaAt = ++this.changes;
    this.emit();
    return true;
  }

  /** Index of the tab with this id, or -1. */
  tabIndexById(id: string): number {
    return this.tabRoots.findIndex((tab) => tab.id === id);
  }

  /** The root entry of a tab as it is now (names, colours, order, stamps). */
  tabRoot(tab: number): RootTab {
    return this.tabRoots[tab];
  }

  /** The row ids of a tab, in order. */
  rowRuns(tab: number): RowRun[] {
    return this.runsOf(tab);
  }

  /** Puts merged tab properties (name, colour, hidden, order, grid lines) and their stamps. Not an undo step. */
  setMergedTabMeta(tab: number, patch: Partial<Pick<RootTab, "name" | "color" | "hidden" | "order" | "showGridLines">>, st: Record<string, Stamp>): void {
    const next = { ...this.tabRoots[tab], ...patch, st };
    for (const key of Object.keys(next) as (keyof typeof next)[]) if (next[key] === undefined) delete next[key];
    if (JSON.stringify(next) === JSON.stringify(this.tabRoots[tab])) return;
    this.tabRoots[tab] = next;
    if (patch.name !== undefined) this.tabs[tab].name = patch.name;
    for (const stamp of Object.values(st)) this.clock.observe(stamp);
    this.metaDirty = true;
    this.metaAt = ++this.changes;
    this.emit();
  }

  /** Puts the tabs back in their merged order (by each tab's `order`, then id). */
  sortTabsByOrder(): void {
    const order = this.tabRoots.map((_, i) => i).sort((x, y) => (this.tabRoots[x].order - this.tabRoots[y].order) || (this.tabRoots[x].id < this.tabRoots[y].id ? -1 : 1));
    if (order.every((old, now) => old === now)) return;
    const st = this.tabRoots.map((tab) => tab.st);
    this.remapTabsRaw(order);
    // remapTabsRaw stamps moves as local edits; a merge only restores the merged order, so keep the merged stamps.
    this.tabRoots = this.tabRoots.map((tab, now) => ({ ...tab, order: now, ...(st[order[now]] ? { st: st[order[now]] } : {}) }));
  }

  /**
   * Adds a tab someone else created: its chunk list points at their (encrypted, unchangeable) blobs, so nothing
   * is downloaded unless the store lives in memory. `bodies` (by blob address) are given for in-memory stores.
   */
  adoptTab(entry: RootTab, chunks: ChunkEntry[], servers: string[], bodies?: Map<string, StoredChunkBody>): number {
    const last = chunks[chunks.length - 1];
    const index = this.tabs.length;
    if (bodies && this.memory) for (const [x, body] of bodies) this.memory.set(x, body);
    for (const server of servers) if (!this.servers.includes(server)) this.servers.push(server);
    for (const server of servers) if (!this.root.servers.includes(server)) this.root.servers.push(server);
    this.tabRoots.push({ ...entry, chunks: chunks.map((c) => ({ ...c })) });
    this.tabs.push({
      name: entry.name,
      chunks: chunks.map((c) => ({ ...c })),
      indexed: false,
      rows: last ? last.rowStart + last.rowCount : 0,
      cols: entry.cols?.length ?? 26,
      colIds: [...(entry.cols ?? [])],
      layout: {},
    });
    this.forceTabs.add(index);
    this.metaDirty = true;
    this.metaAt = ++this.changes;
    return index;
  }

  /** Reads an adopted tab's first chunk for its size and layout (like open does). */
  async openAdoptedTab(tab: number): Promise<void> {
    const info = this.tabs[tab];
    if (info.chunks.length === 0) return;
    const head = await this.load(tab, 0);
    info.rows = Math.max(info.rows, (head.rowCount as number | undefined) ?? 0);
    info.cols = Math.max(info.cols, (head.colCount as number | undefined) ?? 0);
    info.colIds = padCols(info.colIds, info.cols);
    for (const key of LAYOUT_KEYS) if (head[key] !== undefined) (info.layout as Record<string, unknown>)[key] = head[key];
    this.convertLoadedFormulas("a1");
    this.emit();
  }

  /** Drops tabs someone else deleted (their stamps are kept). Not an undo step. */
  dropTabsById(ids: ReadonlySet<string>, stamps: Record<string, Stamp>): boolean {
    const keep = this.tabRoots.map((tab, i) => (ids.has(tab.id) ? -1 : i)).filter((i) => i >= 0);
    this.rootStamps = { ...this.rootStamps, deletedTabs: { ...(this.rootStamps.deletedTabs ?? {}), ...stamps } };
    if (keep.length === this.tabRoots.length || keep.length === 0) return false;
    const deletedTabs = this.rootStamps.deletedTabs;
    this.remapTabsRaw(keep);
    this.rootStamps = { ...this.rootStamps, deletedTabs };
    return true;
  }

  /** Puts a merged title and its stamp. */
  setMergedTitle(title: string, stamp: Stamp): void {
    this.clock.observe(stamp);
    if (title === this.root.title && this.rootStamps.title === stamp) return;
    this.root.title = title;
    this.rootStamps = { ...this.rootStamps, title: stamp };
    this.metaDirty = true;
    this.metaAt = ++this.changes;
    this.emit();
  }

  /** Records that another writer's version (by event id) is merged in; saved with the next save. */
  markSeen(author: string, eventId: string): void {
    // Not a change by itself: a merge that changed nothing needs no save; the record rides along with the next one.
    this.seen = { ...this.seen, [author]: eventId };
  }

  /** Sets the sheet's title (stamped, so the newest title wins when versions merge). */
  setTitle(title: string): void {
    if (title === this.root.title) return;
    this.reportMetaSoon();
    this.root.title = title;
    this.rootStamps = { ...this.rootStamps, title: this.clock.next() };
    this.metaDirty = true;
    this.metaAt = ++this.changes;
    this.emit();
  }

  /** How many chunks are downloading right now (for a "Loading…" indicator). */
  get loadingCount(): number {
    return this.loading.size;
  }

  /** The cell if its chunk is in memory; `undefined` when not loaded yet, `null` when empty. */
  cell(tab: number, row: number, col: number): WorkbookCell | null | undefined {
    const chunk = this.chunkFor(tab, row);
    const body = this.cache.get(this.key(tab, chunk));
    if (!body) return undefined;
    const start = this.tabs[tab].chunks[chunk].rowStart;
    const cell = body.cells?.[`${row - start}:${col}`];
    // A tombstone (a cleared cell kept for merging) is an empty cell to everyone but the merge.
    return cell && !isTombstone(cell) ? cell : null;
  }

  /** Is the chunk in memory right now? */
  hasChunk(tab: number, chunk: number): boolean {
    return this.cache.has(this.key(tab, chunk));
  }

  /** Every cell of a loaded chunk as [row, column, cell] (empty when the chunk is not in memory). */
  *cellsOfChunk(tab: number, chunk: number): Generator<[number, number, WorkbookCell]> {
    const body = this.cache.get(this.key(tab, chunk));
    if (!body?.cells) return;
    const start = this.tabs[tab].chunks[chunk].rowStart;
    for (const [key, cell] of Object.entries(body.cells)) {
      if (isTombstone(cell)) continue;
      const at = key.indexOf(":");
      yield [start + Number(key.slice(0, at)), Number(key.slice(at + 1)), cell];
    }
  }

  isLoaded(tab: number, row: number): boolean {
    return this.cache.has(this.key(tab, this.chunkFor(tab, row)));
  }

  get dirtyCount(): number {
    return this.dirty.size;
  }

  /** Is anything not saved yet: an edited chunk, or a change to the tabs (names, colours, order) that touches no chunk? */
  get hasChanges(): boolean {
    return this.dirty.size > 0 || this.metaDirty;
  }

  /** Goes up with every real change; compare it before and after a save to see whether something was edited meanwhile. */
  get changeCount(): number {
    return this.changes;
  }

  /** Marks a chunk as edited. */
  private touch(key: string): void {
    this.dirty.add(key);
    this.dirtyAt.set(key, ++this.changes);
  }

  /** Parses what the user typed: a number when it reads as one, else text; empty clears the value. */
  static parseInput(text: string, previous?: WorkbookCell): WorkbookCell | undefined {
    const trimmed = text.trim();
    const style = previous?.style;
    if (trimmed === "") return style ? { style } : undefined;
    const isNumber = /^[-+]?[\d,]*\.?\d+(e[-+]?\d+)?$/i.test(trimmed);
    const value = isNumber ? Number(trimmed.replace(/,/g, "")) : text;
    return { value, ...(style ? { style } : {}) };
  }

  async setCell(tab: number, row: number, col: number, text: string): Promise<void> {
    await this.edit(tab, row, col, row, col, (cell) => {
      const next = BigSheetStore.parseInput(text, cell);
      // Pressing Enter on a cell without changing it (or typing the number it already shows) leaves it exactly as it is.
      if (cell && !cell.formula && next && next.value === cell.value) return cell;
      return next;
    });
  }

  /**
   * Changes every cell in rows r1..r2, columns c1..c2 (inclusive) with `change`, which gets a copy
   * of the cell (or undefined) and returns the new cell (undefined clears it). One undo step.
   */
  async edit(
    tab: number,
    r1: number,
    c1: number,
    r2: number,
    c2: number,
    change: (cell: WorkbookCell | undefined, row: number, col: number) => WorkbookCell | undefined,
  ): Promise<void> {
    const count = (r2 - r1 + 1) * (c2 - c1 + 1);
    if (count > MAX_EDIT_CELLS) {
      throw new Error(`Select at most ${MAX_EDIT_CELLS.toLocaleString()} cells at once in large sheet mode.`);
    }
    const from = this.chunkFor(tab, r1);
    const to = this.chunkFor(tab, r2);
    const changes: Change[] = [];
    // One stamp for the whole edit: it is one action, and its cells win or lose together.
    const stamp = this.clock.next();
    try {
      // One chunk at a time: a range can span more chunks than the cache holds, so each chunk's changes
      // are written (and pinned as edited) before the next one is loaded.
      for (let c = from; c <= to; c++) {
        await this.load(tab, c);
        const entry = this.tabs[tab].chunks[c];
        const lo = c === from ? r1 : entry.rowStart;
        const hi = c === to ? r2 : entry.rowStart + entry.rowCount - 1;
        const local: Change[] = [];
        for (let row = lo; row <= hi; row++) {
          for (let col = c1; col <= c2; col++) {
            const before = this.rawCell(tab, row, col);
            const after = change(before ? structuredClone(before) : undefined, row, col);
            if (JSON.stringify(withoutStamp(before)) === JSON.stringify(withoutStamp(after))) continue;
            // A tombstone in place of a cleared cell keeps the clear from losing to an older copy when versions merge.
            if (!before && !after) continue;
            local.push({ tab, row, col, before, after: stamped(after, stamp) });
          }
        }
        if (local.length > 0) {
          this.apply(local, "after");
          changes.push(...local);
        }
      }
    } finally {
      // Even when a download failed half way, what was already written can be undone.
      if (changes.length > 0) {
        this.undoStack.push(changes);
        if (this.undoStack.length > UNDO_STEPS) this.undoStack.shift();
        this.redoStack = [];
        this.reportCells(changes);
      }
    }
  }

  get canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  get canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  /** Undoes the last edit; returns the cells it changed (so formulas that read them can be refreshed). */
  undo(): CellAddress[] {
    this.structuralUndo = false;
    const step = this.undoStack.pop();
    if (!step) return [];
    if (!Array.isArray(step)) {
      // Insert, delete or a tab change: put back the state from before it. (It cannot be redone.)
      step.restore();
      this.redoStack = [];
      this.structuralUndo = true;
      this.emit();
      return [];
    }
    // Undoing is a new edit as far as collaborators are concerned: it gets a new stamp.
    const stamp = this.clock.next();
    const restored = step.map((change) => ({ ...change, before: stamped(change.before, stamp) }));
    this.apply(restored, "before");
    this.reportCells(restored);
    this.redoStack.push(step);
    return step.map(({ tab, row, col }) => ({ tab, row, col }));
  }

  redo(): CellAddress[] {
    const step = this.redoStack.pop();
    if (!step) return [];
    const stamp = this.clock.next();
    this.apply(step.map((change) => ({ ...change, after: stamped(change.after, stamp) })), "after");
    this.reportCells(step);
    this.undoStack.push(step);
    return step.map(({ tab, row, col }) => ({ tab, row, col }));
  }

  /**
   * Stores a calculated value (a formula's new result). Not an undo step: it is recomputed from the
   * cells it reads, so undoing the edit that caused it recalculates it again.
   * `transient` keeps the value in memory only (the chunk is not marked as changed), for results that
   * are always recomputed when the sheet is opened, like NOW().
   */
  async setDerived(tab: number, row: number, col: number, cell: WorkbookCell, transient = false): Promise<void> {
    await this.load(tab, this.chunkFor(tab, row));
    const before = this.rawCell(tab, row, col);
    if (JSON.stringify(before) === JSON.stringify(cell)) return;
    this.apply([{ tab, row, col, before, after: cell }], "after", !transient);
  }

  /**
   * Changes what a tab remembers about its look (sizes, hidden rows, frozen panes). It is stored in
   * the tab's first chunk, which is then saved with the next save. Not an undo step.
   */
  async setLayout(tab: number, patch: Partial<TabLayout>): Promise<void> {
    const body = await this.load(tab, 0);
    const info = this.tabs[tab];
    // Writing what is already there (the same zoom, the same column width) is not a change.
    const differs = LAYOUT_KEYS.some((key) => key in patch && JSON.stringify(patch[key]) !== JSON.stringify(info.layout[key]));
    if (!differs) return;
    const local = !("lt" in patch);
    if (local) patch = { ...patch, lt: this.stampLayout(tab, patch) };
    for (const key of LAYOUT_KEYS) {
      if (!(key in patch)) continue;
      const value = patch[key];
      if (value === undefined) {
        delete body[key];
        delete info.layout[key];
      } else {
        body[key] = value;
        (info.layout as Record<string, unknown>)[key] = value;
      }
    }
    this.touch(this.key(tab, 0));
    this.emit();
    if (local) this.onLocalChange?.({ kind: "layout", tab: this.tabRoots[tab].id });
  }

  /**
   * Collaboration: the layout stamps after `patch` (docs/collaboration.md, "Stamps"). Sizes and hidden flags are
   * stamped per column/row id, so two people resizing different columns both keep their change; the rest per key.
   * Zoom is a personal view setting and is not merged, so it is not stamped.
   */
  private stampLayout(tab: number, patch: Partial<TabLayout>): Record<string, Stamp> {
    const info = this.tabs[tab];
    const lt = { ...(info.layout.lt ?? {}) };
    const stamp = this.clock.next();
    const colIds = padCols(info.colIds, info.cols);
    const runs = this.runsOf(tab);
    const idOf = (key: keyof typeof PER_ENTRY_LAYOUT, index: number) =>
      key === "columnWidths" || key === "hiddenColumns" ? colIds[index] : rowIdAt(runs, index);
    for (const key of LAYOUT_KEYS) {
      if (!(key in patch) || key === "zoom" || key === "tombs" || key === "seq" || key === "lt") continue;
      if (JSON.stringify(patch[key]) === JSON.stringify(info.layout[key])) continue;
      if (key in PER_ENTRY_LAYOUT) {
        const entryKey = key as keyof typeof PER_ENTRY_LAYOUT;
        const changed = new Set<number>();
        if (entryKey === "columnWidths" || entryKey === "rowHeights") {
          const before = (info.layout[entryKey] ?? {}) as Record<number, number>;
          const after = (patch[entryKey] ?? {}) as Record<number, number>;
          for (const index of new Set([...Object.keys(before), ...Object.keys(after)])) if (before[Number(index)] !== after[Number(index)]) changed.add(Number(index));
        } else {
          const before = new Set((info.layout[entryKey] ?? []) as number[]);
          const after = new Set((patch[entryKey] ?? []) as number[]);
          for (const index of before) if (!after.has(index)) changed.add(index);
          for (const index of after) if (!before.has(index)) changed.add(index);
        }
        for (const index of changed) {
          const id = idOf(entryKey, index);
          if (id) lt[`${PER_ENTRY_LAYOUT[entryKey]}:${id}`] = stamp;
        }
      } else {
        lt[key] = stamp;
      }
    }
    return lt;
  }

  // --- undo for structural changes --------------------------------------------------------

  private takeSnapshot(): Snapshot {
    const pick = (body: ChunkBody) => {
      const layout: Record<string, unknown> = {};
      for (const key of LAYOUT_KEYS) if (body[key] !== undefined) layout[key] = structuredClone(body[key]);
      return layout;
    };
    return {
      tabs: this.tabs.map((tab) => ({
        tab,
        name: tab.name,
        chunks: [...tab.chunks],
        indexed: tab.indexed,
        rows: tab.rows,
        cols: tab.cols,
        colIds: [...tab.colIds],
        layout: structuredClone(tab.layout),
      })),
      tabRoots: this.tabRoots.map((root) => ({ ...root })),
      // Cells are copied one level deep: later edits replace entries in the live object, not in the copy.
      bodies: [...this.cache].map(([key, body]) => ({ key, body, cells: { ...body.cells }, rows: body.rows ? [...body.rows] : undefined, layout: pick(body) })),
      dirty: new Set(this.dirty),
      metaDirty: this.metaDirty,
    };
  }

  private restoreSnapshot(snap: Snapshot): void {
    this.tabs = snap.tabs.map(({ tab, name, chunks, indexed, rows, cols, colIds, layout }) => {
      Object.assign(tab, { name, chunks, indexed, rows, cols, colIds, layout });
      return tab;
    });
    this.tabRoots = snap.tabRoots;
    // Chunks read since are dropped (they are read again as they were saved); the ones that were open come back as they were.
    const cache = new Map<string, ChunkBody>();
    for (const { key, body, cells, rows, layout } of snap.bodies) {
      body.cells = cells;
      body.rows = rows;
      for (const name of LAYOUT_KEYS) delete body[name];
      Object.assign(body, layout);
      cache.set(key, body);
    }
    this.cache = cache;
    this.dirty = snap.dirty;
    this.dirtyAt = new Map();
    this.metaDirty = snap.metaDirty;
    this.metaAt = ++this.changes;
    this.loading.clear();
  }

  /** Takes the state now; the returned function (call it once the change worked) makes the change undoable. */
  private beginUndoableChange(): () => void {
    const snap = this.takeSnapshot();
    return () => {
      this.undoStack.push({ restore: () => this.restoreSnapshot(snap) });
      this.redoStack = [];
      // Older steps are only valid together with the structural steps above them: dropping the oldest drops what is below it.
      const at = () => this.undoStack.map((step, i) => (Array.isArray(step) ? -1 : i)).filter((i) => i >= 0);
      let steps = at();
      while (steps.length > MAX_STRUCTURAL_UNDO) {
        this.undoStack.splice(0, steps[0] + 1);
        steps = at();
      }
    };
  }

  // --- inserting and deleting rows and columns ------------------------------------------------

  /**
   * Inserts or deletes rows or columns: moves the cells, the ids and the tab's saved look (sizes,
   * merges, borders). Formulas are NOT rewritten here (see bigStructure.ts). Undoable (the last few
   * such changes), but not redoable.
   */
  async applyEdit(tab: number, edit: StructEdit): Promise<void> {
    if (edit.count <= 0) return;
    const info = this.tabs[tab];
    const total = edit.axis === "row" ? info.rows : info.cols;
    if (edit.kind === "delete" && edit.index + edit.count > total) edit = { ...edit, count: total - edit.index };
    if (edit.count <= 0) return;
    if (edit.kind === "delete" && edit.count >= total) {
      throw new Error(`A sheet needs at least one ${edit.axis === "row" ? "row" : "column"}.`);
    }
    if (edit.kind === "insert" && edit.axis === "col" && info.cols + edit.count > MAX_COLUMNS) {
      throw new Error(`A sheet has at most ${MAX_COLUMNS.toLocaleString()} columns.`);
    }
    if (edit.kind === "insert" && edit.axis === "row" && edit.count > MAX_INSERT_ROWS) {
      throw new Error(`Insert at most ${MAX_INSERT_ROWS.toLocaleString()} rows at once.`);
    }
    // The first chunk carries the size and look, so it is always rewritten. It stays in memory until the edit is done.
    const headKey = this.key(tab, 0);
    const heldBefore = this.held.has(headKey);
    this.held.add(headKey);
    try {
      await this.load(tab, 0);
      await this.applyEditHeld(tab, edit, info);
    } finally {
      if (!heldBefore) this.held.delete(headKey);
    }
  }

  /**
   * Collaboration: the order record after this insert or delete (docs/collaboration.md, "Merging" 3). Inserted
   * ids remember the id they went after and when; deleted ids are remembered so merges keep them deleted.
   * Called before the edit, while the ids at the edited positions are still known.
   */
  private recordStructure(tab: number, edit: StructEdit, info: BigTab): TabSeq {
    const seq: TabSeq = structuredClone(info.layout.seq ?? {});
    const stamp = this.clock.next();
    if (edit.axis === "row") {
      const runs = this.runsOf(tab);
      const rows = (seq.rows ??= { o: {}, d: [] });
      if (edit.kind === "insert") {
        const last = info.chunks[info.chunks.length - 1];
        const coverage = last.rowStart + last.rowCount;
        // Only rows inserted among stored rows get ids now (see insertRows); rows past the end get theirs when saved.
        if (Math.min(edit.index, info.rows) < coverage) {
          const after = edit.index > 0 ? (rowIdAt(runs, edit.index - 1) ?? "") : "";
          rows.o[`${this.idTag}.${this.idCounter}`] = [after, stamp];
        }
      } else {
        const gone = sliceRuns(runs, edit.index, edit.index + edit.count);
        const deleted = [...rows.d] as RowRun[];
        for (const run of gone) pushRun(deleted, run);
        rows.d = deleted;
      }
      const next = edit.kind === "insert" ? edit.index : edit.index + edit.count;
      pinOrigin(rows.o, rowIdAt(runs, next), next > 0 ? (rowIdAt(runs, next - 1) ?? "") : "");
    } else {
      const ids = padCols(info.colIds, info.cols);
      const cols = (seq.cols ??= { o: {}, d: [] });
      if (edit.kind === "insert") {
        let after = edit.index > 0 ? (ids[Math.min(edit.index, ids.length) - 1] ?? "") : "";
        // Same ids insertCols is about to mint.
        for (let i = 0; i < edit.count; i++) {
          const id = `x${this.idTag}${this.idCounter + i}`;
          cols.o[id] = [after, stamp];
          after = id;
        }
      } else {
        cols.d = [...cols.d, ...ids.slice(edit.index, edit.index + edit.count)];
      }
      const next = edit.kind === "insert" ? edit.index : edit.index + edit.count;
      pinOrigin(cols.o, ids[next], next > 0 ? (ids[next - 1] ?? "") : "");
    }
    return seq;
  }

  private async applyEditHeld(tab: number, edit: StructEdit, info: BigTab): Promise<void> {
    const finish = this.beginUndoableChange();
    const seq = this.recordStructure(tab, edit, info);
    // Rows and columns about to be deleted leave tombstones, so formulas that name them can still resolve.
    let tombs: Tombstones = {};
    if (this.refsById && edit.kind === "delete") {
      tombs = tombstonesFor(edit.axis === "row" ? new RunAxis(this.runsOf(tab)) : new ArrayAxis(padCols(info.colIds, info.cols)), edit.index, edit.count);
    }
    if (edit.axis === "row") await (edit.kind === "insert" ? this.insertRows(tab, edit) : this.deleteRows(tab, edit));
    else if (edit.kind === "insert") this.insertCols(tab, edit);
    else this.deleteCols(tab, edit);
    this.epoch++;

    const head = this.cache.get(this.key(tab, 0)) as ChunkBody;
    info.layout = { ...editLayout(info.layout, edit), seq };
    if (Object.keys(tombs).length > 0) {
      const have = info.layout.tombs ?? { rows: {}, cols: {} };
      const axisKey = edit.axis === "row" ? "rows" : "cols";
      info.layout = { ...info.layout, tombs: { ...have, [axisKey]: { ...have[axisKey], ...tombs } } };
    }
    for (const key of LAYOUT_KEYS) {
      const value = info.layout[key];
      if (value === undefined) delete head[key];
      else head[key] = value;
    }
    this.touch(this.key(tab, 0));
    finish();
    this.emit();
    this.onLocalChange?.({ kind: "axis", tab: this.tabRoots[tab].id });
    this.onLocalChange?.({ kind: "layout", tab: this.tabRoots[tab].id });
  }

  private async insertRows(tab: number, edit: StructEdit): Promise<void> {
    const info = this.tabs[tab];
    const at = Math.min(edit.index, info.rows);
    const last = info.chunks[info.chunks.length - 1];
    const coverage = last.rowStart + last.rowCount;
    if (at < coverage) {
      const k = this.chunkFor(tab, at);
      const body = await this.load(tab, k);
      const entry = info.chunks[k];
      const local = at - entry.rowStart;
      body.cells = moveCells(body.cells, (row, col) => [row >= local ? row + edit.count : row, col]);
      body.rows = insertRuns(padRuns(body.rows ?? [], entry.rowCount), local, mintRows(this.idTag, this.idCounter, edit.count));
      this.idCounter += edit.count;
      // Chunks that record their row ids (formulas by id, in-memory sheets) keep them current: merges read them.
      info.chunks[k] = { ...entry, rowCount: entry.rowCount + edit.count, ...(this.refsById || entry.runs ? { runs: body.rows } : {}) };
      for (let j = k + 1; j < info.chunks.length; j++) info.chunks[j] = { ...info.chunks[j], rowStart: info.chunks[j].rowStart + edit.count };
      this.touch(this.key(tab, k));
    }
    info.rows += edit.count;
  }

  private async deleteRows(tab: number, edit: StructEdit): Promise<void> {
    const info = this.tabs[tab];
    const last = info.chunks[info.chunks.length - 1];
    const coverage = last.rowStart + last.rowCount;
    const from = edit.index;
    const to = Math.min(edit.index + edit.count, coverage); // rows [from, to) live in chunks
    let removed = 0;
    if (from < to) {
      const first = this.chunkFor(tab, from);
      const lastChunk = this.chunkFor(tab, to - 1);
      // Load what must be edited before changing anything, so a failed download leaves the sheet alone.
      const partial: number[] = [];
      for (let k = first; k <= lastChunk; k++) {
        const entry = info.chunks[k];
        const covered = from <= entry.rowStart && to >= entry.rowStart + entry.rowCount;
        if (!covered || k === 0) partial.push(k);
      }
      const heldKeys = partial.map((k) => this.key(tab, k)).filter((key) => !this.held.has(key));
      for (const key of heldKeys) this.held.add(key);
      try {
        for (const k of partial) await this.load(tab, k);
      } finally {
        for (const key of heldKeys) this.held.delete(key);
      }
      const chunks = [...info.chunks];
      for (let k = 0; k < chunks.length; k++) {
        const entry = chunks[k];
        const start = entry.rowStart;
        const end = start + entry.rowCount;
        const lo = Math.max(from, start);
        const hi = Math.min(to, end);
        if (hi > lo && entry.rowCount > 0) {
          const gone = hi - lo;
          if (partial.includes(k)) {
            const body = this.cache.get(this.key(tab, k)) as ChunkBody;
            const a = lo - start;
            const b = hi - start;
            body.cells = moveCells(body.cells, (row, col) => (row >= a && row < b ? null : [row >= b ? row - gone : row, col]));
            body.rows = deleteRuns(padRuns(body.rows ?? [], entry.rowCount), a, gone);
            this.touch(this.key(tab, k));
          } else {
            // Every row of the chunk is deleted: it is simply emptied (nothing to download).
            this.cache.delete(this.key(tab, k));
            this.dirty.delete(this.key(tab, k));
          }
          chunks[k] = {
            ...entry,
            rowStart: start - removed,
            rowCount: entry.rowCount - gone,
            cells: partial.includes(k) ? entry.cells : 0,
            ...(this.refsById || entry.runs ? { runs: partial.includes(k) ? (this.cache.get(this.key(tab, k)) as ChunkBody).rows : [] } : {}),
          };
          removed += gone;
        } else {
          chunks[k] = { ...entry, rowStart: start - removed };
        }
      }
      info.chunks = chunks;
    }
    info.rows -= edit.count;
  }

  private insertCols(tab: number, edit: StructEdit): void {
    const info = this.tabs[tab];
    const at = Math.min(edit.index, info.cols);
    const ids = padCols(info.colIds, info.cols);
    const fresh = Array.from({ length: edit.count }, () => `x${this.idTag}${this.idCounter++}`);
    info.colIds = [...ids.slice(0, at), ...fresh, ...ids.slice(at)];
    info.cols += edit.count;
    this.mapLoadedCells(tab, (row, col) => [row, col >= at ? col + edit.count : col]);
  }

  private deleteCols(tab: number, edit: StructEdit): void {
    const info = this.tabs[tab];
    const ids = padCols(info.colIds, info.cols);
    const to = edit.index + edit.count;
    info.colIds = [...ids.slice(0, edit.index), ...ids.slice(to)];
    info.cols -= edit.count;
    this.mapLoadedCells(tab, (row, col) => (col >= edit.index && col < to ? null : [row, col >= to ? col - edit.count : col]));
    // Chunks written before may still hold the deleted columns; they are ignored when read (their ids are gone).
  }

  /** Moves the cells of every loaded chunk of a tab (positions are chunk-relative rows and columns). */
  private mapLoadedCells(tab: number, move: (row: number, col: number) => [number, number] | null): void {
    for (const [key, body] of this.cache) {
      if (!key.startsWith(`${tab}:`)) continue;
      body.cells = moveCells(body.cells, move);
    }
  }

  // --- tabs ----------------------------------------------------------------------------------

  /** Are there tab changes (names, colours, order, added or deleted tabs) not saved yet? */
  get hasTabChanges(): boolean {
    return this.metaDirty;
  }

  /** The tab entry as it will be saved (colour, hidden). */
  tabMeta(tab: number): Pick<RootTab, "id" | "color" | "hidden"> {
    const { id, color, hidden } = this.tabRoots[tab];
    return { id, color, hidden };
  }

  private changeTab(tab: number, patch: Partial<Pick<RootTab, "name" | "color" | "hidden">>): void {
    this.reportMetaSoon();
    const finish = this.beginUndoableChange();
    const stamp = this.clock.next();
    const st = { ...(this.tabRoots[tab].st ?? {}) };
    for (const key of Object.keys(patch)) st[key] = stamp;
    const next = { ...this.tabRoots[tab], ...patch, st };
    for (const key of Object.keys(next) as (keyof typeof next)[]) if (next[key] === undefined) delete next[key];
    this.tabRoots[tab] = next;
    if (patch.name !== undefined) this.tabs[tab].name = patch.name;
    this.metaDirty = true; this.metaAt = ++this.changes;
    finish();
    this.emit();
  }

  renameTab(tab: number, name: string): void {
    this.changeTab(tab, { name });
  }

  setTabColor(tab: number, color: string | undefined): void {
    this.changeTab(tab, { color });
  }

  setTabHidden(tab: number, hidden: boolean): void {
    if (hidden && this.tabRoots.filter((t) => !t.hidden).length <= 1) throw new Error("At least one tab has to stay visible.");
    this.changeTab(tab, { hidden: hidden || undefined });
  }

  /** Adds an empty tab at the end and returns its index. It exists in memory until saved. */
  addTab(name: string): number {
    this.reportMetaSoon();
    const finish = this.beginUndoableChange();
    const index = this.tabs.length;
    const rows = 200;
    const cols = 26;
    const entry: ChunkEntry = {
      id: randomId(8),
      ref: { x: "", k: "", n: 0, p: 0, c: 0, h: "" },
      rowStart: 0,
      rowCount: rows,
    };
    const created = this.clock.next();
    this.tabRoots.push({ id: randomId(8), name, order: index, st: { name: created, order: created } });
    this.tabs.push({ name, chunks: [entry], indexed: false, rows, cols, colIds: padCols([], cols), layout: {} });
    const body: ChunkBody = { rows: mintRows(this.idTag, this.idCounter, rows), cells: {} };
    this.idCounter += rows;
    if (this.refsById) this.tabs[index].chunks[0] = { ...entry, runs: body.rows };
    this.cache.set(this.key(index, 0), body);
    this.bodyEpoch.set(this.key(index, 0), this.epoch);
    this.touch(this.key(index, 0));
    this.metaDirty = true; this.metaAt = ++this.changes;
    finish();
    this.emit();
    return index;
  }

  /**
   * Adds a copy of a tab right after it and returns its index. Nothing is downloaded: the copy points at
   * the same (unchangeable) blobs, and a chunk gets its own blob only when it is edited. The source tab
   * must be saved first, so that what is copied is what the sheet holds.
   */
  duplicateTab(tab: number, name: string): number {
    this.reportMetaSoon();
    const info = this.tabs[tab];
    if ([...this.dirty].some((key) => key.startsWith(`${tab}:`))) throw new Error("Save your changes first, then copy the tab.");
    const finish = this.beginUndoableChange();
    const source = this.tabRoots[tab];
    const at = tab + 1;
    const copy: BigTab = {
      name,
      chunks: info.chunks.map((entry) => ({ ...entry, id: randomId(8) })),
      indexed: info.indexed,
      rows: info.rows,
      cols: info.cols,
      colIds: [...info.colIds],
      layout: structuredClone(info.layout),
    };
    const created = this.clock.next();
    const entry: RootTab = {
      id: randomId(8),
      name,
      order: at,
      st: { name: created, order: created, ...(source.color ? { color: created } : {}) },
      cols: [...info.colIds],
      chunks: Array.isArray(source.chunks) ? copy.chunks.map((chunk) => ({ ...chunk })) : source.chunks,
      ...(source.color ? { color: source.color } : {}),
      ...(source.showGridLines !== undefined ? { showGridLines: source.showGridLines } : {}),
    };
    // Insert after the source by renumbering the tabs that follow it.
    const order = this.tabs.map((_, i) => i);
    this.tabs.push(copy);
    this.tabRoots.push(entry);
    order.splice(at, 0, this.tabs.length - 1);
    this.remapTabsRaw(order);
    finish();
    return at;
  }

  /**
   * Reorders or drops tabs: `order` lists the old index of each tab that stays, in its new place.
   * Loaded chunks follow their tab. Undoable (the last few structural changes), not redoable.
   */
  remapTabs(order: number[]): void {
    if (order.length === 0) throw new Error("A workbook needs at least one tab.");
    this.reportMetaSoon();
    const finish = this.beginUndoableChange();
    this.remapTabsRaw(order);
    finish();
  }

  private remapTabsRaw(order: number[]): void {
    const where = new Map(order.map((old, now) => [old, now]));
    const move = (map: Map<string, ChunkBody>) => {
      const next = new Map<string, ChunkBody>();
      for (const [key, body] of map) {
        const [tab, chunk] = key.split(":").map(Number);
        const now = where.get(tab);
        if (now !== undefined) next.set(this.key(now, chunk), body);
      }
      return next;
    };
    this.cache = move(this.cache);
    const epochs = new Map<string, number>();
    for (const [key, value] of this.bodyEpoch) {
      const [tab, chunk] = key.split(":").map(Number);
      const now = where.get(tab);
      if (now !== undefined) epochs.set(this.key(now, chunk), value);
    }
    this.bodyEpoch = epochs;
    this.forceTabs = new Set([...this.forceTabs].flatMap((tab) => (where.has(tab) ? [where.get(tab) as number] : [])));
    const dirty = new Set<string>();
    for (const key of this.dirty) {
      const [tab, chunk] = key.split(":").map(Number);
      const now = where.get(tab);
      if (now !== undefined) dirty.add(this.key(now, chunk));
    }
    this.dirty = dirty;
    this.dirtyAt = new Map(); // chunk names moved: a save that is running now clears nothing by name
    this.loading.clear();
    // Formulas that name a tab that is now gone read #REF! whichever chunk they are in (the ids of unopened chunks do already).
    const kept = new Set(order);
    const survivors = new Set(order.map((old) => this.tabs[old].name.toLowerCase()));
    const dropped = this.tabs.filter((_, old) => !kept.has(old)).map((tab) => tab.name).filter((name) => !survivors.has(name.toLowerCase()));
    if (this.refsById && dropped.length > 0) {
      for (const body of this.cache.values()) {
        const cells = body.cells ?? {};
        for (const [cellKey, cell] of Object.entries(cells)) {
          if (cell.formula) {
            const next = dropSheetRefs(cell.formula, dropped);
            if (next !== cell.formula) cells[cellKey] = { ...cell, formula: next };
          }
        }
      }
    }
    this.tabs = order.map((old) => this.tabs[old]);
    // Collaboration: deleted tabs and tabs that moved are stamped (a deleted tab stays deleted when versions merge).
    const stamp = this.clock.next();
    const deletedTabs = { ...(this.rootStamps.deletedTabs ?? {}) };
    this.tabRoots.forEach((tab, old) => {
      if (!kept.has(old)) deletedTabs[tab.id] = stamp;
    });
    if (Object.keys(deletedTabs).length > 0) this.rootStamps = { ...this.rootStamps, deletedTabs };
    this.tabRoots = order.map((old, now) => {
      const tab = this.tabRoots[old];
      return tab.order === now ? { ...tab } : { ...tab, order: now, st: { ...(tab.st ?? {}), order: stamp } };
    });
    this.metaDirty = true; this.metaAt = ++this.changes;
    this.emit();
  }

  /** Chunks currently in memory, as [tab, chunk]. */
  loadedChunks(): [number, number][] {
    return [...this.cache.keys()].map((key) => key.split(":").map(Number) as [number, number]);
  }

  private rawCell(tab: number, row: number, col: number): WorkbookCell | undefined {
    const chunk = this.chunkFor(tab, row);
    const body = this.cache.get(this.key(tab, chunk));
    return body?.cells?.[`${row - this.tabs[tab].chunks[chunk].rowStart}:${col}`];
  }

  /** Writes changes into their (pinned) chunks and marks them dirty. */
  private apply(changes: Change[], side: "before" | "after", markDirty = true): void {
    for (const item of changes) {
      const chunk = this.chunkFor(item.tab, item.row);
      const key = this.key(item.tab, chunk);
      const body = this.cache.get(key);
      if (!body) {
        // Not pinned any more (it was saved, then left the cache): fetch it, then write the change.
        void this.load(item.tab, chunk).then(() => this.apply([item], side, markDirty), () => undefined);
        continue;
      }
      const cells = (body.cells ??= {});
      const cellKey = `${item.row - this.tabs[item.tab].chunks[chunk].rowStart}:${item.col}`;
      const value = item[side];
      if (value) cells[cellKey] = structuredClone(value);
      else delete cells[cellKey];
      const tabInfo = this.tabs[item.tab];
      tabInfo.rows = Math.max(tabInfo.rows, item.row + 1);
      tabInfo.cols = Math.max(tabInfo.cols, item.col + 1);
      if (tabInfo.colIds.length < tabInfo.cols) tabInfo.colIds = padCols(tabInfo.colIds, tabInfo.cols);
      if (markDirty) this.touch(key);
    }
    this.emit();
  }

  /**
   * Uploads the edited chunks under one signature and returns the root that points at them.
   * The caller signs and publishes the root event.
   */
  async save(options: UploadOptions): Promise<SheetRootV2> {
    if (this.dirty.size === 0 && !this.metaDirty) return this.root;
    const stamp = this.changes;
    const metaStamp = this.metaAt;
    const keys = [...this.dirty];
    const sentAt = new Map(keys.map((key) => [key, this.dirtyAt.get(key)] as const));
    const staged: StagedBlob[] = [];
    const targets: { tab: number; chunk: number }[] = [];
    // First every changed chunk gets its row ids (rows added past the end get new ids when formulas are stored by id),
    // so that all ids are known before any formula is converted.
    const idsOf = new Map<string, RowRun[]>();
    // Collaboration: rows added past the end get their ids here; their origin (the row before them) is recorded
    // in the tab's first chunk, which must then be saved too.
    const appended = new Set<number>();
    for (const key of keys) {
      const [tab, chunk] = key.split(":").map(Number);
      const body = this.cache.get(key) as ChunkBody;
      const entry = this.tabs[tab].chunks[chunk];
      const next = this.tabs[tab].chunks[chunk + 1];
      if (!next) entry.rowCount = Math.max(entry.rowCount, this.tabs[tab].rows - entry.rowStart);
      const have = rowCountOf(body.rows ?? []);
      const missing = entry.rowCount - have;
      let ids: RowRun[];
      if (this.refsById) {
        if (missing > 0) {
          const before = concatRuns(...this.tabs[tab].chunks.slice(0, chunk).map((c) => c.runs ?? []), body.rows ?? []);
          const lastId = before.length ? `${before[before.length - 1][0]}.${before[before.length - 1][1] + before[before.length - 1][2] - 1}` : "";
          const layout = this.tabs[tab].layout;
          const seq: TabSeq = structuredClone(layout.seq ?? {});
          (seq.rows ??= { o: {}, d: [] }).o[`${this.idTag}.${this.idCounter}`] = [lastId, this.clock.next()];
          layout.seq = seq;
          appended.add(tab);
        }
        ids = concatRuns(body.rows ?? [], mintRows(this.idTag, this.idCounter, Math.max(0, missing)));
        this.idCounter += Math.max(0, missing);
        body.rows = ids;
        this.tabs[tab].chunks[chunk] = { ...entry, runs: ids };
      } else {
        ids = concatRuns(body.rows ?? [], legacyRows(entry.rowStart + have, missing));
      }
      idsOf.set(key, ids);
    }
    for (const tab of appended) {
      const head = this.key(tab, 0);
      const body = await this.load(tab, 0);
      body.seq = this.tabs[tab].layout.seq;
      if (!keys.includes(head)) {
        keys.push(head);
        sentAt.set(head, this.dirtyAt.get(head));
        idsOf.set(head, concatRuns(body.rows ?? []));
      }
    }
    for (const key of keys) {
      const [tab, chunk] = key.split(":").map(Number);
      const body = this.cache.get(key) as ChunkBody;
      if (chunk === 0) {
        body.rowCount = this.tabs[tab].rows;
        body.colCount = this.tabs[tab].cols;
      }
      const { rows: _rows, cells, ...layout } = body;
      void _rows;
      const stored = writeChunk(
        { rows: idsOf.get(key) as RowRun[], cells: this.refsById ? this.toStoredCells(tab, cells ?? {}) : (cells ?? {}), layout, hasIds: true },
        this.tabs[tab].colIds,
      );
      staged.push(await encryptFrame(await frame(stored)));
      targets.push({ tab, chunk });
    }
    // New refs are known before upload, so a tab's index blob joins the same batch (same signature).
    const before = this.tabs.map((tab) => [...tab.chunks]);
    targets.forEach(({ tab, chunk }, i) => {
      const entry = this.tabs[tab].chunks[chunk];
      const body = this.cache.get(this.key(tab, chunk)) as ChunkBody;
      this.tabs[tab].chunks[chunk] = { ...entry, ref: staged[i].ref, cells: Object.keys(body.cells ?? {}).length };
    });
    const touched = [...new Set([...targets.map((t) => t.tab), ...this.forceTabs])].filter((tab) => tab < this.tabs.length);
    // The root is one small event: a chunk list that has grown (each entry now also holds its row ids) moves into an index blob.
    for (const tab of touched) {
      if (!this.tabs[tab].indexed && JSON.stringify(this.tabs[tab].chunks).length > INDEX_AT_BYTES) this.tabs[tab].indexed = true;
    }
    const indexOf = new Map<number, number>();
    for (const tab of touched) {
      if (!this.tabs[tab].indexed) continue;
      indexOf.set(tab, staged.length);
      staged.push(await encryptFrame(await frame({ chunks: this.tabs[tab].chunks }, FRAME_TYPE_TAB_INDEX)));
    }
    let uploaded;
    try {
      uploaded = await uploadStaged(staged, options);
    } catch (error) {
      before.forEach((chunks, tab) => (this.tabs[tab].chunks = chunks)); // edits stay dirty; try again
      throw error;
    }
    const holders = new Set(this.root.servers);
    uploaded.forEach((blob) => blob.servers.forEach((server) => holders.add(server)));
    const tabRoots = this.tabRoots.map((tab, index) => {
      if (!touched.includes(index)) return tab;
      const at = indexOf.get(index);
      return { ...tab, cols: [...this.tabs[index].colIds], chunks: at === undefined ? [...this.tabs[index].chunks] : { index: uploaded[at].ref } };
    });
    const { refs: _inherited, ...rest } = this.root;
    void _inherited;
    const { stamps: _stamps, seen: _seen, ...unstamped } = rest;
    void _stamps;
    void _seen;
    const root: SheetRootV2 = {
      ...unstamped,
      ...(this.byId ? { refs: "id" as const } : {}),
      ...(Object.keys(this.rootStamps).length > 0 ? { stamps: structuredClone(this.rootStamps) } : {}),
      ...(Object.keys(this.seen).length > 0 ? { seen: { ...this.seen } } : {}),
      updatedAt: Date.now(),
      servers: [...holders],
      // The tab that was open may have been deleted since.
      activeSheetId: tabRoots.some((tab) => tab.id === this.root.activeSheetId) ? this.root.activeSheetId : (tabRoots.find((tab) => !tab.hidden) ?? tabRoots[0]).id,
      tabs: tabRoots,
    };
    Object.assign(this.root, root);
    if (!this.byId) delete this.root.refs; // Object.assign cannot remove a key another store set on the shared object
    this.tabRoots = root.tabs.map((tab) => ({ ...tab }));
    if (!this.markSaved(stamp)) {
      // Something was edited while the upload ran: only what changed since stays unsaved (the next save uploads just that).
      for (const [key, at] of sentAt) {
        if (at !== undefined && this.dirtyAt.get(key) === at) {
          this.dirty.delete(key);
          this.dirtyAt.delete(key);
        }
      }
      if (this.metaAt === metaStamp) {
        this.metaDirty = false;
        this.forceTabs.clear();
      }
      this.emit();
    }
    return root;
  }

  /** Index of the tab the sheet was left on (the first visible tab when that one is gone or hidden). */
  activeTab(): number {
    const at = this.tabRoots.findIndex((tab) => tab.id === this.root.activeSheetId && !tab.hidden);
    if (at >= 0) return at;
    const visible = this.tabRoots.findIndex((tab) => !tab.hidden);
    return visible >= 0 ? visible : 0;
  }

  /** Remembers which tab is open (it is saved with the sheet; not a change that needs saving). */
  setActiveTab(index: number): void {
    const id = this.tabRoots[index]?.id;
    if (id) this.root.activeSheetId = id;
  }

  /**
   * Everything now counts as saved (after `save`, or after an in-memory store was written out as a document).
   * `stamp` is `changeCount` from when the save began: when something was edited since, the save did not
   * include it, so nothing is marked saved (returns false) and the next save writes it.
   */
  markSaved(stamp?: number): boolean {
    if (stamp !== undefined && stamp !== this.changes) return false;
    this.metaDirty = false;
    this.forceTabs.clear();
    this.dirty.clear();
    this.dirtyAt.clear();
    // Structural steps describe the state from before this save; once it is saved they (and the steps below them) cannot be undone.
    let last = -1;
    this.undoStack.forEach((step, i) => {
      if (!Array.isArray(step)) last = i;
    });
    if (last >= 0) this.undoStack.splice(0, last + 1);
    this.emit();
    return true;
  }
}

/** A change made in this store, as live collaboration sends it (by id). */
export type LocalChange =
  | { kind: "cells"; cells: { tab: string; row: string; col: string }[] }
  | { kind: "axis"; tab: string }
  | { kind: "layout"; tab: string }
  | { kind: "meta" };

/** Does any row id appear twice in these runs? */
function hasDuplicateIds(runs: RowRun[]): boolean {
  const byTag = new Map<string, [number, number][]>();
  for (const [tag, start, length] of runs) {
    const list = byTag.get(tag) ?? [];
    list.push([start, start + length]);
    byTag.set(tag, list);
  }
  for (const list of byTag.values()) {
    list.sort((a, b) => a[0] - b[0]);
    for (let i = 1; i < list.length; i++) if (list[i][0] < list[i - 1][1]) return true;
  }
  return false;
}

/** The cells with each position moved by `move` (null drops the cell). */
function moveCells(
  cells: Record<string, WorkbookCell> | undefined,
  move: (row: number, col: number) => [number, number] | null,
): Record<string, WorkbookCell> {
  const out: Record<string, WorkbookCell> = {};
  for (const [key, cell] of Object.entries(cells ?? {})) {
    const at = key.indexOf(":");
    const next = move(Number(key.slice(0, at)), Number(key.slice(at + 1)));
    if (next) out[`${next[0]}:${next[1]}`] = cell;
  }
  return out;
}
