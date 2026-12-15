// The streaming CSV import: reads a .csv (or .tsv) a few MB at a time, cuts it into the same chunks as an
// .xlsx import, and never holds more than one chunk of rows. There is no row limit (Excel stops at 1,048,576).
//
// - RFC 4180: quoted fields, "" inside quotes, line breaks inside quotes, CRLF, LF or CR line ends.
// - The separator is found from the first line: comma, semicolon or tab, whichever is used most there.
// - UTF-8 (with or without a byte-order mark), or UTF-16 with its byte-order mark. A file that turns out not to be
//   valid UTF-8 anywhere in it is read again as Windows-1252, as Excel reads it. The encoding, byte-order mark and
//   separator are remembered (CsvDialect) so that saving writes the file back the same way.
// - Lossless: a field becomes a number only when the number writes back as exactly the same text ("42", "-3.5").
//   Anything else stays text as it was: "007", "1.50", "12345678901234567890" (Excel would turn these into
//   7, 1.5 and 12345678901234500000). A field starting with "=" stays text too: a CSV can't carry formulas safely.
import { ChunkStreamWriter } from "../v2/chunkStream";
import type { WorkbookCell } from "../workbook";
import { ImportError, toImportError } from "./errors";
import type { ImportOptions, ImportSink, ImportSummary, TabSummary } from "./runImport";

const READ_BYTES = 4 * 1024 * 1024;
/** A quoted field (or a first line) longer than this means a quote that never closes: the file is refused. */
const MAX_FIELD_CHARS = 32 * 1024 * 1024;

export interface CsvDialect {
  encoding: "utf-8" | "windows-1252" | "utf-16le";
  bom: boolean;
  separator: string;
  /** How lines end (the first line's ending; CRLF when the file has one line). */
  newline?: "\r\n" | "\n" | "\r";
}

/** More fields than this in one row means a file without line breaks (or not a CSV at all): it is refused. */
const MAX_ROW_FIELDS = 1_000_000;

class NotUtf8 extends Error {}
const MAX_COLUMNS = 16_384;
const DEFAULT_ROWS = 200;
const DEFAULT_COLS = 26;

/** The value a CSV field is stored as (see the top of this file). */
export function csvValue(text: string): WorkbookCell["value"] {
  if (text.length > 0 && text.length <= 22 && /^-?\d/.test(text)) {
    const number = Number(text);
    if (Number.isFinite(number) && String(number) === text) return number;
  }
  return text;
}

/** Which separator the first line uses most (outside quotes). */
export function detectSeparator(firstLine: string): string {
  const counts = new Map<string, number>([[",", 0], [";", 0], ["\t", 0]]);
  let quoted = false;
  for (const char of firstLine) {
    if (char === '"') quoted = !quoted;
    else if (!quoted && counts.has(char)) counts.set(char, (counts.get(char) as number) + 1);
  }
  let best = ",";
  for (const [separator, count] of counts) if (count > (counts.get(best) as number)) best = separator;
  return best;
}

/**
 * A CSV parser fed text a piece at a time. Calls `row` for every complete record; `end` flushes the last one.
 */
export class CsvParser {
  private field = "";
  private fields: string[] = [];
  private quoted = false;
  /** The previous character closed a quoted section: a quote now is an escaped quote. */
  private afterQuote = false;
  /** The previous piece ended in CR: an LF starting this one belongs to it. */
  private pendingCr = false;
  private started = false;

  constructor(
    private separator: string,
    private row: (fields: string[]) => void,
  ) {}

  push(text: string): void {
    let start = 0;
    let i = 0;
    if (this.pendingCr && text[0] === "\n") {
      start = i = 1;
    }
    this.pendingCr = false;
    const n = text.length;
    while (i < n) {
      const char = text[i];
      if (this.quoted) {
        if (char === '"') {
          this.field += text.slice(start, i);
          this.quoted = false;
          this.afterQuote = true;
          start = ++i;
          continue;
        }
        i++;
        continue;
      }
      if (char === '"') {
        // A quote opens a quoted section at a field's start, or right after one (an escaped quote); elsewhere
        // it is an ordinary character, as Excel reads it.
        if (this.afterQuote) {
          this.field += '"';
          this.quoted = true;
          this.afterQuote = false;
          start = ++i;
          continue;
        }
        if (start === i && this.field === "") {
          this.quoted = true;
          this.started = true;
          start = ++i;
          continue;
        }
        i++;
        continue;
      }
      this.afterQuote = false;
      if (char === this.separator) {
        if (this.fields.length >= MAX_ROW_FIELDS) {
          throw new ImportError("CORRUPT", "This file has a row with more than a million fields. It may not be a CSV file, or it has no line breaks.");
        }
        this.fields.push(this.field + text.slice(start, i));
        this.field = "";
        this.started = true;
        start = ++i;
        continue;
      }
      if (char === "\n" || char === "\r") {
        this.fields.push(this.field + text.slice(start, i));
        this.field = "";
        this.emit();
        if (char === "\r") {
          if (i + 1 < n) {
            if (text[i + 1] === "\n") i++;
          } else {
            this.pendingCr = true;
          }
        }
        start = ++i;
        continue;
      }
      this.started = true;
      i++;
    }
    this.field += text.slice(start, n);
    if (this.field !== "" || this.quoted) this.started = true;
    if (this.field.length > MAX_FIELD_CHARS) {
      throw new ImportError(
        "CORRUPT",
        this.quoted ? "This file has a quoted field that never ends (a missing closing quote)." : "This file has a field over 32 million characters long. It may not be a CSV file.",
      );
    }
  }

  end(): void {
    if (this.started || this.field !== "" || this.fields.length > 0) {
      this.fields.push(this.field);
      this.field = "";
      this.emit();
    }
  }

  private emit(): void {
    const fields = this.fields;
    this.fields = [];
    this.started = false;
    this.afterQuote = false;
    this.row(fields);
  }
}

export async function runCsvImport(source: Blob, sink: ImportSink, options: ImportOptions): Promise<ImportSummary> {
  try {
    try {
      return await importCsv(source, sink, options, "utf-8");
    } catch (error) {
      // Not UTF-8 after all (a Windows-1252 byte somewhere past the start): read it again as Windows-1252. Chunks
      // of the first read are never listed, and go with the next clean-up.
      if (!(error instanceof NotUtf8)) throw error;
      return await importCsv(source, sink, options, "windows-1252");
    }
  } catch (error) {
    throw options.signal?.aborted ? new ImportError("CANCELLED", "The import was cancelled") : toImportError(error);
  }
}

async function importCsv(source: Blob, sink: ImportSink, options: ImportOptions, guess: "utf-8" | "windows-1252"): Promise<ImportSummary> {
  const { signal } = options;
  const name = (typeof File !== "undefined" && source instanceof File ? source.name : (source as { name?: string }).name) ?? "";
  const title = name.replace(/\.[^.]+$/, "");
  const tabName = (title || "Sheet1").slice(0, 31);
  const total = source.size;
  const interval = options.progressIntervalMs ?? 250;
  let lastProgress = 0;
  let bytesRead = 0;
  let cells = 0;
  let filledRows = 0;
  let maxCols = 0;
  let rowIndex = 0;
  let clipped = false;

  const writer = new ChunkStreamWriter({
    max: options.maxChunkBytes,
    headRawBytes: options.headRawBytes,
    rawCap: options.rawCap,
    preview: options.preview,
    onChunk: async (chunk) => {
      const { frame, ...rest } = chunk;
      await sink.chunk({ tab: 0, ...rest, frame });
    },
  });
  // Rows are handed to the writer one at a time; it waits when the consumer is behind (back-pressure), so the
  // parser's rows are queued per piece of text and pushed before the next piece is read.
  let queue: { row: number; cells: [number, WorkbookCell][] }[] = [];
  const onRow = (fields: string[]) => {
    const row = rowIndex++;
    const rowCells: [number, WorkbookCell][] = [];
    const width = Math.min(fields.length, MAX_COLUMNS);
    if (fields.length > MAX_COLUMNS) clipped = true;
    for (let col = 0; col < width; col++) {
      const text = fields[col];
      if (text === "") continue;
      rowCells.push([col, { value: csvValue(text) }]);
    }
    if (rowCells.length === 0) return;
    maxCols = Math.max(maxCols, rowCells[rowCells.length - 1][0] + 1);
    cells += rowCells.length;
    filledRows++;
    queue.push({ row, cells: rowCells });
  };
  const report = (force = false) => {
    const now = Date.now();
    if (!force && now - lastProgress < interval) return;
    lastProgress = now;
    sink.progress({ tab: 0, tabName, tabCount: 1, bytesRead, bytesTotal: total, cells });
  };

  let parser: CsvParser | null = null;
  let decoder: TextDecoder | null = null;
  let dialect: CsvDialect = { encoding: guess, bom: false, separator: "," };
  const decode = (bytes?: Uint8Array) => {
    try {
      return bytes ? (decoder as TextDecoder).decode(bytes, { stream: true }) : (decoder as TextDecoder).decode();
    } catch {
      throw new NotUtf8();
    }
  };
  let firstText = "";
  report(true);
  for (let offset = 0; offset < total; offset += READ_BYTES) {
    if (signal?.aborted) throw new ImportError("CANCELLED", "The import was cancelled");
    let bytes = new Uint8Array(await source.slice(offset, Math.min(total, offset + READ_BYTES)).arrayBuffer());
    if (!decoder) {
      if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
        bytes = bytes.subarray(3);
        dialect = { ...dialect, encoding: "utf-8", bom: true };
      } else if (bytes[0] === 0xff && bytes[1] === 0xfe) {
        bytes = bytes.subarray(2);
        dialect = { ...dialect, encoding: "utf-16le", bom: true };
      }
      // A file with a UTF-8 byte-order mark is UTF-8 whatever its bytes; otherwise invalid UTF-8 anywhere means 1252.
      decoder = new TextDecoder(dialect.encoding, { fatal: dialect.encoding === "utf-8" && !dialect.bom });
    }
    const text = decode(bytes);
    bytesRead = Math.min(total, offset + READ_BYTES);
    if (!parser) {
      // The separator comes from the first line, which may need more than one piece of text to see.
      firstText += text;
      const lineEnd = firstText.search(/[\r\n]/);
      if (lineEnd < 0 && bytesRead < total && firstText.length < MAX_FIELD_CHARS) continue;
      const ending = lineEnd < 0 ? "\r\n" : firstText.startsWith("\r\n", lineEnd) ? "\r\n" : (firstText[lineEnd] as "\n" | "\r");
      dialect = { ...dialect, separator: detectSeparator(lineEnd < 0 ? firstText : firstText.slice(0, lineEnd)), newline: ending };
      parser = new CsvParser(dialect.separator, onRow);
      parser.push(firstText);
      firstText = "";
    } else {
      parser.push(text);
    }
    const ready = queue;
    queue = [];
    for (const row of ready) await writer.push(row);
    report();
  }
  if (!parser) {
    dialect = { ...dialect, separator: detectSeparator(firstText) };
    parser = new CsvParser(dialect.separator, onRow);
  }
  if (firstText) parser.push(firstText);
  if (decoder) parser.push(decode());
  parser.end();
  for (const row of queue) await writer.push(row);
  queue = [];

  const layout = { rowCount: Math.max(rowIndex, DEFAULT_ROWS), colCount: Math.max(maxCols, DEFAULT_COLS) };
  const entries = await writer.finish(layout);
  const summary: TabSummary = {
    tab: 0,
    name: tabName,
    hidden: false,
    rows: layout.rowCount,
    cols: layout.colCount,
    filledRows,
    cells,
    chunks: entries.length,
    entries,
  };
  sink.tabDone(summary);
  report(true);
  const dropped = clipped ? [`Columns past ${MAX_COLUMNS.toLocaleString()} were left out.`] : [];
  return { title, tabs: [summary], cells, dropped, csv: dialect };
}
