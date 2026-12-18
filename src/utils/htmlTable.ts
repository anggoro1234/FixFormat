export interface ParsedHtmlTable {
  name: string;
  matrix: string[][];
}

/**
 * Inspect raw file bytes and return decoded HTML text if the file is an HTML-formatted
 * spreadsheet (commonly exported with a `.xls` extension by POS/ERP web apps).
 * Returns `null` for binary `.xlsx` (ZIP), binary `.xls` (OLE2/BIFF), XML SpreadsheetML,
 * or plain non-HTML files so SheetJS can handle them directly.
 */
export function decodeHtmlSpreadsheet(buffer: ArrayBuffer): string | null {
  const bytes = new Uint8Array(buffer);
  if (bytes.length < 12) return null;

  // Reject ZIP (.xlsx / .ods / .xlsm)
  if (bytes[0] === 0x50 && bytes[1] === 0x4b && (bytes[2] === 0x03 || bytes[2] === 0x05 || bytes[2] === 0x07)) {
    return null;
  }

  // Reject OLE2 Compound Binary File (.xls BIFF8)
  if (
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0 &&
    bytes[4] === 0xa1 &&
    bytes[5] === 0xb1 &&
    bytes[6] === 0x1a &&
    bytes[7] === 0xe1
  ) {
    return null;
  }

  // Reject legacy BIFF2-4 binary streams
  if (bytes[0] === 0x09 && bytes[1] <= 0x08) {
    return null;
  }

  let text = decodeTextBytes(bytes);

  // Decode MHTML quoted-printable web archives (often saved as .xls by Office / web apps)
  if (/content-transfer-encoding\s*:\s*quoted-printable/i.test(text.slice(0, 4096))) {
    text = decodeQuotedPrintable(text);
  }

  // Skip SpreadsheetML 2003 XML (<Workbook> + <Worksheet>, not HTML <table>)
  const headSample = text.slice(0, 4096);
  const isSpreadsheetMl =
    /<(?:[a-z0-9_-]+:)?Workbook\b/i.test(headSample) &&
    (/schemas-microsoft-com:office:spreadsheet/i.test(headSample) ||
      /<(?:[a-z0-9_-]+:)?Worksheet\b/i.test(text));
  if (isSpreadsheetMl && !/<table\b/i.test(text)) {
    return null;
  }

  // Must contain an HTML <table> and at least one cell (<td> or <th>)
  if (!/<table\b/i.test(text) || !/<t[dh]\b/i.test(text)) {
    return null;
  }

  return text;
}

function decodeTextBytes(bytes: Uint8Array): string {
  // UTF-16 LE BOM
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  }
  // UTF-16 BE BOM
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  }
  // UTF-8 BOM
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return new TextDecoder('utf-8').decode(bytes.subarray(3));
  }

  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

function decodeQuotedPrintable(input: string): string {
  // Remove soft line breaks first, then decode =XX hex sequences
  const unfolded = input.replace(/=\r?\n/g, '');
  const byteList: number[] = [];
  for (let i = 0; i < unfolded.length; i++) {
    if (unfolded[i] === '=' && /^[0-9A-Fa-f]{2}$/.test(unfolded.slice(i + 1, i + 3))) {
      byteList.push(parseInt(unfolded.slice(i + 1, i + 3), 16));
      i += 2;
    } else {
      const code = unfolded.charCodeAt(i);
      if (code < 128) {
        byteList.push(code);
      } else {
        const encoded = new TextEncoder().encode(unfolded[i]);
        for (const b of encoded) byteList.push(b);
      }
    }
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(new Uint8Array(byteList));
  } catch {
    return new TextDecoder('windows-1252').decode(new Uint8Array(byteList));
  }
}

/**
 * Parse HTML tables into clean rectangular string matrices.
 * Uses the browser's spec-compliant HTML5 DOMParser when available (so malformed
 * POS exports like missing <tr>, orphan <td>...</tr>, unclosed <td>, or <input> inside <tr>
 * match Excel's table layout faithfully), with an equivalent pure-TS fallback for Node.js.
 */
export function parseHtmlTables(html: string, baseSheetName = 'Sheet1'): ParsedHtmlTable[] {
  const rawTables =
    typeof DOMParser !== 'undefined' ? parseHtmlTablesDom(html) : parseHtmlTablesPure(html);

  const cleaned: ParsedHtmlTable[] = [];
  for (const matrix of rawTables) {
    const trimmed = trimEmptyEdges(matrix);
    if (trimmed.length > 0 && trimmed[0].length > 0) {
      cleaned.push({
        name: cleaned.length === 0 ? baseSheetName : `Sheet${cleaned.length + 1}`,
        matrix: trimmed,
      });
    }
  }

  return cleaned;
}

/** Browser DOMParser implementation (full HTML5 tree construction) */
export function parseHtmlTablesDom(html: string): string[][][] {
  const parser = new DOMParser();
  const doc = parser.parseFromString(html, 'text/html');

  // Remove script/style elements so CSS/JS never leaks into cell text
  doc.querySelectorAll('script, style, noscript').forEach((el) => el.remove());

  // Replace <br> with spaces so line breaks inside cells don't concatenate words
  doc.querySelectorAll('br').forEach((br) => {
    br.replaceWith(doc.createTextNode(' '));
  });

  const allTables = Array.from(doc.querySelectorAll('table'));
  const topLevelTables = allTables.filter((table) => !table.parentElement?.closest('table'));
  const results: string[][][] = [];

  for (const table of topLevelTables) {
    const directRows = Array.from(table.rows).filter((tr) => tr.closest('table') === table);
    const grid: string[][] = [];
    const occupied: boolean[][] = [];

    for (let r = 0; r < directRows.length; r++) {
      const tr = directRows[r];
      const cells = Array.from(tr.cells);
      if (!grid[r]) grid[r] = [];
      if (!occupied[r]) occupied[r] = [];

      let c = 0;
      for (const cell of cells) {
        while (occupied[r][c]) c++;

        const colSpan = clampSpan(cell.colSpan || 1);
        const rowSpan = clampSpan(cell.rowSpan || 1);
        const text = normalizeCellText(cell.textContent ?? '');

        grid[r][c] = text;

        for (let dr = 0; dr < rowSpan; dr++) {
          const targetR = r + dr;
          if (!grid[targetR]) grid[targetR] = [];
          if (!occupied[targetR]) occupied[targetR] = [];
          for (let dc = 0; dc < colSpan; dc++) {
            occupied[targetR][c + dc] = true;
            if (dr > 0 || dc > 0) {
              if (grid[targetR][c + dc] === undefined) {
                grid[targetR][c + dc] = '';
              }
            }
          }
        }

        c += colSpan;
      }
    }

    if (grid.length > 0) {
      results.push(rectangulize(grid));
    }
  }

  return results;
}

interface RawCellSpan {
  text: string;
  colSpan: number;
  rowSpan: number;
}

/**
 * Pure-TypeScript HTML5-aware table parser fallback (used in Node/tests and guaranteed
 * to handle missing <tr>, <tbody><td>...</tr>, unclosed <td>/<th>, leading <input>,
 * nested tags like <a>/<b>/<span>, colspan/rowspan, and truncated <table> tags).
 */
export function parseHtmlTablesPure(html: string): string[][][] {
  // Remove comments, script, style, noscript blocks
  const cleaned = html
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, '')
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, '')
    .replace(/<noscript\b[^>]*>[\s\S]*?<\/noscript>/gi, '');

  const tables: RawCellSpan[][][] = [];
  let tableDepth = 0;
  let currentTableRows: RawCellSpan[][] = [];
  let currentRow: RawCellSpan[] | null = null;
  let inCell = false;
  let cellColSpan = 1;
  let cellRowSpan = 1;
  let cellTextChunks: string[] = [];

  const flushCell = () => {
    if (!inCell) return;
    const rawText = decodeHtmlEntities(cellTextChunks.join(''));
    if (currentRow === null) currentRow = [];
    currentRow.push({
      text: normalizeCellText(rawText),
      colSpan: cellColSpan,
      rowSpan: cellRowSpan,
    });
    inCell = false;
    cellColSpan = 1;
    cellRowSpan = 1;
    cellTextChunks = [];
  };

  const flushRow = () => {
    flushCell();
    if (currentRow !== null) {
      currentTableRows.push(currentRow);
      currentRow = null;
    }
  };

  const flushTable = () => {
    flushRow();
    if (currentTableRows.length > 0) {
      tables.push(currentTableRows);
    }
    currentTableRows = [];
  };

  let pos = 0;
  const len = cleaned.length;

  while (pos < len) {
    const lt = cleaned.indexOf('<', pos);
    if (lt === -1) {
      if (inCell && tableDepth >= 1) {
        cellTextChunks.push(cleaned.slice(pos));
      }
      break;
    }

    // Text before tag
    if (lt > pos && inCell && tableDepth >= 1) {
      cellTextChunks.push(cleaned.slice(pos, lt));
    }

    const gt = findTagEnd(cleaned, lt);
    if (gt === -1) {
      if (inCell && tableDepth >= 1) {
        cellTextChunks.push(cleaned.slice(lt));
      }
      break;
    }

    const rawTag = cleaned.slice(lt + 1, gt).trim();
    pos = gt + 1;

    if (!rawTag || rawTag.startsWith('!') || rawTag.startsWith('?')) {
      continue;
    }

    const isClosing = rawTag.startsWith('/');
    const tagBody = isClosing ? rawTag.slice(1).trim() : rawTag;
    const nameMatch = tagBody.match(/^([a-zA-Z0-9:_-]+)/);
    if (!nameMatch) continue;
    const tagName = nameMatch[1].toLowerCase();

    if (tagName === 'table') {
      if (!isClosing) {
        tableDepth++;
        if (tableDepth === 1) {
          currentTableRows = [];
          currentRow = null;
          inCell = false;
          cellTextChunks = [];
        }
      } else if (tableDepth > 0) {
        if (tableDepth === 1) {
          flushTable();
        }
        tableDepth--;
      }
      continue;
    }

    if (tableDepth === 0) continue;

    // Inside nested tables, keep cell text separated by space rather than splitting outer rows
    if (tableDepth > 1) {
      if (inCell && (tagName === 'br' || tagName === 'td' || tagName === 'th' || tagName === 'tr')) {
        cellTextChunks.push(' ');
      }
      continue;
    }

    // tableDepth === 1
    if (tagName === 'tr') {
      if (!isClosing) {
        flushRow();
        currentRow = [];
      } else {
        flushRow();
      }
    } else if (tagName === 'thead' || tagName === 'tbody' || tagName === 'tfoot') {
      flushRow();
    } else if (tagName === 'td' || tagName === 'th') {
      if (!isClosing) {
        flushCell();
        if (currentRow === null) {
          // HTML5 implicit <tr> creation for orphan <td>/<th> (fixes POS exports omitting <tr>)
          currentRow = [];
        }
        inCell = true;
        cellTextChunks = [];
        const attrs = tagBody.slice(nameMatch[0].length);
        cellColSpan = parseSpanAttr(attrs, 'colspan');
        cellRowSpan = parseSpanAttr(attrs, 'rowspan');
      } else {
        flushCell();
      }
    } else if (tagName === 'br' && inCell) {
      cellTextChunks.push(' ');
    }
  }

  // Handle truncated HTML missing closing </table>
  if (tableDepth >= 1) {
    flushTable();
  }

  return tables.map(expandSpansToMatrix);
}

/** Find closing '>' of an HTML tag while respecting quoted attributes */
function findTagEnd(html: string, start: number): number {
  let quote: '"' | "'" | null = null;
  for (let i = start + 1; i < html.length; i++) {
    const ch = html[i];
    if (quote) {
      if (ch === quote) quote = null;
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === '>') {
      return i;
    }
  }
  return -1;
}

function parseSpanAttr(attrs: string, name: 'colspan' | 'rowspan'): number {
  const re = new RegExp(`\\b${name}\\s*=\\s*(?:"(\\d+)"|'(\\d+)'|(\\d+))`, 'i');
  const match = attrs.match(re);
  if (!match) return 1;
  const parsed = parseInt(match[1] ?? match[2] ?? match[3] ?? '1', 10);
  return clampSpan(parsed);
}

function clampSpan(val: number): number {
  if (!Number.isFinite(val) || val < 1) return 1;
  return Math.min(Math.floor(val), 200);
}

function expandSpansToMatrix(rows: RawCellSpan[][]): string[][] {
  const grid: string[][] = [];
  const occupied: boolean[][] = [];

  for (let r = 0; r < rows.length; r++) {
    if (!grid[r]) grid[r] = [];
    if (!occupied[r]) occupied[r] = [];

    let c = 0;
    for (const cell of rows[r]) {
      while (occupied[r][c]) c++;

      grid[r][c] = cell.text;

      for (let dr = 0; dr < cell.rowSpan; dr++) {
        const targetR = r + dr;
        if (!grid[targetR]) grid[targetR] = [];
        if (!occupied[targetR]) occupied[targetR] = [];
        for (let dc = 0; dc < cell.colSpan; dc++) {
          occupied[targetR][c + dc] = true;
          if ((dr > 0 || dc > 0) && grid[targetR][c + dc] === undefined) {
            grid[targetR][c + dc] = '';
          }
        }
      }

      c += cell.colSpan;
    }
  }

  return rectangulize(grid);
}

function rectangulize(grid: string[][]): string[][] {
  let maxCols = 0;
  for (const row of grid) {
    if (row.length > maxCols) maxCols = row.length;
  }
  return grid.map((row) =>
    Array.from({ length: maxCols }, (_, idx) => row[idx] ?? '')
  );
}

function trimEmptyEdges(matrix: string[][]): string[][] {
  // Drop completely empty leading/trailing rows
  let startRow = 0;
  while (startRow < matrix.length && matrix[startRow].every((c) => c === '')) {
    startRow++;
  }
  let endRow = matrix.length - 1;
  while (endRow >= startRow && matrix[endRow].every((c) => c === '')) {
    endRow--;
  }
  if (startRow > endRow) return [];

  const slicedRows = matrix.slice(startRow, endRow + 1);
  const colCount = slicedRows[0]?.length ?? 0;

  // Drop completely empty trailing columns
  let endCol = colCount - 1;
  while (endCol >= 0 && slicedRows.every((row) => (row[endCol] ?? '') === '')) {
    endCol--;
  }
  if (endCol < 0) return [];

  return slicedRows.map((row) => row.slice(0, endCol + 1));
}

function normalizeCellText(text: string): string {
  return text
    .replace(/[\u00A0\u200B\uFEFF]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

const NAMED_ENTITIES: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: ' ',
  ndash: '–',
  mdash: '—',
  minus: '−',
};

function decodeHtmlEntities(input: string): string {
  return input.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (full, entity: string) => {
    if (entity.startsWith('#x') || entity.startsWith('#X')) {
      const code = parseInt(entity.slice(2), 16);
      return Number.isFinite(code) ? String.fromCodePoint(code) : full;
    }
    if (entity.startsWith('#')) {
      const code = parseInt(entity.slice(1), 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : full;
    }
    const named = NAMED_ENTITIES[entity.toLowerCase()];
    return named !== undefined ? named : full;
  });
}
