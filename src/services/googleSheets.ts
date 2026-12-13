/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

export interface DriveSpreadsheetFile {
  id: string;
  name: string;
  modifiedTime?: string;
  webViewLink?: string;
}

export interface SheetTab {
  sheetId: number;
  title: string;
}

export interface SpreadsheetMetadata {
  spreadsheetId: string;
  title: string;
  spreadsheetUrl?: string;
  sheets: SheetTab[];
}

export interface RosterEntry {
  id: string;
  name: string;
  rowNumber: number; // 1-based row in sheet
}

export type SheetWriteMode =
  | 'next_column_vertical'
  | 'next_column_horizontal'
  | 'roster_row_next_cell';

export interface ParsedCheckInIdentity {
  personId: string;
  personName: string;
  matchedFromRoster: boolean;
}

export function columnIndexToLetter(colIndexZeroBased: number): string {
  let temp = colIndexZeroBased + 1;
  let letter = '';
  while (temp > 0) {
    const rem = (temp - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    temp = Math.floor((temp - 1) / 26);
  }
  return letter;
}

export function extractRosterFromGrid(grid: string[][]): {
  roster: Map<string, RosterEntry>;
  idCol: number;
  nameCol: number;
} {
  const roster = new Map<string, RosterEntry>();
  if (!grid || grid.length === 0) {
    return { roster, idCol: 0, nameCol: 1 };
  }

  let idCol = 0;
  let nameCol = 1;
  let startRow = 0;

  const firstRow = grid[0] || [];
  const idHeaderIdx = firstRow.findIndex((cell) =>
    /^(編號|學號|工號|員工編號|會員編號|代碼|id|code|no\.?)$/i.test((cell || '').trim())
  );
  const nameHeaderIdx = firstRow.findIndex((cell) =>
    /^(姓名|名字|名稱|員工姓名|會員姓名|學生姓名|name)$/i.test((cell || '').trim())
  );

  if (idHeaderIdx !== -1 && nameHeaderIdx !== -1) {
    idCol = idHeaderIdx;
    nameCol = nameHeaderIdx;
    startRow = 1;
  } else {
    // Check if row 0 looks like a generic header
    const c0 = (firstRow[0] || '').trim();
    const c1 = (firstRow[1] || '').trim();
    if (
      /編號|學號|工號|代碼|id|code/i.test(c0) ||
      /姓名|名字|name/i.test(c1)
    ) {
      startRow = 1;
    }
  }

  for (let r = startRow; r < grid.length; r++) {
    const row = grid[r] || [];
    const rawId = (row[idCol] || '').trim();
    const rawName = (row[nameCol] || '').trim();
    if (rawId) {
      roster.set(rawId, {
        id: rawId,
        name: rawName,
        rowNumber: r + 1,
      });
    }
  }

  return { roster, idCol, nameCol };
}

export function parseQrCodeIdentity(
  rawCode: string,
  roster?: Map<string, RosterEntry>
): ParsedCheckInIdentity {
  const trimmed = rawCode.trim();
  if (!trimmed) {
    return { personId: '', personName: '', matchedFromRoster: false };
  }

  // 1. Direct match in roster by full code
  if (roster && roster.has(trimmed)) {
    const entry = roster.get(trimmed)!;
    return {
      personId: entry.id,
      personName: entry.name,
      matchedFromRoster: true,
    };
  }

  let personId = trimmed;
  let personName = '';

  // 2. Try JSON format: {"id": "...", "name": "..."}
  if (trimmed.startsWith('{') && trimmed.endsWith('}')) {
    try {
      const parsed = JSON.parse(trimmed) as Record<string, unknown>;
      const idVal = parsed.id ?? parsed.code ?? parsed.no ?? parsed.編號;
      const nameVal = parsed.name ?? parsed.姓名;
      if (typeof idVal === 'string' || typeof idVal === 'number') {
        personId = String(idVal).trim();
      }
      if (typeof nameVal === 'string') {
        personName = nameVal.trim();
      }
    } catch {
      // Not valid JSON, continue parsing
    }
  }

  // 3. Try "ID (Name)" or "ID（Name）"
  if (!personName) {
    const parenMatch = trimmed.match(/^(.+?)\s*[（(]([^()（）]+)[）)]$/);
    if (parenMatch) {
      personId = parenMatch[1].trim();
      personName = parenMatch[2].trim();
    }
  }

  // 4. Try delimiters: comma, pipe, tab, slash, or single whitespace
  if (!personName) {
    const delimMatch = trimmed.match(/^([^\s,|/\t]+)\s*[,|/\t]\s*(.+)$/);
    if (delimMatch) {
      personId = delimMatch[1].trim();
      personName = delimMatch[2].trim();
    } else {
      const spaceMatch = trimmed.match(/^([^\s]+)\s+([^\s].*)$/);
      if (spaceMatch) {
        personId = spaceMatch[1].trim();
        personName = spaceMatch[2].trim();
      }
    }
  }

  // 5. Lookup parsed personId in roster
  if (roster && roster.has(personId)) {
    const entry = roster.get(personId)!;
    return {
      personId: entry.id,
      personName: entry.name || personName,
      matchedFromRoster: true,
    };
  }

  return {
    personId,
    personName,
    matchedFromRoster: false,
  };
}

export async function listSpreadsheets(
  accessToken: string,
  query?: string
): Promise<DriveSpreadsheetFile[]> {
  const escaped = query ? query.replace(/'/g, "\\'").trim() : '';
  const nameFilter = escaped ? ` and name contains '${escaped}'` : '';
  const q = `mimeType='application/vnd.google-apps.spreadsheet' and trashed=false${nameFilter}`;

  const params = new URLSearchParams({
    q,
    fields: 'files(id,name,modifiedTime,webViewLink)',
    orderBy: 'modifiedTime desc',
    pageSize: '30',
    supportsAllDrives: 'true',
    includeItemsFromAllDrives: 'true',
  });

  const res = await fetch(`https://www.googleapis.com/drive/v3/files?${params.toString()}`, {
    headers: {
      Authorization: `Bearer ${accessToken}`,
    },
  });

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err?.error?.message || `無法讀取試算表清單 (${res.status})`);
  }

  const data = await res.json();
  return data.files || [];
}

export async function getSpreadsheetMeta(
  accessToken: string,
  spreadsheetId: string
): Promise<SpreadsheetMetadata> {
  const res = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
      spreadsheetId
    )}?fields=spreadsheetId,spreadsheetUrl,properties.title,sheets.properties(sheetId,title)`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    }
  );

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err?.error?.message || `無法讀取試算表結構 (${res.status})`);
  }

  const data = await res.json();
  return {
    spreadsheetId: data.spreadsheetId,
    title: data.properties?.title || '未命名試算表',
    spreadsheetUrl: data.spreadsheetUrl,
    sheets: (data.sheets || []).map((s: { properties: { sheetId: number; title: string } }) => ({
      sheetId: s.properties.sheetId,
      title: s.properties.title,
    })),
  };
}

export function formatRange(sheetTitle: string, a1: string): string {
  const escaped = sheetTitle.replace(/'/g, "''");
  return `'${escaped}'!${a1}`;
}

export async function readFullSheetGrid(
  accessToken: string,
  spreadsheetId: string,
  sheetTitle: string
): Promise<string[][]> {
  const range = formatRange(sheetTitle, 'A1:ZZ1000');
  const res = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
      spreadsheetId
    )}/values/${encodeURIComponent(range)}`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    }
  );

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err?.error?.message || `無法讀取工作表資料 (${res.status})`);
  }

  const data = await res.json();
  return (data.values as string[][]) || [];
}

export async function getSheetPreview(
  accessToken: string,
  spreadsheetId: string,
  sheetTitle: string
): Promise<string[][]> {
  const range = formatRange(sheetTitle, 'A1:J10');
  const res = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
      spreadsheetId
    )}/values/${encodeURIComponent(range)}`,
    {
      headers: {
        Authorization: `Bearer ${accessToken}`,
      },
    }
  );

  if (!res.ok) {
    return [];
  }

  const data = await res.json();
  return data.values || [];
}

export async function createSpreadsheet(
  accessToken: string,
  title: string
): Promise<SpreadsheetMetadata> {
  const createRes = await fetch('https://sheets.googleapis.com/v4/spreadsheets', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      properties: {
        title: title.trim() || 'QR Code 報到紀錄',
      },
      sheets: [
        {
          properties: {
            title: '報到紀錄',
          },
        },
      ],
    }),
  });

  if (!createRes.ok) {
    const err = await createRes.json().catch(() => ({}));
    throw new Error(err?.error?.message || `建立試算表失敗 (${createRes.status})`);
  }

  const created = await createRes.json();
  const spreadsheetId = created.spreadsheetId as string;
  const firstSheetTitle = created.sheets?.[0]?.properties?.title || '報到紀錄';

  await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
      spreadsheetId
    )}/values/${encodeURIComponent(formatRange(firstSheetTitle, 'A1:C1'))}?valueInputOption=RAW`,
    {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        values: [['報到編號', '報到姓名', '報到時間']],
      }),
    }
  );

  return {
    spreadsheetId,
    title: created.properties?.title || title,
    spreadsheetUrl: created.spreadsheetUrl,
    sheets: [
      {
        sheetId: created.sheets?.[0]?.properties?.sheetId ?? 0,
        title: firstSheetTitle,
      },
    ],
  };
}

export function letterToColumnIndex(letter: string): number {
  const clean = letter.trim().toUpperCase();
  if (!/^[A-Z]+$/.test(clean)) return -1;
  let col = 0;
  for (let i = 0; i < clean.length; i++) {
    col = col * 26 + (clean.charCodeAt(i) - 64);
  }
  return col - 1;
}

function getTrimmedRowLength(row: string[]): number {
  let len = row.length;
  while (len > 0 && !(row[len - 1] || '').trim()) {
    len--;
  }
  return len;
}

function findFirstEmptyCellInRow(row: string[], startCol: number): number {
  let col = Math.max(0, startCol);
  while (col < row.length && (row[col] || '').trim() !== '') {
    col++;
  }
  return col;
}

function findVerticalStartColumn(
  grid: string[][],
  fixedColumnLetter?: string
): number {
  if (fixedColumnLetter) {
    const idx = letterToColumnIndex(fixedColumnLetter);
    if (idx >= 0) return idx;
  }

  const row0 = grid[0] || [];
  const existingCheckInCol = row0.findIndex((c) => (c || '').trim() === '報到編號');
  if (existingCheckInCol !== -1) {
    return existingCheckInCol;
  }

  // If A1..B1/C1 look like a standard empty check-in table (headers only, row 2 empty), write directly under A2:C2
  const r1 = grid[1] || [];
  if (
    getTrimmedRowLength(row0) >= 2 &&
    getTrimmedRowLength(row0) <= 3 &&
    /編號|學號|工號|代碼|id|code/i.test((row0[0] || '').trim()) &&
    /姓名|名字|name/i.test((row0[1] || '').trim()) &&
    getTrimmedRowLength(r1) === 0
  ) {
    return 0;
  }

  // Determine used columns across active top 50 rows (avoids stray formatting/checkboxes at row 999/1000)
  let maxTopCols = 0;
  const sampleLimit = Math.min(grid.length, 50);
  for (let r = 0; r < sampleLimit; r++) {
    const len = getTrimmedRowLength(grid[r] || []);
    if (len > maxTopCols) maxTopCols = len;
  }
  return maxTopCols;
}

function findFirstEmptyVerticalRow(
  grid: string[][],
  startCol: number,
  startFromRowZeroBased: number
): number {
  let r = startFromRowZeroBased;
  while (r < grid.length) {
    const row = grid[r] || [];
    const c1 = (row[startCol] || '').trim();
    const c2 = (row[startCol + 1] || '').trim();
    const c3 = (row[startCol + 2] || '').trim();
    if (!c1 && !c2 && !c3) {
      return r + 1; // 1-based row number
    }
    r++;
  }
  return r + 1;
}

function findFirstEmptyHorizontalColumn(
  grid: string[][],
  fixedColumnLetter?: string
): number {
  let col = 0;
  if (fixedColumnLetter) {
    const idx = letterToColumnIndex(fixedColumnLetter);
    if (idx >= 0) col = idx;
  }
  const r0 = grid[0] || [];
  const r1 = grid[1] || [];
  const r2 = grid[2] || [];
  while (
    (r0[col] || '').trim() !== '' ||
    (r1[col] || '').trim() !== '' ||
    (r2[col] || '').trim() !== ''
  ) {
    col++;
  }
  return col;
}

export interface CheckInWriteItem {
  personId: string;
  personName: string;
  timestamp: string;
}

export function stripYearAndSeconds(timestamp: string): string {
  const trimmed = timestamp.trim();
  const match = trimmed.match(
    /^\d{4}[/-](\d{1,2})[/-](\d{1,2})[\sT]+(\d{1,2}):(\d{2})(?::\d{2})?$/
  );
  if (match) {
    const mm = match[1].padStart(2, '0');
    const dd = match[2].padStart(2, '0');
    const hh = match[3].padStart(2, '0');
    const min = match[4].padStart(2, '0');
    return `${mm}/${dd} ${hh}:${min}`;
  }
  return trimmed;
}

export interface WritePlanPreview {
  targetRange: string;
  description: string;
}

export function computeWritePlan(
  grid: string[][],
  sheetTitle: string,
  mode: SheetWriteMode,
  itemCount: number,
  firstItemId?: string,
  fixedColumnLetter?: string
): WritePlanPreview {
  if (mode === 'next_column_horizontal') {
    const nextCol = findFirstEmptyHorizontalColumn(grid, fixedColumnLetter);
    const startColLetter = columnIndexToLetter(nextCol);
    const endColLetter = columnIndexToLetter(nextCol + Math.max(itemCount, 1) - 1);
    const range =
      itemCount <= 1
        ? formatRange(sheetTitle, `${startColLetter}1:${startColLetter}3`)
        : formatRange(sheetTitle, `${startColLetter}1:${endColLetter}3`);
    return {
      targetRange: range,
      description: `每筆依序寫入右側下一空白直欄（${startColLetter} 欄起，第 1 列編號、第 2 列姓名、第 3 列時間）`,
    };
  }

  if (mode === 'roster_row_next_cell') {
    const { roster, idCol, nameCol } = extractRosterFromGrid(grid);
    const minWriteCol = fixedColumnLetter
      ? Math.max(0, letterToColumnIndex(fixedColumnLetter))
      : Math.max(idCol, nameCol) + 1;

    if (firstItemId) {
      const match = roster.get(firstItemId);
      if (match) {
        const row = grid[match.rowNumber - 1] || [];
        const nextCol = findFirstEmptyCellInRow(row, minWriteCol);
        const colLetter = columnIndexToLetter(nextCol);
        return {
          targetRange: formatRange(sheetTitle, `${colLetter}${match.rowNumber}`),
          description: `已找到編號「${firstItemId}」（第 ${match.rowNumber} 列），將依序寫入該列下一空白格 ${colLetter}${match.rowNumber}`,
        };
      }
    }
    return {
      targetRange: `${sheetTitle}（依編號對應名單列右側下一空白格）`,
      description: '依 QR Code 編號在名單中尋找對應列，並將時間寫入該列右側第一個空白儲存格',
    };
  }

  // Default: next_column_vertical
  const startCol = findVerticalStartColumn(grid, fixedColumnLetter);
  const c1 = columnIndexToLetter(startCol);
  const c3 = columnIndexToLetter(startCol + 2);
  const row0 = grid[0] || [];
  const hasBlockHeader = (row0[startCol] || '').trim() !== '';
  const hasDataInCol = grid.some(
    (row) =>
      (row[startCol] || '').trim() !== '' ||
      (row[startCol + 1] || '').trim() !== '' ||
      (row[startCol + 2] || '').trim() !== ''
  );

  if (hasBlockHeader || hasDataInCol) {
    const startRow = findFirstEmptyVerticalRow(grid, startCol, hasBlockHeader ? 1 : 0);
    const endRow = startRow + Math.max(itemCount, 1) - 1;
    return {
      targetRange: formatRange(sheetTitle, `${c1}${startRow}:${c3}${endRow}`),
      description: `依序寫入「${c1}～${c3}」欄的第一個空白列（編號 / 姓名 / 時間）`,
    };
  }

  const endRow = 1 + Math.max(itemCount, 1);
  return {
    targetRange: formatRange(sheetTitle, `${c1}1:${c3}${endRow}`),
    description:
      startCol === 0
        ? `工作表目前為空白，將從 ${c1}1:${c3}1 建立標題並依序寫入編號、姓名與時間`
        : `在現有欄位右側的下一空白欄（${c1}～${c3} 欄）建立標題並依序往下寫入編號、姓名與時間`,
  };
}

async function putSheetValues(
  accessToken: string,
  spreadsheetId: string,
  range: string,
  values: string[][],
  majorDimension: 'ROWS' | 'COLUMNS' = 'ROWS'
): Promise<void> {
  const res = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(
      spreadsheetId
    )}/values/${encodeURIComponent(range)}?valueInputOption=RAW`,
    {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        majorDimension,
        values,
      }),
    }
  );

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err?.error?.message || `寫入試算表失敗 (${res.status})`);
  }
}

export async function writeCheckInsToSheet(
  accessToken: string,
  spreadsheetId: string,
  sheetTitle: string,
  mode: SheetWriteMode,
  items: CheckInWriteItem[],
  fixedColumnLetter?: string
): Promise<{ targetRange: string }> {
  if (items.length === 0) {
    return { targetRange: '' };
  }

  const grid = await readFullSheetGrid(accessToken, spreadsheetId, sheetTitle);

  if (mode === 'next_column_horizontal') {
    const nextCol = findFirstEmptyHorizontalColumn(grid, fixedColumnLetter);
    const startColLetter = columnIndexToLetter(nextCol);
    const endColLetter = columnIndexToLetter(nextCol + items.length - 1);
    const range = formatRange(sheetTitle, `${startColLetter}1:${endColLetter}3`);
    const columnValues = items.map((item) => [
      item.personId,
      item.personName || '—',
      stripYearAndSeconds(item.timestamp),
    ]);
    await putSheetValues(accessToken, spreadsheetId, range, columnValues, 'COLUMNS');
    return { targetRange: range };
  }

  if (mode === 'roster_row_next_cell') {
    const { roster, idCol, nameCol } = extractRosterFromGrid(grid);
    const minWriteCol = fixedColumnLetter
      ? Math.max(0, letterToColumnIndex(fixedColumnLetter))
      : Math.max(idCol, nameCol) + 1;
    const fallbackItems: CheckInWriteItem[] = [];
    const writtenCells: string[] = [];

    for (const item of items) {
      const cleanTime = stripYearAndSeconds(item.timestamp);
      const match = roster.get(item.personId);
      if (match) {
        const rowIdx = match.rowNumber - 1;
        const row = grid[rowIdx] || [];
        const nextCol = findFirstEmptyCellInRow(row, minWriteCol);
        const colLetter = columnIndexToLetter(nextCol);
        const cellRef = formatRange(sheetTitle, `${colLetter}${match.rowNumber}`);
        await putSheetValues(
          accessToken,
          spreadsheetId,
          cellRef,
          [[cleanTime]],
          'ROWS'
        );
        while (row.length <= nextCol) row.push('');
        row[nextCol] = cleanTime;
        grid[rowIdx] = row;
        writtenCells.push(cellRef);
      } else {
        fallbackItems.push(item);
      }
    }

    if (fallbackItems.length > 0) {
      const startCol = findVerticalStartColumn(grid, fixedColumnLetter);
      const row0 = grid[0] || [];
      const hasHeader = (row0[startCol] || '').trim() !== '';
      const startRow = hasHeader ? findFirstEmptyVerticalRow(grid, startCol, 1) : 1;
      const c1 = columnIndexToLetter(startCol);
      const c3 = columnIndexToLetter(startCol + 2);
      const endRow = hasHeader ? startRow + fallbackItems.length - 1 : 1 + fallbackItems.length;
      const range = formatRange(sheetTitle, `${c1}${startRow}:${c3}${endRow}`);
      const values = hasHeader
        ? fallbackItems.map((i) => [
            i.personId,
            i.personName || '—',
            stripYearAndSeconds(i.timestamp),
          ])
        : [
            ['報到編號', '報到姓名', '報到時間'],
            ...fallbackItems.map((i) => [
              i.personId,
              i.personName || '—',
              stripYearAndSeconds(i.timestamp),
            ]),
          ];
      await putSheetValues(accessToken, spreadsheetId, range, values, 'ROWS');
      writtenCells.push(range);
    }

    return { targetRange: writtenCells.join(', ') };
  }

  // Default: 'next_column_vertical'
  const startCol = findVerticalStartColumn(grid, fixedColumnLetter);
  const c1 = columnIndexToLetter(startCol);
  const c3 = columnIndexToLetter(startCol + 2);
  const row0 = grid[0] || [];
  const hasBlockHeader = (row0[startCol] || '').trim() !== '';
  const hasDataInCol = grid.some(
    (row) =>
      (row[startCol] || '').trim() !== '' ||
      (row[startCol + 1] || '').trim() !== '' ||
      (row[startCol + 2] || '').trim() !== ''
  );

  if (hasBlockHeader || hasDataInCol) {
    const startRow = findFirstEmptyVerticalRow(grid, startCol, hasBlockHeader ? 1 : 0);
    const endRow = startRow + items.length - 1;
    const range = formatRange(sheetTitle, `${c1}${startRow}:${c3}${endRow}`);
    const values = items.map((i) => [
      i.personId,
      i.personName || '—',
      stripYearAndSeconds(i.timestamp),
    ]);
    await putSheetValues(accessToken, spreadsheetId, range, values, 'ROWS');
    return { targetRange: range };
  } else {
    const endRow = 1 + items.length;
    const range = formatRange(sheetTitle, `${c1}1:${c3}${endRow}`);
    const values = [
      ['報到編號', '報到姓名', '報到時間'],
      ...items.map((i) => [
        i.personId,
        i.personName || '—',
        stripYearAndSeconds(i.timestamp),
      ]),
    ];
    await putSheetValues(accessToken, spreadsheetId, range, values, 'ROWS');
    return { targetRange: range };
  }
}
