import { detectHeaderRow, getCell, usedRange } from "./model.ts";
import type { Sheet, Workbook, WorkbookFileRecord } from "./types.ts";

export type PendingImport = {
  fileName: string;
  contentHash: string;
  sheets: Sheet[];
};

function normalizedText(value: unknown) {
  return String(value ?? "").trim().toLowerCase();
}

function sheetContentKey(sheet: Sheet): string | null {
  const cells = Object.entries(sheet.cells)
    .filter(([, cell]) => cell.v !== undefined && cell.v !== null || cell.f)
    .sort(([left], [right]) => left.localeCompare(right))
    .map(([address, cell]) => [address, cell.v ?? null, cell.f ?? null]);
  return cells.length ? JSON.stringify(cells) : null;
}

function rowEntries(sheet: Sheet): Array<{ headers: string; values: string }> {
  const used = usedRange(sheet);
  if (!used) return [];
  const headerRow = Math.max(0, Math.min(used.r2, detectHeaderRow(sheet) - 1));
  const headers = JSON.stringify(
    Array.from({ length: used.c2 - used.c1 + 1 }, (_, index) =>
      normalizedText(getCell(sheet, headerRow, used.c1 + index)?.v),
    ),
  );
  const rows: Array<{ headers: string; values: string }> = [];
  for (let row = headerRow + 1; row <= used.r2; row++) {
    const values = Array.from({ length: used.c2 - used.c1 + 1 }, (_, index) => {
      const cell = getCell(sheet, row, used.c1 + index);
      return cell?.f ? `formula:${cell.f}` : normalizedText(cell?.v);
    });
    if (values.every((value) => !value)) continue;
    rows.push({ headers, values: JSON.stringify(values) });
  }
  return rows;
}

export function findImportDuplicates(
  workbook: Workbook,
  imports: PendingImport[],
  existingFiles: WorkbookFileRecord[],
): string[] {
  const issues: string[] = [];
  const knownFileHashes = new Set(
    existingFiles.flatMap((file) => file.contentHash ? [file.contentHash] : []),
  );
  const knownSheetNames = new Set(
    workbook.sheets
      .filter((sheet) => !(workbook.sheets.length === 1 && Object.keys(sheet.cells).length === 0))
      .map((sheet) => sheet.name.trim().toLowerCase()),
  );
  const knownSheetContents = new Map<string, string>();
  const knownRows = new Set<string>();

  for (const sheet of workbook.sheets) {
    const contentKey = sheetContentKey(sheet);
    if (contentKey) knownSheetContents.set(contentKey, sheet.name);
    for (const row of rowEntries(sheet)) knownRows.add(`${row.headers}:${row.values}`);
  }

  for (const item of imports) {
    if (knownFileHashes.has(item.contentHash)) {
      issues.push(`"${item.fileName}" has already been imported with identical file contents.`);
    }
    knownFileHashes.add(item.contentHash);

    for (const sheet of item.sheets) {
      const normalizedName = sheet.name.trim().toLowerCase();
      if (knownSheetNames.has(normalizedName)) {
        issues.push(`A sheet named "${sheet.name}" already exists.`);
      }
      knownSheetNames.add(normalizedName);

      const contentKey = sheetContentKey(sheet);
      if (contentKey && knownSheetContents.has(contentKey)) {
        issues.push(`"${sheet.name}" has the same cell data as "${knownSheetContents.get(contentKey)}".`);
      } else if (contentKey) {
        knownSheetContents.set(contentKey, sheet.name);
      }

      let duplicateRows = 0;
      for (const row of rowEntries(sheet)) {
        const key = `${row.headers}:${row.values}`;
        if (knownRows.has(key)) duplicateRows++;
        knownRows.add(key);
      }
      if (duplicateRows) {
        issues.push(
          `"${sheet.name}" contains ${duplicateRows} duplicate data row${duplicateRows === 1 ? "" : "s"} already present in the workbook or this import.`,
        );
      }
    }
  }

  return issues;
}

export async function hashFileContent(file: File): Promise<string> {
  if (!globalThis.crypto?.subtle) {
    throw new Error("This browser cannot check duplicate files securely. Try a current browser over HTTPS.");
  }
  const digest = await globalThis.crypto.subtle.digest("SHA-256", await file.arrayBuffer());
  return Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, "0")).join("");
}
