import { createSheet } from "./model.ts";
import type { Sheet, Workbook } from "./types.ts";

export function mergeSharedFileSheets(
  personal: Workbook,
  shared: Workbook | null,
  sharedSheetIds: ReadonlySet<string>,
): Workbook {
  if (!shared) return personal;
  const personalSheets = personal.sheets.filter((sheet) => !sharedSheetIds.has(sheet.id));
  const retainedPersonalSheets = personalSheets;
  const takenNames = new Set(retainedPersonalSheets.map((sheet) => sheet.name.trim().toLowerCase()));
  const sharedSheets = shared.sheets
    .filter((sheet) => sharedSheetIds.has(sheet.id))
    .map((sheet) => {
      let name = sheet.name;
      if (takenNames.has(name.trim().toLowerCase())) {
        const baseName = `${sheet.name} (Main)`;
        name = baseName;
        for (let suffix = 2; takenNames.has(name.trim().toLowerCase()); suffix++) {
          name = `${baseName} ${suffix}`;
        }
      }
      takenNames.add(name.trim().toLowerCase());
      return name === sheet.name ? sheet : { ...sheet, name };
    });
  const sheets = [...retainedPersonalSheets, ...sharedSheets];
  if (!sheets.length) return personal;

  const activeSheetId = sheets.some((sheet) => sheet.id === personal.activeSheetId)
    ? personal.activeSheetId
    : sheets.find((sheet) => sharedSheetIds.has(sheet.id))?.id ?? sheets[0].id;
  return { ...personal, sheets, activeSheetId };
}

export function canonicalizeSharedSheetNames(
  draft: Workbook,
  baseline: Workbook,
  displayNames: ReadonlyMap<string, string>,
): Workbook {
  const canonicalNames = new Map(baseline.sheets.map((sheet) => [sheet.id, sheet.name]));
  return {
    ...draft,
    sheets: draft.sheets.map((sheet) => {
      const displayedName = displayNames.get(sheet.id);
      const canonicalName = canonicalNames.get(sheet.id);
      return displayedName && canonicalName && sheet.name === displayedName && canonicalName !== displayedName
        ? { ...sheet, name: canonicalName }
        : sheet;
    }),
  };
}

export function removeSharedFileSheets(workbook: Workbook, sharedSheetIds: ReadonlySet<string>): Workbook {
  const sheets = workbook.sheets.filter((sheet) => !sharedSheetIds.has(sheet.id));
  if (sheets.length) {
    return {
      ...workbook,
      sheets,
      activeSheetId: sheets.some((sheet) => sheet.id === workbook.activeSheetId)
        ? workbook.activeSheetId
        : sheets[0].id,
    };
  }

  const sheet = workbook.sheets.find((item) => sharedSheetIds.has(item.id));
  if (!sheet) return workbook;
  const emptyPersonalSheet: Sheet = {
    ...sheet,
    id: crypto.randomUUID(),
    name: "Sheet1",
    cells: {},
    colWidths: {},
    rowHeights: {},
    columnStyles: {},
    merges: [],
    freeze: { rows: 0, cols: 0 },
    conditionalFormats: [],
    validations: [],
    filter: null,
    banding: null,
  };
  return { ...workbook, sheets: [emptyPersonalSheet], activeSheetId: emptyPersonalSheet.id };
}

export function changedSharedSheetIds(
  baseline: Workbook,
  draft: Workbook,
  sharedSheetIds: ReadonlySet<string>,
): string[] {
  const baselineSheets = new Map(baseline.sheets.map((sheet) => [sheet.id, sheet]));
  const draftSheets = new Map(draft.sheets.map((sheet) => [sheet.id, sheet]));
  return [...sharedSheetIds].filter((id) => {
    const before = baselineSheets.get(id);
    const after = draftSheets.get(id);
    return before !== after && (!before || !after || JSON.stringify(before) !== JSON.stringify(after));
  });
}

export function applySharedSheetUpdates(
  base: Workbook,
  draft: Workbook,
  changedIds: readonly string[],
): Workbook {
  const changed = new Set(changedIds);
  const draftSheets = new Map(draft.sheets.map((sheet) => [sheet.id, sheet]));
  const sheets = base.sheets
    .filter((sheet) => !changed.has(sheet.id) || draftSheets.has(sheet.id))
    .map((sheet) => changed.has(sheet.id) ? draftSheets.get(sheet.id)! : sheet);
  const existingIds = new Set(sheets.map((sheet) => sheet.id));
  for (const id of changedIds) {
    const sheet = draftSheets.get(id);
    if (sheet && !existingIds.has(id)) sheets.push(sheet);
  }
  if (!sheets.length) sheets.push(createSheet(crypto.randomUUID(), "Sheet1"));
  const activeSheetId = sheets.some((sheet) => sheet.id === base.activeSheetId)
    ? base.activeSheetId
    : sheets[0]?.id ?? "";
  return { ...base, sheets, activeSheetId, updatedAt: draft.updatedAt };
}

function serializedSheet(workbook: Workbook, id: string) {
  const sheet = workbook.sheets.find((item) => item.id === id);
  return sheet ? JSON.stringify(sheet) : null;
}

export function conflictingSharedSheetIds(
  baseline: Workbook,
  latest: Workbook,
  draft: Workbook,
  changedIds: readonly string[],
): string[] {
  return changedIds.filter((id) => {
    const baselineValue = serializedSheet(baseline, id);
    const latestValue = serializedSheet(latest, id);
    const draftValue = serializedSheet(draft, id);
    return latestValue !== baselineValue && latestValue !== draftValue;
  });
}
