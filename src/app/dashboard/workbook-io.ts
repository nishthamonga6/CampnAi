"use client";

import Papa from "papaparse";
import { createCalculator, isFormulaError } from "@/lib/workbook/formula";
import type { Sheet, Workbook } from "@/lib/workbook/types";
export { gzipJson } from "@/lib/gzip-json";

export const MAX_IMPORT_BYTES = 10 * 1024 * 1024;

function getValueFor(workbook: Workbook) {
  const calc = createCalculator(workbook);
  return (sheetId: string, row: number, col: number) => {
    const value = calc.getValue(sheetId, row, col);
    return isFormulaError(value) ? value.error : value;
  };
}

function download(data: BlobPart, type: string, fileName: string) {
  const url = URL.createObjectURL(new Blob([data], { type }));
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

function safeFileName(name: string) {
  return name.replace(/[^\w\- ]+/g, "").trim().replace(/\s+/g, "-") || "campnai";
}

export async function downloadXlsx(workbook: Workbook, fileName = workbook.name) {
  const { exportWorkbookToXlsx } = await import("@/lib/workbook/xlsx-io");
  const buffer = await exportWorkbookToXlsx(workbook, getValueFor(workbook));
  download(buffer, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", `${safeFileName(fileName)}.xlsx`);
}

export async function downloadCsv(workbook: Workbook, sheet: Sheet) {
  const { exportSheetToCsv } = await import("@/lib/workbook/xlsx-io");
  const csv = exportSheetToCsv(sheet, getValueFor(workbook));
  download(`﻿${csv}`, "text/csv;charset=utf-8", `${safeFileName(sheet.name)}.csv`);
}

export async function downloadWorkbookCsvZip(workbook: Workbook, fileName = workbook.name) {
  const { exportWorkbookToCsvZip } = await import("@/lib/workbook/xlsx-io");
  const buffer = await exportWorkbookToCsvZip(workbook, getValueFor(workbook));
  download(buffer, "application/zip", `${safeFileName(fileName)}-sheets.zip`);
}

function parseCsvFile(file: File): Promise<string[][]> {
  return new Promise((resolve, reject) => {
    Papa.parse<string[]>(file, {
      skipEmptyLines: "greedy",
      worker: true,
      complete: (result) => resolve(result.data),
      error: (error) => reject(error),
    });
  });
}

/** Reads a CSV or Excel file into sheets (not yet added to the workbook). */
export async function readSpreadsheetFile(file: File): Promise<Sheet[]> {
  const lower = file.name.toLowerCase();
  if (file.size > MAX_IMPORT_BYTES) throw new Error("This file is larger than 10 MB. Choose a smaller file.");
  const { csvToSheet, importXlsx } = await import("@/lib/workbook/xlsx-io");
  if (lower.endsWith(".csv") || file.type === "text/csv") {
    const rows = await parseCsvFile(file);
    if (!rows.length) throw new Error("The CSV file is empty.");
    return [csvToSheet(file.name.replace(/\.csv$/i, "").slice(0, 60), rows)];
  }
  if (lower.endsWith(".xlsx") || lower.endsWith(".xlsm")) {
    const sheets = await importXlsx(await file.arrayBuffer());
    if (!sheets.length) throw new Error("No worksheets were found in this file.");
    return sheets;
  }
  if (lower.endsWith(".xls")) throw new Error("Old .xls files are not supported. Save it as .xlsx in Excel and upload again.");
  throw new Error("Choose a CSV or Excel (.xlsx) file.");
}

/** Shrinks an image so it fits the request limit, returning base64 without the data: prefix. */
export async function prepareImage(file: File): Promise<{ mediaType: "image/jpeg" | "image/png"; data: string; name: string }> {
  if (!/^image\/(png|jpeg|webp|gif)$/.test(file.type)) throw new Error("Attach a PNG, JPEG, WebP or GIF image.");
  if (file.size > 15 * 1024 * 1024) throw new Error("This image is larger than 15 MB.");
  const bitmap = await createImageBitmap(file);
  const scale = Math.min(1, 1568 / Math.max(bitmap.width, bitmap.height));
  const canvas = document.createElement("canvas");
  canvas.width = Math.max(1, Math.round(bitmap.width * scale));
  canvas.height = Math.max(1, Math.round(bitmap.height * scale));
  const context = canvas.getContext("2d");
  if (!context) throw new Error("This browser cannot process images.");
  context.fillStyle = "#ffffff";
  context.fillRect(0, 0, canvas.width, canvas.height);
  context.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
  bitmap.close();
  // PNG keeps screenshots crisp; fall back to JPEG when it is too large.
  let mediaType: "image/png" | "image/jpeg" = "image/png";
  let dataUrl = canvas.toDataURL("image/png");
  if (dataUrl.length > 2_600_000) {
    mediaType = "image/jpeg";
    dataUrl = canvas.toDataURL("image/jpeg", 0.85);
  }
  const data = dataUrl.slice(dataUrl.indexOf(",") + 1);
  if (data.length > 2_900_000) throw new Error("This image is too large even after compression. Crop it and try again.");
  return { mediaType, data, name: file.name.slice(0, 100) };
}
