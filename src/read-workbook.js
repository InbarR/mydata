import * as XLSX from "xlsx";

export function readWorkbook(data, filename) {
  const options = { type: "array", cellDates: true };
  if (/\.csv$/i.test(filename)) {
    // SheetJS otherwise interprets unmarked UTF-8 as a legacy code page.
    // Do not force UTF-8 for non-UTF-8 files; retain its existing fallback.
    try {
      new TextDecoder("utf-8", { fatal: true }).decode(data);
      options.codepage = 65001;
    } catch {
      // An invalid UTF-8 sequence may indicate a legacy or UTF-16 CSV.
    }
  }
  return XLSX.read(data, options);
}
