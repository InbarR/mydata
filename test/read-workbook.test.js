import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import * as XLSX from "xlsx";
import { readWorkbook } from "../src/read-workbook.js";

const source = readFileSync(new URL("./fixtures/localization.csv", import.meta.url));
const expected = [
  ["resource_id", "locale", "status", "translation", "context"],
  ["0007", "fr-FR", "READY", "Café", "Menu label"],
  ["7", "fr-CA", "READY", "Cafe\u0301", "Menu label"],
  ["0102", "ja-JP", "READY", "保存しました, 次へ\n続行", 'Dialog: "saved"'],
  ["0103", "ar", "READY", "تم الحفظ", "RTL text"],
  ["0104", "de-DE", "BLOCKED", "Speichern", "Needs context"],
  ["0105", "zh-CN", "READY", "已保存", "Button: ✅"]
];

function arrayBuffer(bytes) {
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
}

function rows(workbook) {
  return XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], {
    header: 1, defval: null, raw: false, blankrows: false
  });
}

test("UTF-8 CSV without a BOM retains Unicode and original leading-zero IDs", () => {
  assert.deepEqual(rows(readWorkbook(arrayBuffer(source), "localization.csv")), expected);
});

test("UTF-8 CSV with a BOM gives identical data", () => {
  const bom = Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), source]);
  assert.deepEqual(rows(readWorkbook(arrayBuffer(bom), "localization.CSV")), expected);
});

test("non-UTF-8 CSV keeps the existing legacy encoding fallback", () => {
  const legacy = Buffer.from("id,text\n1,Caf\xe9\n", "latin1");
  assert.deepEqual(rows(readWorkbook(arrayBuffer(legacy), "legacy.csv")), [
    ["id", "text"], ["1", "Café"]
  ]);
});

test("UTF-16LE CSV with BOM keeps its existing decoding", () => {
  const utf16 = Buffer.concat([
    Buffer.from([0xff, 0xfe]), Buffer.from("id,text\n1,Café\n", "utf16le")
  ]);
  assert.deepEqual(rows(readWorkbook(arrayBuffer(utf16), "unicode.csv")), [
    ["id", "text"], ["1", "Café"]
  ]);
});

test("binary XLSX import continues using the original workbook options", () => {
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([
    ["id", "label", "date"], ["0007", "Café", new Date("2026-12-06T00:00:00Z")]
  ]), "Data");
  const bytes = XLSX.write(book, { type: "array", bookType: "xlsx", cellDates: true });
  assert.deepEqual(rows(readWorkbook(bytes, "data.xlsx")),
    rows(XLSX.read(bytes, { type: "array", cellDates: true })));
});
