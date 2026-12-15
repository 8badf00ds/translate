/* ExcelTranslator Web - ExcelJS workbook worker.
 * Keeps workbook parsing and writing off the UI thread so large workbooks
 * cannot freeze the browser tab. All translation stays on the main thread.
 */
"use strict";
importScripts("./vendor/exceljs.min.js");

let workbook = null;

function getCellInfo(value) {
  if (typeof value === "string") {
    return value.startsWith("=") ? null : { kind: "string", text: value };
  }
  if (value && typeof value === "object") {
    if (Array.isArray(value.richText)) {
      const text = value.richText
        .map((run) => (run && typeof run.text === "string" ? run.text : ""))
        .join("");
      if (text && !text.startsWith("=")) return { kind: "richText", text };
      return null;
    }
    if (typeof value.text === "string" && typeof value.hyperlink === "string") {
      if (value.text.startsWith("=")) return null;
      return { kind: "link", text: value.text };
    }
  }
  return null;
}

function setCellValue(cell, kind, text) {
  if (kind === "richText") {
    // Flatten rich text to one translated string; cell-level style is preserved.
    cell.value = text;
    return;
  }
  if (kind === "link") {
    const original = cell.value;
    cell.value = original && typeof original === "object"
      ? { ...original, text }
      : { text, hyperlink: "" };
    return;
  }
  cell.value = text;
}

self.onmessage = async (event) => {
  const data = event.data || {};
  const id = data.id;
  try {
    if (data.type === "load") {
      workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(data.buffer);
      const cells = [];
      workbook.worksheets.forEach((worksheet) => {
        worksheet.eachRow({ includeEmpty: false }, (row) => {
          row.eachCell({ includeEmpty: false }, (cell) => {
            const info = getCellInfo(cell.value);
            if (!info) return;
            const column = String(cell.address || "").replace(/[$\d]/g, "");
            if (!column) return;
            cells.push({
              sheet: worksheet.name,
              row: row.number,
              col: column,
              kind: info.kind,
              text: info.text,
            });
          });
        });
      });
      self.postMessage({ id, type: "loaded", cells });
      return;
    }
    if (data.type === "finish") {
      if (!workbook) throw new Error("工作簿尚未加载");
      for (const item of data.updates || []) {
        const worksheet = workbook.getWorksheet(item.sheet);
        if (!worksheet) continue;
        const cell = worksheet.getCell(`${item.col}${item.row}`);
        setCellValue(cell, item.kind, item.text);
      }
      const output = await workbook.xlsx.writeBuffer();
      const buffer = output instanceof ArrayBuffer
        ? output
        : output.buffer.slice(output.byteOffset, output.byteOffset + output.byteLength);
      workbook = null;
      self.postMessage({ id, type: "written", buffer }, [buffer]);
      return;
    }
    throw new Error(`未知任务: ${data.type}`);
  } catch (error) {
    self.postMessage({
      id,
      type: "error",
      message: error && error.message ? error.message : String(error),
      stack: error && error.stack ? error.stack : "",
    });
  }
};
