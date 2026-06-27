function isSafeText(value: string): boolean {
  const trimmed = value.trimStart();
  const upper = value.toUpperCase();
  const blockedControl = /[\x00-\x08\x0B\x0C\x0E-\x1F]/.test(value);
  const blocked =
    blockedControl ||
    trimmed.startsWith("=") ||
    trimmed.startsWith("@") ||
    upper.includes("HYPERLINK(") ||
    upper.includes("WEBSERVICE(") ||
    upper.includes("FILTERXML(") ||
    upper.includes("DDE(") ||
    upper.includes("CMD|");
  return !blocked;
}

function firstUnsafeLine(buffer: string): number {
  const normalized = buffer.replace(/\r/g, "");
  const lines = normalized === "" ? [] : normalized.split("\n");
  const index = lines.findIndex((line) => !isSafeText(line));
  return index < 0 ? 0 : index + 1;
}

function expandImportBuffer(buffer: string, rowCount: number): string[][] {
  const normalized = buffer.replace(/\r/g, "");
  const lines = normalized === "" ? [] : normalized.split("\n");
  return Array.from({ length: rowCount }, (_, index) => [lines[index] ?? ""]);
}

function main(workbook: ExcelScript.Workbook) {
  const editor = workbook.getWorksheet("Editor_UI");
  const protection = editor.getProtection();
  const wasProtected = protection.getProtected();

  if (wasProtected) {
    protection.unprotect();
  }

  try {
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);

    const importBufferRange = workbook.getNamedItem("INT_ImportBuffer").getRange();
    const sourceRange = workbook.getNamedItem("UI_SourceRange").getRange();
    const statusRange = workbook.getNamedItem("INT_ImportStatus").getRange();
    const externalReferenceRange = workbook.getNamedItem("INT_ExternalReference").getRange();

    const buffer = String(importBufferRange.getValue() ?? "");
    const externalReference = String(externalReferenceRange.getValue() ?? "").trim();

    if (buffer.trim() === "") {
      statusRange.setValue("Paste or link external code into INT_ImportBuffer before importing.");
      importBufferRange.select();
      return;
    }

    const unsafeLine = firstUnsafeLine(buffer);
    if (unsafeLine > 0) {
      statusRange.setValue(`Import blocked: unsafe content on line ${unsafeLine}.`);
      importBufferRange.select();
      return;
    }

    const rows = expandImportBuffer(buffer, sourceRange.getRowCount());
    const importedLineCount = buffer.replace(/\r/g, "").split("\n").filter((line) => line.trim() !== "").length;
    sourceRange.setValues(rows);
    statusRange.setValue(`Imported ${importedLineCount} lines${externalReference ? ` from ${externalReference}` : ""}.`);
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);
    sourceRange.getCell(0, 0).select();
  } finally {
    if (wasProtected) {
      protection.protect();
    }
  }
}
