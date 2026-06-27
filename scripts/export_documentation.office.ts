function main(workbook: ExcelScript.Workbook) {
  const docs = workbook.getWorksheet("Documentation");
  const protection = docs.getProtection();
  const wasProtected = protection.getProtected();

  if (wasProtected) {
    protection.unprotect();
  }

  try {
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);

    const markdownRange = workbook.getNamedItem("DOC_MarkdownOutputCell").getRange();
    const bufferRange = workbook.getNamedItem("DOC_ExportBuffer").getRange();
    const statusRange = workbook.getNamedItem("DOC_ExportStatus").getRange();
    const markdown = String(markdownRange.getValue() ?? "");
    const output = markdown.trim() || "# API Documentation\n\nWaiting for documented functions.";

    bufferRange.setValue(output);
    statusRange.setValue(`Markdown ready ${new Date().toISOString()}`);
    bufferRange.select();
  } finally {
    if (wasProtected) {
      protection.protect();
    }
  }
}
