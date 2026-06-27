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

function main(workbook: ExcelScript.Workbook) {
  const editor = workbook.getWorksheet("Editor_UI");

  const fixIdValue = workbook.getNamedItem("FIX_SelectedFixID").getRange().getValue();
  const fixId = Number(fixIdValue);
  const decisionValue = workbook.getNamedItem("FIX_SelectedDecision").getRange().getValue();
  const decision = String(decisionValue || "Compare").trim();

  const protection = editor.getProtection();
  const wasProtected = protection.getProtected();
  if (wasProtected) {
    protection.unprotect();
  }

  try {
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);

    const resultRange = workbook.getNamedItem("FIX_SelectedResult").getRange();
    const undoRange = workbook.getNamedItem("FIX_UndoSnapshot").getRange();

    if (!fixId || Number.isNaN(fixId)) {
      resultRange.setValue("Choose a Fix_ID in G6.");
      return;
    }

    const suggestionRows = workbook.getNamedItem("FIX_SuggestionIndex").getRange().getValues();
    const selected = suggestionRows.find((row) => Number(row[1]) === fixId);
    if (!selected) {
      resultRange.setValue(`Fix ${fixId} is not available.`);
      return;
    }

    const lineNumber = Number(selected[0]);
    if (!lineNumber || Number.isNaN(lineNumber)) {
      resultRange.setValue(`Fix ${fixId} has no target line.`);
      return;
    }

    const originalText = String(selected[3] ?? "");
    const previewText = String(selected[4] ?? "");
    const sourceCell = workbook.getNamedItem("UI_SourceRange").getRange().getCell(lineNumber - 1, 0);
    const normalizedDecision = decision.toLowerCase();

    if (normalizedDecision === "compare") {
      resultRange.setValue(`${originalText} -> ${previewText}`);
      return;
    }

    if (normalizedDecision === "reject") {
      resultRange.setValue(originalText);
      return;
    }

    if (normalizedDecision === "undo") {
      if (!isSafeText(originalText)) {
        resultRange.setValue("Undo blocked: unsafe source text.");
        return;
      }
      sourceCell.setValue(originalText);
      resultRange.setValue(originalText);
      workbook.getApplication().calculate(ExcelScript.CalculationType.full);
      return;
    }

    if (!isSafeText(previewText)) {
      resultRange.setValue("Apply blocked: unsafe replacement text.");
      return;
    }

    sourceCell.setValue(previewText);
    resultRange.setValue(previewText);
    undoRange.setValue(originalText);
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);
  } finally {
    if (wasProtected) {
      protection.protect();
    }
  }
}
