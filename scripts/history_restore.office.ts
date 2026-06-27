function unescapeSnapshotValue(value: string): string {
  return value
    .replace(/%0A/g, "\n")
    .replace(/%0D/g, "\r")
    .replace(/%7C/g, "|");
}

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

function latestOrSelectedSnapshot(
  archiveValues: (string | number | boolean)[][],
  selectedSnapshotId: string,
): (string | number | boolean)[] | undefined {
  let latest: (string | number | boolean)[] | undefined;
  for (const row of archiveValues) {
    const snapshotId = String(row[1] ?? "").trim();
    if (snapshotId === "") {
      continue;
    }
    latest = row;
    if (selectedSnapshotId !== "" && snapshotId === selectedSnapshotId) {
      return row;
    }
  }
  return latest;
}

function expandCodeSnapshot(snapshotText: string, rowCount: number): string[][] {
  const output = Array.from({ length: rowCount }, () => [""]);
  if (snapshotText.trim() === "") {
    return output;
  }

  for (const rawPair of snapshotText.split("\n")) {
    const separatorIndex = rawPair.indexOf(":");
    if (separatorIndex < 0) {
      continue;
    }

    const lineNumber = Number(rawPair.slice(0, separatorIndex));
    if (!lineNumber || Number.isNaN(lineNumber) || lineNumber < 1 || lineNumber > rowCount) {
      continue;
    }

    output[lineNumber - 1][0] = unescapeSnapshotValue(rawPair.slice(separatorIndex + 1));
  }
  return output;
}

function main(workbook: ExcelScript.Workbook) {
  const history = workbook.getWorksheet("History_Archive");
  const editor = workbook.getWorksheet("Editor_UI");
  const historyProtection = history.getProtection();
  const editorProtection = editor.getProtection();
  const historyWasProtected = historyProtection.getProtected();
  const editorWasProtected = editorProtection.getProtected();

  if (historyWasProtected) {
    historyProtection.unprotect();
  }
  if (editorWasProtected) {
    editorProtection.unprotect();
  }

  try {
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);

    const archiveRange = workbook.getNamedItem("HST_ArchiveTable").getRange();
    const archiveValues = archiveRange.getValues() as (string | number | boolean)[][];
    const selectedSnapshotId = String(workbook.getNamedItem("HST_SelectedSnapshotID").getRange().getValue() ?? "").trim();
    const statusRange = workbook.getNamedItem("HST_ActionStatus").getRange();
    const sourceRange = workbook.getNamedItem("UI_SourceRange").getRange();
    const selected = latestOrSelectedSnapshot(archiveValues, selectedSnapshotId);

    if (!selected) {
      statusRange.setValue("No snapshots are available to restore.");
      return;
    }

    const snapshotId = String(selected[1] ?? "");
    const snapshotText = String(selected[2] ?? "");
    const restoredValues = expandCodeSnapshot(snapshotText, sourceRange.getRowCount());
    const unsafeIndex = restoredValues.findIndex((row) => !isSafeText(String(row[0] ?? "")));
    if (unsafeIndex >= 0) {
      statusRange.setValue(`Restore blocked: unsafe content on line ${unsafeIndex + 1}.`);
      return;
    }
    sourceRange.setValues(restoredValues);
    workbook.getNamedItem("HST_SelectedSnapshotID").getRange().setValue(snapshotId);
    statusRange.setValue(`Snapshot ${snapshotId} restored to Editor_UI.`);
    sourceRange.getCell(0, 0).select();
  } finally {
    if (editorWasProtected) {
      editorProtection.protect();
    }
    if (historyWasProtected) {
      historyProtection.protect();
    }
  }
}
