function escapeSnapshotValue(value: string): string {
  return value
    .replace(/\|/g, "%7C")
    .replace(/\r/g, "%0D")
    .replace(/\n/g, "%0A");
}

function buildCodeSnapshot(values: (string | number | boolean)[][]): string {
  let lastPopulatedIndex = -1;
  for (let index = values.length - 1; index >= 0; index--) {
    const value = String(values[index][0] ?? "");
    if (value !== "") {
      lastPopulatedIndex = index;
      break;
    }
  }

  if (lastPopulatedIndex < 0) {
    return "";
  }

  const rows: string[] = [];
  for (let index = 0; index <= lastPopulatedIndex; index++) {
    rows.push(`${index + 1}:${escapeSnapshotValue(String(values[index][0] ?? ""))}`);
  }
  return rows.join("\n");
}

function safeJsonSnapshot(value: unknown): string {
  const text = String(value ?? "").trim();
  return text.startsWith("[") ? text : "[]";
}

function main(workbook: ExcelScript.Workbook) {
  const history = workbook.getWorksheet("History_Archive");
  const protection = history.getProtection();
  const wasProtected = protection.getProtected();

  if (wasProtected) {
    protection.unprotect();
  }

  try {
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);

    const sourceRange = workbook.getNamedItem("UI_SourceRange").getRange();
    const sourceValues = sourceRange.getValues() as (string | number | boolean)[][];
    const archiveRange = workbook.getNamedItem("HST_ArchiveTable").getRange();
    const archiveValues = archiveRange.getValues();
    const statusRange = workbook.getNamedItem("HST_ActionStatus").getRange();
    const selectedRange = workbook.getNamedItem("HST_SelectedSnapshotID").getRange();
    const userValue = workbook.getNamedItem("HST_CurrentUser").getRange().getValue();

    const appendIndex = archiveValues.findIndex((row) => String(row[1] ?? "").trim() === "");
    if (appendIndex < 0) {
      statusRange.setValue("Archive full. Increase HST_ArchiveTable capacity before capturing another snapshot.");
      return;
    }

    const timestamp = new Date().toISOString();
    const snapshotId = `SNP-${timestamp.replace(/[-:.TZ]/g, "").slice(0, 14)}-${String(Date.now()).slice(-4)}`;
    const user = String(userValue ?? "User").trim() || "User";
    const codeSnapshot = buildCodeSnapshot(sourceValues);

    let astSnapshot = "[]";
    let symbolSnapshot = "[]";
    try {
      const payload = workbook.getNamedItem("HST_SnapshotPayload").getRange().getValues()[0];
      astSnapshot = safeJsonSnapshot(payload[3]);
      symbolSnapshot = safeJsonSnapshot(payload[4]);
    } catch {
      astSnapshot = "[]";
      symbolSnapshot = "[]";
    }

    archiveRange.getCell(appendIndex, 0).getResizedRange(0, 5).setValues([[
      timestamp,
      snapshotId,
      codeSnapshot,
      astSnapshot,
      symbolSnapshot,
      user,
    ]]);

    selectedRange.setValue(snapshotId);
    statusRange.setValue(`Snapshot ${snapshotId} captured ${timestamp}`);
  } finally {
    if (wasProtected) {
      protection.protect();
    }
  }
}
