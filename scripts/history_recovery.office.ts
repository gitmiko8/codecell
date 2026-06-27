function main(workbook: ExcelScript.Workbook) {
  const history = workbook.getWorksheet("History_Archive");
  const protection = history.getProtection();
  const wasProtected = protection.getProtected();

  if (wasProtected) {
    protection.unprotect();
  }

  try {
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);

    const recoveryStatusRange = workbook.getNamedItem("HST_RecoveryStatus").getRange();
    const lastValidRange = workbook.getNamedItem("HST_LastValidSnapshotID").getRange();
    const selectedRange = workbook.getNamedItem("HST_SelectedSnapshotID").getRange();
    const actionStatusRange = workbook.getNamedItem("HST_ActionStatus").getRange();
    const restoreButtonRange = workbook.getNamedItem("HST_RestoreButton").getRange();

    const recoveryStatus = String(recoveryStatusRange.getValue() ?? "");
    const lastValidSnapshotId = String(lastValidRange.getValue() ?? "").trim();

    if (recoveryStatus.includes("Restore available") && lastValidSnapshotId !== "") {
      selectedRange.setValue(lastValidSnapshotId);
      actionStatusRange.setValue(`Recovery available from ${lastValidSnapshotId}. Run HistoryRestore to restore it.`);
      restoreButtonRange.select();
      return;
    }

    actionStatusRange.setValue(`Recovery check: ${recoveryStatus || "No snapshots"}.`);
  } finally {
    if (wasProtected) {
      protection.protect();
    }
  }
}
