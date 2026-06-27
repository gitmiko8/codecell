function tryGetNamedRange(workbook: ExcelScript.Workbook, name: string): ExcelScript.Range | undefined {
  try {
    return workbook.getNamedItem(name).getRange();
  } catch (error) {
    return undefined;
  }
}

function copyNamedRange(workbook: ExcelScript.Workbook, sourceName: string, targetName: string): boolean {
  const sourceRange = tryGetNamedRange(workbook, sourceName);
  const targetRange = tryGetNamedRange(workbook, targetName);

  if (!sourceRange || !targetRange) {
    return false;
  }

  targetRange.clear(ExcelScript.ClearApplyTo.contents);
  targetRange.setValues(sourceRange.getValues());
  return true;
}

function refreshPerformanceCache(workbook: ExcelScript.Workbook, timestamp: string): boolean {
  const copiedSource = copyNamedRange(workbook, "UI_SourceRange", "PERF_SourceSnapshot");
  const copiedTokens = copyNamedRange(workbook, "LEX_TokenStream", "PERF_CachedTokenStream");
  const copiedAst = copyNamedRange(workbook, "AST_NodeTable", "PERF_CachedASTNodes");
  const refreshRange = tryGetNamedRange(workbook, "PERF_LastCacheRefresh");

  if (refreshRange) {
    refreshRange.setValue(timestamp);
  }

  return copiedSource && copiedTokens && copiedAst;
}

function main(workbook: ExcelScript.Workbook) {
  const editor = workbook.getWorksheet("Editor_UI");
  const configuration = workbook.getWorksheet("Configuration");
  const protection = editor.getProtection();
  const configurationProtection = configuration.getProtection();
  const wasProtected = protection.getProtected();
  const configurationWasProtected = configurationProtection.getProtected();

  if (wasProtected) {
    protection.unprotect();
  }
  if (configurationWasProtected) {
    configurationProtection.unprotect();
  }

  try {
    workbook.getApplication().calculate(ExcelScript.CalculationType.full);

    const finalOutputRange = workbook.getNamedItem("GEN_FinalOutputCell").getRange();
    const outputBufferRange = workbook.getNamedItem("INT_OutputBuffer").getRange();
    const statusRange = workbook.getNamedItem("INT_CompileStatus").getRange();
    const timestampRange = workbook.getNamedItem("INT_LastCompiledAt").getRange();
    const targetRange = workbook.getNamedItem("GEN_SelectedTarget").getRange();

    const outputText = String(finalOutputRange.getValue() ?? "");
    const target = String(targetRange.getValue() ?? "Pretty");
    const timestamp = new Date().toISOString();
    const cacheUpdated = refreshPerformanceCache(workbook, timestamp);

    outputBufferRange.setValue(outputText);
    statusRange.setValue(
      `Compiled ${target} output (${outputText.length} chars)` +
        (cacheUpdated ? "; performance cache refreshed" : "")
    );
    timestampRange.setValue(timestamp);
    outputBufferRange.select();
  } finally {
    if (configurationWasProtected) {
      configurationProtection.protect();
    }
    if (wasProtected) {
      protection.protect();
    }
  }
}
