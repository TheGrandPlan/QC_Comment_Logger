# QC Comment Logger (Snapshot)

This repository captures a structured snapshot of the Google Apps Script project formerly organized as loose files. The goal is to provide a clean baseline for future refactor, while preserving legacy originals for reference.

## Structure

- `src/`
  - `driveCommentLogger.gs` – Core (placeholder) logic for scanning Drive comments into Sheets. Refactored scaffold with TODO markers.
  - `organizeConversationView.gs` – Conversation view sorting & refresh utilities.
- `Production/`
  - Actively maintained deployment copies (modernized). Use these for copy/paste into Apps Script.
  - Implements: locking, stale detection, continuation triggers, analytics & AI stubs, streamlined UI.
- `web/`
  - `Index.html` – Minimal shell HTML (Apps Script templated) for the UI.
  - `Stylesheet.html` – Minimal stylesheet (the original richer CSS lives in `legacy/Stylesheet.css`).
  - `JavaScript.html` – Minimal JS placeholder; original UI logic retained in legacy.
- `legacy/`
  - Placeholder snapshots referencing the original artifacts (`Drive Comment Logger.dart`, `Organize Conversation View.dart`, `Index.html`, `Javascript.html`, `Stylesheet.css`).
  - For a full historical restore, reinsert the complete original file contents (they were present in the pre-snapshot workspace). Place large originals outside active deploy code to avoid confusion.
- `tests/`
  - (Reserved) Place Apps Script test harness scripts or documentation of manual test procedures.
- `appsscript.json` – Apps Script manifest (copy from production; update scopes or advanced services as needed).

## Deployment Notes

Google Apps Script expects files to retain their original names/extensions when pasted. For repository clarity we use `.gs` and keep legacy with original names. When updating in GAS:
1. Replace the content of script files with items from `src/`.
2. Add HTML files for UI from `web/` (plus any you still need from `legacy/`).
3. Ensure the manifest matches your deployed project (`appsscript.json`).
4. Set your Spreadsheet ID in `driveCommentLogger.gs`.

## Next Planned Enhancements

1. Reintroduce full scanning logic with robust heartbeat + stale run detection.
2. Implement reset utilities and force-start logic.
3. Add AI classification batching + rate limiting.
4. Strengthen UI polling & explicit reset button.
5. Add lightweight logging abstraction (info/warn/error counters).

## Resetting a Stuck Scan (Quick Reference)
Use the following in the Apps Script console (or temporary function):
```js
function adminReset(){
  var p=PropertiesService.getScriptProperties();
  p.deleteProperty('SCAN_STATUS');
  p.deleteProperty('SCAN_PROGRESS_MESSAGE');
  Object.keys(p.getProperties()).forEach(function(k){
    if (k.indexOf('lastProcessedFolderId_')===0 || k.indexOf('lastProcessedChildId_')===0) p.deleteProperty(k);
  });
  ScriptApp.getProjectTriggers().forEach(function(t){
    var f=t.getHandlerFunction();
    if (f==='logDriveCommentsToSpreadsheetAutomated' || f==='createContinuationTrigger') ScriptApp.deleteTrigger(t);
  });
  Logger.log('Reset complete.');
}
```

## License
Internal use – add explicit license if distributing.
