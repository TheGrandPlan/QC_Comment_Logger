# Changelog

## v1.0.0 - Initial Production Ingestion Release

### Added
- Production ingestion engine (`Production/driveCommentLogger.gs`) with:
  - Multi-project recursive Google Drive comment harvesting
  - Consolidated JSON checkpointing for precise resume (folder + child)
  - Heartbeat + stale run detection (20‑minute threshold)
  - Continuation trigger scheduling on execution time limit
  - Safe concurrency via `LockService`
  - Run status reporting (`RUNNING`, `IDLE`, `ERROR`, `stale` flag)
  - Thread aggregation + analytics helpers (open vs resolved counts)
  - AI analysis function with OpenAI (optional) + Gemini fallback + lightweight summary fallback
- Organizer script (`Production/organizeConversationView.gs`) for sorted conversation views
- Minimal modern UI (`Production/Index.html`, `JavaScript.html`, `Stylesheet.html`) with:
  - Project navigation
  - Live status polling & charts (Chart.js)
  - Thread view (Open / Resolved) & Analytics view
  - On-demand AI category analysis modal (alert output for now)
- Legacy baseline preserved under `legacy/` (unaltered historical reference)
- `.gitignore` for common artifacts

### Changed
- Replaced legacy per-project property checkpoints (`lastProcessedFolderId_*`) with single `SCAN_CHECKPOINTS_JSON` map
- Simplified category handling (placeholder column, ready for future auto-classification)

### Not Yet Implemented (Future)
- Automatic category classification during ingestion
- Structured JSON AI output & provider selection toggle
- CI workflow (lint/tests) and issue templates
- Pruning of scaffold folders (`src/`, `web/`) if confirmed

### Deployment Notes
Set `MASTER_SPREADSHEET_ID` & `PROJECT_CONFIGS` (already configured). Enable Drive Advanced Service. Add script properties for `GEMINI_API_KEY` and/or `OPENAI_API_KEY` as needed. Deploy web app from Production code.
