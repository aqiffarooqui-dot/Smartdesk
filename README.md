# SmartDesk

A local-first, Excel-compatible work organizer for individuals and teams.

## Phase 1 status

This repository starts the SmartDesk foundation: responsive workspace UI, custom categories and fields, record CRUD, IndexedDB persistence, global search, XLSX/CSV export, and portable JSON backup/restore.

## Data ownership

- The browser stores working data locally in IndexedDB.
- Export records to XLSX or CSV at any time.
- Export a complete JSON backup containing workspace metadata, categories, field definitions, records, and timestamps.
- Restore from a SmartDesk JSON backup.
- Cloud sync and team collaboration are planned phases; they are not active in Phase 1.
- Keep independent copies of backups. Browser storage is not a substitute for an external backup.

## Run locally

```bash
npm install
npm run dev
```

## Build

```bash
npm run build
npm run preview
```

## Data portability

The XLSX workbook contains one worksheet per category. The JSON backup is the complete portable archive and preserves field definitions and record metadata. CSV exports are provided per category.

## Roadmap

- Phase 1: Local-first foundation and portable data.
- Phase 2: Advanced Excel import, column mapping, bulk operations, duplicate detection.
- Phase 3: Team accounts, roles, cloud sync and conflict handling.
- Phase 4: Advanced search, attachments, activity history.
- Phase 5: Automated backup verification, restore and migration tooling.
