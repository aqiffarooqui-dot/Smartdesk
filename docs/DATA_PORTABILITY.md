# SmartDesk data portability contract

## Portable formats

1. **XLSX** — human-friendly workbook; one worksheet per category. Values are exported using the category's current field labels.
2. **CSV** — interoperable flat export, one file per category.
3. **JSON backup** — canonical complete archive. Preserves category IDs, field IDs and types, select options, record IDs, values, and timestamps.

## Important limits

XLSX and CSV are convenient interchange formats, not complete application backups. They do not preserve every relationship or application-specific metadata. Always keep the JSON archive alongside exported spreadsheets and copy attachments separately when attachments are introduced.

## Ownership and recovery

- Local browser storage is controlled by the browser and may be cleared by the user or device policy.
- Export backups regularly and store copies outside the device.
- Before restoring, export the current workspace.
- Phase 1 backup is a user-triggered download. Automatic scheduled backups and cloud replication are future work.
