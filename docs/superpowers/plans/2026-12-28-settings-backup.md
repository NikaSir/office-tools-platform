# Office Tools Settings Snapshot Implementation Plan

> Execute inline on an isolated branch; tests for all production changes.

Goal: preserve live storage, explicit export/restore through Launcher with safe first launch. Spec: ../specs/2026-12-28-settings-backup-design.md.

- [ ] Inventory exact files and registry names; add snapshot tests for named files, version/hash, malformed zip, safe import, rollback, custom WAV collision.
- [ ] Implement SettingsBackup store using fixed mappings and bounded ZIP, verified snapshot and transaction, never import registration or auto-launch.
- [ ] Add Settings tab, preview, confirm, stage for next manual launch. Apply before catalog load; if blocked, exit without starting clients. Verify UI and tests.
- [ ] Pin exact released 0.1.2 archive SHA/source, keep existing component pins, update 0.1.3 metadata, Windows CI and full/delta validation; do not publish stable before acceptance.

Review focus: imported auto-start independent of Run; Outlook manager independent of profile; archive traversal/duplicate; existing custom WAV collision; target settings files blocked by running Office; recovery snapshot and preserved unknown files.
