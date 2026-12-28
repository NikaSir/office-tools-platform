# Send through Outlook — prototype (issue #1)

Optional Office Tools module for the Windows 11 modern Explorer context menu. This draft is not an installable release and has not been compiled or run against Windows/Outlook yet.

## Components
- `OfficeExplorerOutlook.dll`: x64 COM command (Russian label), selection count and direct process launch; no Outlook connection while building the menu.
- `OfficeSendToOutlook.exe`: STA .NET Framework worker, one message, all attachments added before display, no automatic send, no background process.
- `AppxManifest.template.xml`: candidate independent full-trust x64 MSIX registration for the modern Explorer menu. CLSID must match the source. It uses a placeholder publisher; do not install as-is.
- `Build.cmd`: build from a Visual Studio x64 Native Tools prompt with Windows SDK and .NET Framework. No install or registry modification.

## Remaining work / release gates
1. Windows build and compiler fixes if required. Test DLL COM factory with matching architecture and quote round-trip; verify build includes both binaries and no unexpected runtime dependency.
2. Prepare approved logo/icon assets, package resources and license; choose and approve stable signing publisher. Validate actual MSIX manifest and sign with authorized publisher certificate. No automatic trust-store modification, no signature bypass, no developer-mode requirement in released installer.
3. Register/unregister only the optional module for the current user through approved package deployment; Launcher exposes its installed/enabled state and explicit enable/disable. Keep main launcher independent; no forced Explorer restart.
4. Integration tests: Windows 11 target build with classic Outlook open/closed, x86/x64 Office, one/multiple files, Cyrillic, spaces, UNC, long selections, inaccessible files, mixed selections, blocked attachments and unconfigured Outlook. Ensure a single editable message, all intended attachments, no recipient populated by our module and no auto-send. Test no leftover COM worker, no extra menu entries, uninstall and rollback.
5. Check menu latency, stable behavior during repeated right-click and package updates. Check Explorer's actual top-level placement policy. Test localization (initial Russian label/diagnostics; English strings still needed).
6. Do not merge or publish until Windows CI and on-device acceptance. Do not alter existing Office packages or classic menu.

Current prototype limits: 100 files, Windows command line length capped; regular absolute drive or UNC paths only. No folder compression or support for the new Outlook client. Windows/Outlook may apply stricter attachment policies. No file names or email content are logged by this module.

Reference: https://learn.microsoft.com/en-us/windows/apps/desktop/modernize/integrate-packaged-app-with-file-explorer
