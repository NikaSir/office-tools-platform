# OfficeSendToOutlook 0.1.0-beta001 — test package

This is a candidate for corporate IT review, not a signed deployment. The package does not change Windows policies, trust stores, Explorer settings or Outlook configuration automatically.

## Contents
- build/OfficeSendToOutlook.exe — standalone compose helper (.NET Framework 4.8 or later). Can be tested by passing absolute file paths to it. Do not send the test message.
- build/OfficeExplorerOutlook.dll — modern context-menu COM handler.
- AppxManifest.template.xml and Package.ps1 — reproducible packaging with an explicitly chosen publisher.
- OfficeSendToOutlook_0.1.0-beta001_win-x64_unsigned.msix — CI-only placeholder publisher, **not installable as a trusted release**.
- LICENSE, SHA256SUMS.txt.

## Corporate acceptance
1. IT verifies the CI artifact, its hashes, source and dependencies. Confirm Windows 11 x64, classic Outlook, and organizational permission to install a full-trust MSIX.
2. On an authorized build/signing workstation with Windows SDK, recreate the package using Package.ps1 and the approved signing certificate's exact subject as Publisher. Sign using the organization's existing approved signing workflow. Verify the resulting MSIX signature and publisher. Do not install a new certificate or enable developer mode just for this test.
3. Only after approval and signature validation, install the signed MSIX through the organization's standard package deployment process. Explorer might require sign-out/sign-in to discover the verb. Do not restart Explorer automatically.
4. Use non-confidential test files: one file, multiple files, Cyrillic/spaces and an approved network path. Verify one new compose window contains the selected files; no auto-send. Close/discard the test message. Repeat with Outlook closed and open; verify restricted or missing files fail safely.
5. Check menu latency, repeated invocation and absence of a persistent helper. Remove the test package using the normal Apps settings/package management mechanism and verify the command disappears. Do not remove other applications' registrations.

The first version uses the Russian command title. The package identity is not yet fixed for release. No installer is authorized until signing and on-device acceptance.
