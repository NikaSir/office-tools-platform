# Office Tools — Outlook Lifecycle v1.1

Approved 2026-12-21. Applies to classic Outlook for Windows; not new Outlook or macOS.
This is the lifecycle amendment to OFFICE_TOOLS_CONTRACT v1.0; other decisions remain valid.

## Ownership
- Office Launcher is the single lifecycle authority in managed mode: start, optional minimized start, monitor, optional keep-running and graceful shutdown.
- Agenda and Mail Ticker attach/read in managed mode; no COM activation that implicitly starts Outlook, no independent launch/restart/quit. Their workers may still stop themselves. Add-in never owns Outlook.
- Standalone mode remains available. A client switches to managed mode only after an explicit configuration and a verified, versioned same-user/session handshake. On lost authority it waits/degrades; no automatic standalone fallback. Mixed old clients must not enable managed lifecycle.
- Detect classic Outlook via its installed path and session, not a catalog alias. Existing Outlook belongs to the user. Management must track exact owned process identity (PID plus start time, session and validated executable); uncertain attribution is external. No adoption on Launcher restart. Never close an externally started Outlook by default.
- All lifecycle settings opt-in: start on Launcher start, minimized start, keep running, recovery on unexpected termination, close owned Outlook on explicit Launcher exit. Closing the Launcher window to tray is not exit. Windows shutdown is never a relaunch trigger.
- Minimized is a window request only; never hide compose, modal or security windows. Normal Outlook prompts and unsaved data must be respected. No process kill, no forced termination, no automatic closure of foreign Outlook.
- 'Keep running' is explicit: ordinary Outlook exit may cause relaunch when enabled, unless paused or Launcher is exiting. Crash-only recovery requires a reliable abnormal-exit signal; unknown exit is not a crash. Backoff and bounded retries prevent loops; no UI blocking; manual retry is possible. Running process is not proof of COM/mail readiness.

## Implementation stages and acceptance
1. Pure decision engine and deterministic tests: default off, explicit start, external process, ownership ambiguity, retries/backoff, recovery distinction, stop and shutdown.
2. Launcher adapter and NikaS settings: verified discovery, same-session observation, safe process ownership, asynchronous launch/close, explicit pause, status/log; request graceful close only for confidently owned process; if ambiguous or no safe close endpoint leave running.
3. Versioned coordination with Agenda and Mail Ticker; no activation/relaunch in managed mode. Keep standalone behavior and migration/rollback. Add-in retains Office-hosted lifecycle.
4. Windows CI plus real classic Outlook trial: not installed, already open, startup/minimized, tray, close/reopen, intentional exit vs crash, prompts/drafts, multiple sessions, launcher restart, client disconnect and rollback. No publication or default enable before acceptance.

Stage 1 is intentionally non-operational: the engine has no OS process or COM calls and is not wired into the stable user's execution path. Later stages must enforce ownership at the point of action, not merely trust a cached observation.

## Stage 2 checkpoint — 0.1.1-beta001
The settings dialog is available in the main menu and tray. It persists requested settings independently of catalog v2 and displays a read-only process observation. No authority handshake is implemented yet; hence the running Launcher intentionally does not invoke controller start/close/monitor actions, and the settings cannot activate them. The controller and Windows adapter are compiled and tested with a fake platform. The adapter checks process identity, session, SID and installed executable path, never adopts an existing process, and issues only a graceful window-close request. Classic Outlook startup/minimize and shutdown prompts need real Windows/Outlook testing; before enabling, verify installed executable provenance and the client handshake. Existing client behavior remains unchanged. This beta is CI-only, not a stable release.
