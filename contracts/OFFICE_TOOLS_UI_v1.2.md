# OFFICE_TOOLS_UI v1.2

Дополнение к v1.1. Согласовано в [issue 6](https://github.com/NikaSir/office-tools-platform/issues/6).


Use Agenda as the reference: matching left-label column, stretch controls, spacing, tab and numeric field conventions at 100–175% DPI. Keep independent application settings. Use common terminology and dedicated Оповещения tab in Mail Ticker. Align the sound section: Сигнал, Файл WAV, Обзор… and a paired Play / Stop preview (standard ▶ / ■ icons, not the text button Прослушать). Preserve existing settings, custom WAV paths and system signal options; do not silently change current choices.

## Sound folder
Distribute root `Sound/` in installed and Portable kits with original local PCM16 WAV files: `NewMail.wav` (new mail), `UrgentMail.wav` (high importance), `MeetingReminder.wav` (first/second preliminary reminder), `MeetingNow.wav` (last reminder). Include README and SHA-256 manifest, no network playback. Prefer root-relative paths for packaged sounds, preserve existing absolute custom paths. Expose independent event choices and a preview; no duplicate notification on high importance. Safe fallback if a preset is unavailable; never overwrite user-supplied WAV on update.

## Playback controls (approved 2026-12-25)
Use equal-sized adjacent Play ▶ and Stop ■ icon buttons with accessible names and tooltips «Воспроизвести» / «Остановить». Play previews the currently selected sound without saving settings; Stop immediately stops the preview. Disable Play when the selection has no playable sound; disable Stop when no preview is active. Only one preview per application plays at a time; stop it on changing the signal, leaving the sound settings, or closing the dialog. Do not interrupt ordinary event notifications or modify the saved sound preference by previewing a sound. Apply the same control and behavior to Agenda and Mail Ticker, in both interface styles and color modes.

## Acceptance
Check migration preserving existing sound preferences, DPI, both color and UI modes, all event types and local Play/Stop preview (including stop, changing selection, repeated Play, completion and dialog exit), packaging integrity (installed/portable). Validate actual Outlook/Agenda/Ticker on Windows after CI. Related: NikaSir/office-link#13 (folder naming and native Ribbon settings).

## Final decisions approved 2026-12-25
Apply the agreed OFFICE_TOOLS_UI v1.2 to the next trial build; keep all candidate PRs unmerged pending acceptance.

Settings tabs, skipping inapplicable tabs and using one location for each setting:
- Agenda: Общие, Календарь, Ссылки ВКС, Запуск ВКС, Оповещения.
- Mail Ticker: Общие, Письма, Исключения (folders and addresses as separate sections), Отображение писем, Outlook (standalone only), Оповещения. When managed by Launcher omit the Outlook tab and preserve standalone preferences. Do not offer the legacy 1C installer in either mode.
- Launcher: Общие, Профили, Автозапуск, Outlook, Компоненты, Расширения. Components and Extensions must be reachable only from Settings, not duplicated in the tray or main-window menu. Preserve explicit confirmation for installation, update and removal.
- Office Tools Add-in: Общие, Outlook, Word, Дерево переписки. Native Reply/Reply All/Forward choices belong in Outlook settings.

Use consistent labels, label/field grid, file chooser, Play and Stop, independent application settings, and a common footer with version, Reset, Cancel and Save. Tray menus contain operational commands, with a noninteractive status label where applicable, Segoe UI 10 pt, main action emphasized, and the common lower section Refresh, Settings…, Exit. «Открыть Outlook» is the first actionable menu item wherever that command already exists. Preserve application-specific primary actions and double-click behavior. No new Outlook command in Agenda solely for symmetry.

Deliver full Portable only after successful candidate component and bundle CI. Validate the actual ZIP/digest: four original Sound WAV presets plus README and SHA-256 manifest, existing approved service Add-in installer under Extensions, no general installer, no overwritten user WAVs or settings. Manifest must identify actual candidate component heads/runs, not the previous stable PR. Verify exact assembled ZIP after unpacking, including version and integrity gates. Keep stable 0.1.1 Portable unchanged.

Оповещения — последняя вкладка обоих приложений. Единый редактор с полями «Событие», «Сигнал», «Файл WAV». При смене события сохранять черновики и останавливать предпросмотр.

Расположение версии по образцу Mail Ticker. В нижней панели под верхним разделителем слева отдельной строкой «Версия …» (Segoe UI 9 pt), под ней «Сбросить…», справа в строке кнопок «Отмена» и «Сохранить». Версия остаётся видимой при смене вкладки и прокрутке.

## 0.1.3 candidate
Launcher дополнен разделом «Резервное копирование»; команды работают только по явному действию. Остальные вкладки без изменений.
