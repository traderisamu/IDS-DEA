# Outlook Team Scanner

A local Windows companion for Classic Outlook. It scans the primary mailbox Inbox and Sent Items, groups recent mail by Outlook conversation, and flags an open inbound conversation for follow-up when the newest message mentions an employee-specific keyword from DEA_Config.xlsx or is addressed only to a configured receiver in the To field. DEA's Admin Dashboard can enable or disable scanning per employee.

## Run

1. Install Python 3.10 or later on Windows.
2. Open a terminal in this folder and run build.bat.
3. Start dist\OutlookTeamScanner.exe. It stays in the system tray and does not open Outlook or show a window on its own.
4. Use the tray menu to open settings, scan now, pause scanning, or exit.

The first build creates a local virtual environment, installs the listed Python packages, and packages a portable executable. The build script has not been run as part of this setup.

## Defaults and settings

- Scans on companion startup and every 15 minutes while running.
- Looks back 1 day by default; each PC's lookback and receiver addresses are managed in DEA. The companion shows them read-only.
- Starts with Windows only if enabled in settings.
- A normal launch opens the settings/status window; Windows startup keeps the app hidden in the tray.
- Global keywords are combined with each employee's keywords from the DEA shared settings; matching is case-insensitive and removes duplicates. The default global list is Engineering, Engg, and Design when the shared file omits `team_terms`.
- Receiver SMTP addresses are optional and managed in DEA per PC. A message qualifies when exactly one recipient is in To and that recipient matches a configured address; Cc recipients are allowed. This also includes messages where the configured receiver is the sole recipient overall.
- Common sign-offs and reply/forward delimiters are removed before matching. A trailing contact-block check ignores a short block after a blank line when it contains at least two kinds of contact details, such as phone, email, URL, or street address, so signature titles do not count as keywords.
- Custom signature stop phrases remain editable in Settings; existing personal-specific starter markers are removed during settings migration.
- Windows drive and UNC file paths are removed from message text before team-term matching; surrounding prose is retained. Matching is case-insensitive and requires a whole word or phrase.
- A matching open inbound message is flagged as a To Do task due today with an Outlook reminder for 3:00 PM. A latest Sent Items message addressed only to the current mailbox is also eligible when its new body text contains an employee keyword; ordinary outbound replies still close threads. Existing task flags are left alone.
- Completed To Do messages are excluded from scanning and review. Their scanner ownership records are retired locally without changing their Outlook flags.
- Receiver matching is an additional rule alongside team-term matching; it does not replace the body-term rule.
- The Review flagged messages screen separates scanner-tracked flags from possible/unattributed legacy matches. Only selected rows are cleared, after a confirmation prompt. The legacy list reconstructs plausible matches from the last 14 days and shows only date and subject locally.

## Mailbox and privacy

The companion reads the signed-in primary Classic Outlook profile only, and checks Inbox and Sent Items. It uses the employee identity pinned by DEA in `%APPDATA%\IDS_DEA_Logger\dea_app_settings.json` and the shared `outlook_team_scanner.json` published by DEA. If that identity or shared configuration is unavailable, scanning stops. A later reply in that mailbox closes a conversation. Shared mailboxes, other users' Sent Items, New Outlook, and Outlook on the web are not included.

The current scan state and last scan result appear in the settings window and tray menu. Lookback and receiver preferences are stored in DEA's per-PC settings. Companion-only settings such as signature markers and startup preference remain at %LOCALAPPDATA%\Outlook Team Scanner\settings.json.

DEA integration status, including the detected current mailbox SMTP address, is written atomically to `%LOCALAPPDATA%\Outlook Team Scanner\status.json` and refreshed every 15 seconds. DEA can issue `scan`, `review`, or `toggle_pause` commands by atomically writing one command object to `control.json`; the companion consumes and removes it.

Message content is inspected locally and is not sent to an external service. The local log records scan counts and timestamps, not message bodies or subjects. Outlook must already be running for a scan; the companion will not launch or bring Outlook to the foreground.
## Conversation IDs

Recent messages without an Outlook ConversationID are skipped because the app cannot reliably determine whether their thread is still open. The skipped count appears in the last-scan status and local log.
