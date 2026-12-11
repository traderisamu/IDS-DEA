# Handoff

## Implemented

- Codex root effort defaults to medium; custom agents use explicit role-based effort with a two-agent concurrency cap.
- Added the Classic Outlook tray companion source, per-PC settings, manual scan and pause controls, periodic scans, and follow-up flagging.
- Added requirements and a build script for a portable executable.
- Manual launch opens the settings/status window; Windows startup remains hidden in the tray.
- Added generic trailing contact-block signature detection and automatic removal of obsolete personal-specific signature markers from stored settings.
- Added a self-addressed Sent Items exception and expanded scan counts in status/log output.
- Newly created flags persist only their Outlook EntryID and StoreID for the review screen.
- Added a separate possible/unattributed legacy list for flagged no-date matches reconstructed from the prior 14 days.
- Filters Windows drive and UNC paths before matching team terms, excludes completed To Do items from scan/review, and retires their managed IDs locally without changing Outlook flags.
- Loads the signed-in employee's keywords and enable switch from the shared DEA scanner config; scanning fails closed without DEA identity/configuration. New To Do flags receive a 3:00 PM reminder.
- Reads per-PC lookback and receiver addresses from DEA identity settings; old companion values are only fallback when DEA keys are missing. Companion Settings shows these values read-only.
- Publishes atomic `status.json` every 15 seconds, including the active Outlook CurrentUser SMTP, and consumes one `control.json` command (`scan`, `review`, `toggle_pause`) through the existing event queue. Adds CurrentUser SMTP to receiver matches while retaining configured receivers. Shared global keywords (`Engineering`, `Engg`, `Design` by default) combine with employee keywords case-insensitively.

## Current state

- The project is in C:\Users\IDS\.config\opencode\Project - Outlook Team Scanner.
- The build script has not been run, and no automated tests were added or executed.
- The companion requires Classic Outlook to be running and scans only the primary mailbox Inbox and Sent Items.
- Per-employee keywords and on/off state are managed in DEA_Config.xlsx and the DEA Admin Dashboard; global keywords are combined from the shared scanner config.
- Receiver addresses are configured in DEA per PC and shown read-only in the companion. A match requires exactly one To recipient to match, while Cc recipients may be present.
- The default lookback is 1 day and is managed in DEA per PC. Legacy companion values are used only for profiles that do not yet contain the DEA settings keys.
- The Review flagged messages screen requires row selection and confirmation before clearing any task flags; legacy candidates are never cleared automatically.

## Next steps

- Add each employee's Outlook keywords/aliases in DEA_Config.xlsx, then use the DEA Admin Dashboard to turn scanning on or off per employee.
- Rebuild with build.bat to include recent UX and signature changes.
- Manually verify with sample threads: a new matching inbound message, a signature-only match, quoted history, a later sent reply, and a message that is already flagged.
## Known limitation

Messages without an Outlook ConversationID are skipped so the scanner does not guess whether their thread is open. Their count appears in the last-scan status and local log.
