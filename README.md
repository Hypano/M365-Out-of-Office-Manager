# M365 Out of Office Manager

Schedule out-of-office replies for one mailbox or a group of Microsoft 365 users and shared mailboxes. This Windows PowerShell GUI supports English and German, personalized templates and conflict checks for Exchange Online.

[Download the Windows preview](https://github.com/Hypano/M365-Out-of-Office-Manager/releases/tag/v0.1.0-beta.1) · [Changelog](CHANGELOG.md)

**0.1.0-beta.1 for Windows**. Starts offline with ten fictional mailboxes. The Exchange adapter is experimental. Automated tests use mocks. Use an authorized test tenant only.

![Offline demo](demo.png)

## Run

Extract the entire ZIP and double-click Start.cmd on Windows. The console starts minimized. Leave it running until you close the app. The launcher uses the built-in Windows PowerShell 5.1 and requests RemoteSigned for the child process only. Group Policy still applies. If downloaded scripts are blocked, verify the source and contents before using Properties > Unblock on the ZIP and extracting again. Follow your IT policies.

From the project directory in Windows PowerShell, run `powershell.exe -NoProfile -STA -File .\Start.ps1`. Tested with Windows PowerShell 5.1 and PowerShell 7.7. No installation, network access or admin rights required for the demo. Use an approved PowerShell environment that permits local scripts. Leave security policy unchanged.

1. Choose DE or EN. Filter by type or search for a name or address. Select visible adds to your selection, including previously selected hidden items. Clear all resets it. Hover over an active or scheduled mailbox for a compact formatted excerpt. Existing replies shows the last loaded settings and both texts for selected mailboxes, or all visible ones when none are selected. Stored HTML is available as read-only source. Reconnect to refresh.
2. Schedule using 24-hour times in the computer's local zone or use the clock button to choose another Windows time zone. Switching zones keeps the entered clock times. Date tokens follow the selected zone. The app converts the schedule to local time for Exchange. Alternatively, enable indefinitely or disable. Ambiguous and nonexistent local times are rejected. ReturnDate means the scheduled end date. Remove schedule tokens for indefinite replies.
3. Edit both tabs or choose internal only. Drag the handle below the editor to resize both tabs. Enter starts the next line. Press twice for a blank line. Select text before formatting or adding HTTP(S) links. Paste RTF from Office using Ctrl+V. Simple paragraphs and inline formatting are supported. Avoid tables, lists, images and mixed formatting within a token. Use {} to insert tokens. Use DisplayName instead of missing first or last names for shared mailboxes.
4. Save both messages as a local .reply template. All selected mailboxes share one draft. Select text and use the color picker or enter a six-digit hex color and press Enter. Preview renders the resolved HTML locally for each address. Switch to read-only HTML to inspect the outgoing markup. Outlook rendering may differ. The final confirmation lists all changes in plain text. Review and apply opens a separate confirmation. Active and future entries are skipped unless you choose overwrite, including when disabling. Demo changes disappear on exit or connection.
5. Optional .oof snapshots contain previous and expected configurations. Restore reviews the saved addresses for the same account and flags later changes. Keep backups and templates private, unencrypted, outside the checkout in a protected folder. Only open trusted files.

## Languages

The dropdown lists valid UTF-8 JSON files in [Languages](Languages). Startup tries the Windows UI culture, its two-letter language, English, then the first available file. You may remove unused languages. Keep at least one valid file.

To contribute a translation, copy en.json to a language code such as fr.json or pt-BR.json. Translate the values only, including Language (the native name), InternalDraft and ExternalDraft. Preserve keys, placeholders such as {0} and {ReturnDate}, and JSON newline escapes. Restart the app to load the file. Missing labels fall back to their English keys. Windows date formats, system dialogs and some diagnostic messages are independent of the app language.

Switching languages replaces untouched default replies independently. Editing, formatting or loading a template protects that draft from replacement. The schedule starts tomorrow at 16:00 and ends seven calendar days later at 08:00.

## Exchange lab validation

External replies open by default. If ExchangeOnlineManagement is missing, Connect offers to install it for the current Windows user from PSGallery via Install-PSResource or Install-Module. Declining keeps the demo offline. Alternatively install a compatible module using `Install-Module ExchangeOnlineManagement -Scope CurrentUser` if approved. Connect launches interactive Microsoft authentication including MFA. The manager minimizes during sign-in and restores its previous window state afterwards. Check the LIVE account and all selected addresses. Draft text persists across connections. Disconnect returns to demo.

Use scoped Exchange RBAC allowing Get-EXOMailbox, Get-MailboxAutoReplyConfiguration and Set-MailboxAutoReplyConfiguration for the intended recipients. Get-User is optional for personal names. No stored credentials. Unknown configurations are excluded. Writes re-read the configuration and reject stale entries. Reconnect after errors to refresh. Reads are sequential and can take time. Input is locked while requests run.

Developer checks: `powershell.exe -NoProfile -STA -File .\Tests.ps1` opens WPF windows briefly and uses fictional data. No tenant required.

Next gate before release: validate MFA, cmdlet property types, HTML round trips, external audiences, DST and cross-zone scheduling, restore and partial failures in an authorized test tenant. Verify real Word/Outlook paste and mixed-DPI displays. Full live validation is pending.

[Connection](https://learn.microsoft.com/powershell/module/exchangepowershell/connect-exchangeonline) · [Mailbox inventory](https://learn.microsoft.com/powershell/module/exchangepowershell/get-exomailbox) · [Auto replies](https://learn.microsoft.com/powershell/module/exchangepowershell/set-mailboxautoreplyconfiguration)
