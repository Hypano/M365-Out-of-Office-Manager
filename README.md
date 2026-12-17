# M365 Out of Office Manager

Set automatic replies for one mailbox, a team or an entire office in Microsoft 365. Schedule a company holiday, personalize each message and protect existing replies across Exchange Online user and shared mailboxes.

[**Download for Windows**](https://github.com/Hypano/M365-Out-of-Office-Manager/releases/latest) · [Changelog](CHANGELOG.md) · [Language files](Languages)

![English offline demo showing a shared draft for three fictional mailboxes](demo.png)

## Install and start

1. Download **M365-OOF-1.0.1.zip** from the release page. Save the optional SHA-256 checksum alongside it.
2. Before extracting, verify the download. In PowerShell, run `Get-FileHash .\M365-OOF-1.0.1.zip -Algorithm SHA256` and compare the result with the published checksum. If they differ, discard the download.
3. Extract the complete verified ZIP to a new folder. Double-click **Start.cmd**. The first run lists any required PowerShell scripts marked as downloads by Windows. Review the paths. Type **Y** and press Enter to unblock the listed files, or **N** to exit without changes. The launcher uses the same console throughout and shows a three-second countdown before minimizing it and opening the app. Leave it open until you close the app.
4. If verification fails, extract a fresh copy from the official release. Use the packaged Windows ZIP. Source archives or changed line endings can produce different hashes.

The launcher compares five runtime scripts and Main.xaml against SHA-256 values embedded in Start.cmd. This detects file mismatches, but cannot authenticate the launcher itself. Check the ZIP against the independently published GitHub digest first. Setup works offline and leaves unrelated files and Tests.ps1 untouched.

The launcher uses Windows PowerShell 5.1 with RemoteSigned for that process only. Organization policies still apply. The offline demo starts with ten fictional mailboxes and requires no Microsoft account, network access or local administrator privileges.

## Connect to Exchange Online

Choose **Connect** and sign in with your Microsoft account. If the ExchangeOnlineManagement module is missing, the app offers to install it from PowerShell Gallery for the current Windows user. The main window minimizes during interactive sign-in, including MFA, and returns while the mailboxes load.

Check the **LIVE** account before applying changes. Drafts remain in the editor across connections. **Disconnect** returns to the offline demo. The app does not save passwords.

Your Exchange roles must allow these commands for the mailboxes you manage.

| Command | Purpose |
| --- | --- |
| [Get-EXOMailbox](https://learn.microsoft.com/powershell/module/exchangepowershell/get-exomailbox) | List user and shared mailboxes |
| [Get-MailboxAutoReplyConfiguration](https://learn.microsoft.com/powershell/module/exchangepowershell/get-mailboxautoreplyconfiguration) | Read current settings and detect conflicts |
| [Set-MailboxAutoReplyConfiguration](https://learn.microsoft.com/powershell/module/exchangepowershell/set-mailboxautoreplyconfiguration) | Apply or restore replies |
| Get-User | Look up first and last names when available |

## Schedule replies

1. **Select mailboxes.** Search by name or address and filter by type. **All visible** adds the filtered results. Hidden selections remain selected until you clear them. Hover for an excerpt or open **Existing replies** to inspect both saved messages.
2. **Set the schedule.** The default starts tomorrow at 16:00 and ends seven calendar days later at 08:00. The clock button changes the time zone while keeping entered clock times. The app converts them to local time for Exchange and rejects ambiguous or missing times at daylight saving transitions. You can also enable replies indefinitely or disable them.
3. **Write the messages.** External opens first. Choose all external senders, contacts or internal only. Use the drag handle to resize the editor. Enter creates a line break. Select text to apply a color, six-digit hex value, font size, emphasis or HTTP(S) link. When pasting from Office, use simple paragraphs and inline formatting.
4. **Personalize the shared draft.** Insert `{FirstName}`, `{LastName}`, `{DisplayName}` or `{Email}`. Shared mailboxes may lack personal names. Scheduled replies also support `{StartDate}`, `{EndDate}` and `{ReturnDate}`. ReturnDate uses the scheduled end date. Keep each placeholder in one text style.
5. **Preview and confirm.** Switch between addresses to review personalized messages or inspect the generated HTML. **Review and apply** shows a final summary. Active and future replies are skipped by default, including when disabling. Choose overwrite only when you intend to replace those settings.

The app checks each mailbox again before writing. If a configuration changed or could not be read, reconnect to refresh it. Demo changes disappear on exit or connection.

## Templates and backups

Choose a starred starter template or a personal template and click **Load template**. English and German examples cover absence, vacation and office closures. The signature uses `{DisplayName}` followed by `{Domain}`. For `alex@team.example.com`, `{Domain}` returns `team.example` (only the final suffix is removed) and `{FullDomain}` returns `team.example.com`.

**Save template** creates a new named folder in `own_templates` next to Start.cmd. The folder button creates and opens this directory. Use a private, writable app folder and copy own_templates when upgrading. Each template contains UTF-8 files named `external.html` and `internal.html`. Use the supplied examples as a guide. The visual editor accepts a limited XML-compatible HTML subset with html, body, br, strong, em, u, HTTP(S) links and color/size spans. Use self-closing line breaks. Images, tables and arbitrary HTML are not supported. Restart after adding folders manually. For a rollback, enable the backup option before applying changes. **Restore** reviews the addresses in the `.oof` snapshot for the same account and flags later changes.

Template files and snapshots can contain personal data and are **unencrypted**. Store them in a protected folder outside the app directory. Open only files you trust.

## Languages

Choose English or German from the dropdown. Switching languages updates each untouched default reply. Edited, formatted and loaded drafts stay intact.

To add a language, copy [en.json](Languages/en.json) to a UTF-8 file such as `fr.json` or `pt-BR.json` in Languages. Translate the values only, including Language, InternalDraft and ExternalDraft. Preserve keys, placeholders and JSON newline escapes. Restart the app to load the file.

The app tries the Windows UI culture, its two-letter language, English and finally the first available language. Keep at least one valid file. Missing labels fall back to their English keys. Windows date formats, system dialogs and some diagnostic messages follow separate system settings.

## Development

Run `powershell.exe -NoProfile -STA -File .\Tests.ps1` from the source directory. The checks open WPF windows briefly and use fictional data and simulated Exchange commands.
