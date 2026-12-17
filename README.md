# M365 Out of Office Manager

Set automatic replies for one mailbox, a team or an entire office in Microsoft 365. Schedule a company holiday, personalize each message and protect existing replies across Exchange Online user and shared mailboxes.

[**Download for Windows**](https://github.com/Hypano/M365-Out-of-Office-Manager/releases/latest) · [Changelog](CHANGELOG.md) · [Language files](Languages)

![English offline demo showing a shared draft for three fictional mailboxes](demo.png)

## Install and start

1. Download **M365-OOF-1.1.0-PowerShell.zip** and its SHA-256 checksum. Compare the checksum with the output of `Get-FileHash .\M365-OOF-1.1.0-PowerShell.zip -Algorithm SHA256`.
2. Extract all files into a private, writable folder. Double-click **Start.cmd**. The scripts are unsigned. Use only a verified package from a trusted source and follow your organization’s policies.
3. If Windows marked the scripts as downloads, review the list and press Y and Enter to unblock only the listed files or N to exit. The launcher checks the app scripts and XAML against the hashes embedded at build time. This does not authenticate the launcher itself.

The app opens immediately after setup. The Windows PowerShell 5.1 terminal stays open behind it. You can minimize it at any time. When launched by double-click, it closes when you exit the app. RemoteSigned applies to that process only. Group Policy still applies. The offline demo starts with ten fictional mailboxes and requires no Microsoft account, network access or local administrator privileges.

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

1. **Select mailboxes.** Search by name or address and filter by type or reply status. Settings load in the background. You can edit the draft and select ready mailboxes while loading. Applying changes, restoring a backup and selecting all become available once loading finishes. **All visible** adds the filtered results. Hidden selections remain selected until you clear them. Hover over an active or scheduled mailbox to preview its saved replies.
2. **Set the schedule.** The default starts tomorrow at 16:00 and ends seven calendar days later at 08:00. The clock button changes the time zone while keeping entered clock times. The app converts them to local time for Exchange and rejects ambiguous or missing times at daylight saving transitions. You can also enable replies indefinitely or disable them.
3. **Write the messages.** External opens first. Choose all external senders, contacts or internal only. Use the drag handle to resize the editor. Enter creates a line break. Select text to apply a color, six-digit hex value, font size, emphasis or HTTP(S) link. When pasting from Office, use simple paragraphs and inline formatting.
4. **Personalize the shared draft.** Insert `{FirstName}`, `{LastName}`, `{DisplayName}` or `{Email}`. Shared mailboxes may lack personal names. Scheduled replies also support `{StartDate}`, `{EndDate}` and `{ReturnDate}`. ReturnDate uses the scheduled end date. Keep each placeholder in one text style.
5. **Preview and confirm.** Switch between addresses to review personalized messages or inspect the generated HTML. **Review and apply** shows a final summary. Active and future replies are skipped by default, including when disabling. Choose overwrite only when you intend to replace those settings.

The app checks each mailbox again before writing. If a configuration changed or could not be read, reconnect to refresh it. Demo changes disappear on exit or connection.

## Templates and backups

Selecting a template loads both replies immediately. **New template** opens two blank drafts. If you have unsaved edits, cancel the confirmation to keep both drafts and your selection. English and German examples cover absence, vacation and office closures. The signature uses `{DisplayName}` followed by `{Domain}`. For `alex@team.example.com`, `{Domain}` returns `team.example` (only the final suffix is removed) and `{FullDomain}` returns `team.example.com`.

**Save template** creates a folder inside `Templates_own` next to Start.cmd. Click the folder icon to open it. Copy this directory when updating. Each template contains UTF-8 files named `external.html` and `internal.html`.

Open **…** beside the template list to duplicate and open a saved template, choose or reset a startup template for the current language, rename a personal template or move it to `Templates_own/.trash`. Restore a deleted template by moving its folder back and restarting. Built-in templates can be duplicated but cannot be renamed or removed in the app.

### HTML mode

Click **HTML** on the active tab to import a .html file or edit markup. Use a simple fragment or an html/body document with quoted attributes. The importer skips document metadata, retains supported body styles and accepts standard br, hr and img tags without a closing slash. Inline styles include display, alignment-baseline, white-space and min/max dimensions. External images stay offline in the preview. Recipients can see the full image URL, including any query parameters. Scripts, active content, external stylesheets and arbitrary web pages are unsupported. Tables, inline email styles, mailto links and public HTTPS images are supported in source mode. For example:

```html
<table role="presentation"><tr>
  <td><img src="https://example.com/logo.png" width="100" alt="Logo" /></td>
  <td><strong>{DisplayName}</strong><br /><a href="mailto:{Email}">{Email}</a></td>
</tr></table>
```

The offline preview simplifies layouts and displays image placeholders without contacting remote servers. Mail clients may block remote images. Edit advanced layouts in the HTML dialog to keep the markup intact. **Convert to text** discards formatting after confirmation.

### Backups

For a rollback, enable the backup option before applying changes. **Restore** reviews the addresses in the `.oof` snapshot for the same account and flags later changes.

Template files and snapshots can contain personal data and are **unencrypted**. Store them in a protected folder outside the app directory. Open only files you trust.

## Languages

Choose English or German from the dropdown. Switching languages updates each untouched default reply. Edited, formatted and loaded drafts stay intact.

To add a language, copy [en.json](Languages/en.json) to a UTF-8 file such as `fr.json` or `pt-BR.json` in Languages. Translate the values only, including Language, InternalDraft and ExternalDraft. Preserve keys, placeholders and JSON newline escapes. Restart the app to load the file.

The app tries the Windows UI culture, its two-letter language, English and finally the first available language. Keep at least one valid file. Missing labels fall back to their English keys. Windows date formats, system dialogs and some diagnostic messages follow separate system settings.

## Development

Use Start.cmd from a checkout. Run `pwsh -File .\Build\Package.ps1` on Windows to create the portable ZIP and checksum in dist. Only packaged runtime files and bundled templates are included.

Run `powershell.exe -NoProfile -STA -File .\Tests.ps1` from the source directory. The checks open WPF windows briefly and use fictional data and simulated Exchange commands.
