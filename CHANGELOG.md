# Changelog

## 1.1.0

- Start the portable application directly with Start.cmd and Windows PowerShell 5.1, without a countdown or automatic minimization. The package excludes development files.
- Load mailbox details in the background and filter by reply status.
- Import HTML signatures with inline styles and HTTPS images. Preview personalized drafts without fetching external images.
- Select templates to load both messages immediately. Duplicate, rename and organize personal templates in `Templates_own`, with a separate default for each language.
- Add `{Domain}` and `{FullDomain}` and six built-in templates. The new HTML format replaces the old `.reply` files.

## 1.0.1

- List marked runtime scripts and ask for confirmation before removing their Windows download marks. Verify the packaged scripts and XAML against the launcher checksums first.
- Keep the same terminal throughout startup and count down for three seconds before minimizing.

## 1.0.0

First stable Windows release.

- Manage scheduled, ongoing and disabled automatic replies for individual and shared Exchange Online mailboxes.
- Review personalized rich text, protect existing schedules and restore local snapshots.
- Start in an offline demo, switch between English and German and add translations through JSON files.
- Includes a portable ZIP, SHA-256 checksum and Windows download instructions.

## 0.1.0-beta.1

- Initial public preview with mailbox filters, scheduling, templates and the Exchange Online connection.
