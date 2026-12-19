<p align="center">
  <img src="docs/assets/header.gif" alt="Set-OutOfOffice" width="900">
</p>

<p align="center">
  <img src="https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?logo=powershell&logoColor=white" alt="PowerShell 5.1+">
  <img src="https://img.shields.io/badge/Exchange%20Online-ExchangeOnlineManagement-0078D4" alt="Exchange Online">
  <img src="https://img.shields.io/badge/license-MIT-green" alt="MIT licence">
</p>

# Set-OutOfOffice

Setting out-of-office replies one mailbox at a time is slow. This interactive
PowerShell script sets the **same scheduled automatic reply on many Exchange
Online mailboxes** in one run. It tries the first mailbox, lets you check it,
and only then does the rest.

<p align="center">
  <img src="docs/assets/usage.gif" alt="Running Set-OutOfOffice.ps1" width="760">
</p>

## What it does

1. Installs the **ExchangeOnlineManagement** module for the current user if it is missing.
2. Connects to Exchange Online (interactive sign-in; if that fails it asks for credentials and retries).
3. Asks you to paste email addresses, one per line, ending with an empty line. Invalid lines and duplicates are dropped.
4. Asks for the start and end time in `DD/MM/YYYY HH:MM AM/PM` format (for example `24/12/2026 09:00 AM`). The end must be after the start.
5. Asks for the message, ending with an empty line. Line breaks are kept.
6. Shows a summary and asks you to confirm.
7. Sets the reply on the **first** mailbox only and asks you to check it.
8. On your second confirmation, sets the rest and prints how many succeeded and failed.
9. Disconnects from Exchange Online.

Each mailbox gets `Set-MailboxAutoReplyConfiguration` with
`-AutoReplyState Scheduled`, the same internal and external message, and
`-ExternalAudience All`. Times are in the time zone of the computer running
the script.

## Requirements

- Windows PowerShell 5.1 or PowerShell 7
- Exchange Online, with a role that can change other users' auto-reply settings (for example Exchange Administrator or Recipient Management)
- `ExchangeOnlineManagement` module (installed automatically if missing, or install it yourself):

  ```powershell
  Install-Module ExchangeOnlineManagement -Scope CurrentUser
  ```

## Usage

```powershell
git clone https://github.com/DuseTrive/Set-OutOfOffice.git
cd Set-OutOfOffice
.\Set-OutOfOffice.ps1
```

The script has no parameters. Example answers to its prompts:

| Prompt | Example |
|--------|---------|
| Mailboxes | `user1@contoso.com`, `user2@contoso.com` (one per line, then an empty line) |
| Start | `20/12/2026 05:00 PM` |
| End | `06/01/2027 09:00 AM` |
| Message | `I am on leave until 6 January. For urgent matters please contact helpdesk@contoso.com.` (then an empty line) |

Setting the environment variable `AUTOMATED_EXECUTION=true` skips the
credential prompt on the retry and carries on if the connection still fails.
The script is still interactive in that mode.

The script exits with code 1 if it cannot connect, finds no valid address,
gets an end time before the start, or the test mailbox fails.

## Notes and limits

- The message is HTML-encoded and line breaks become `<br>`, so you type plain text.
- A message cannot contain a blank line, because an empty line ends the input.
- Addresses must be one per line; comma-separated lists are not split.
- Dates are parsed the same way on every Windows region setting.

## Troubleshooting

| Problem | Try |
|---------|-----|
| Connection fails | Check your admin role and that `Connect-ExchangeOnline` works on its own |
| "Invalid format" for a date | Use exactly `DD/MM/YYYY HH:MM AM/PM` with a two-digit hour, such as `09:00 AM` |
| A mailbox fails | Check the address exists and is in your admin scope; the error is printed beside it |
| Scripts are blocked | `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned` |

## Security notes

- No credentials are stored. Sign-in is handled by `Connect-ExchangeOnline`.
- The script installs a module from the PowerShell Gallery if it is missing; install it yourself first if your policy requires it.
- Changes are recorded in the Microsoft 365 audit log as your admin account.

## Project layout

```
Set-OutOfOffice.ps1   The script
CONTRIBUTING.md       How to contribute
docs/assets/          README images
```

## Testing

There are no automated tests. Try it with a test mailbox first; the script's
own first-mailbox check is there for the same reason.

## Contributing and licence

See [CONTRIBUTING.md](CONTRIBUTING.md). MIT licence, see [LICENSE](LICENSE).
