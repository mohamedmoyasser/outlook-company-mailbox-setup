# Setup Outlook Company Mailbox (GUI)

A small PowerShell + WinForms tool that prepares a company mailbox in **Outlook classic** in one click: it creates (or reuses) an Outlook profile, puts the mail in a PST file on the partition you choose, adds a copy-to-self rule and a copy-of-sent rule, and sets how long mail stays on the server.

It was written for service desks and IT admins who onboard staff on a POP3/IMAP company mail host and are tired of walking each user through Outlook's account wizard.

## What it does

Two modes:

**1. New company profile** — creates a new Outlook profile named after a short company code (for example `ACME`) that contains:

- a POP3 account with the address and servers you type in
- a PST file on the partition you pick, set as the Delivery Location for that account
- the "leave mail on the server" settings you choose

It builds a PRF file in memory and imports it with `outlook.exe /importprf`, which is the supported way to create a profile non-interactively. Your current Outlook profile is not touched and the Windows default profile is not changed. A PRF file cannot carry a password (Microsoft blocks it), so the script then writes the password into the new profile encrypted with DPAPI, the same way Outlook stores it when "Remember password" is ticked. If Outlook still asks the first time, the user types the password once and ticks the box.

**2. Add to the current Outlook profile** — for an account that is already in Outlook: it adds the PST and the rules and sets the server copy options, without creating a profile or asking for a password.

There is also a **Preview only** switch that runs all the checks and prints what it would do without changing anything.

## What it sets up

| Item | Detail |
| --- | --- |
| Profile | New profile per company code, or the current one |
| Data file | `X:\<domain folder>\<first name> <CODE> MM-YYYY.pst`, on the partition you choose |
| Delivery | The new PST becomes the account's delivery location (optionally the default data file) |
| Rule 1 | Every outgoing message is copied (Cc) to the same address, so the user keeps a copy on the server side |
| Rule 2 | A copy of every sent item is filed in a chosen folder |
| Server copy | Leave on server forever, or leave and remove after N days (5-30) |
| Log | On-screen log of every step, with manual steps and problems listed at the end |

## Requirements

- Windows PowerShell 5.1 or PowerShell 7 on Windows
- Outlook classic desktop (Office 2016, 2019 or 2021). The new Outlook for Windows is not supported.
- The mailbox must be a POP3 account with a POP3 and SMTP server
- Write access to the target partition for the PST

## Quick start

1. Download the two files into one folder.
2. Double-click `Setup-OutlookCompanyMailbox-GUI.bat` (or run `powershell -ExecutionPolicy Bypass -File .\Setup-OutlookCompanyMailbox-GUI.ps1`).
3. Fill in the address, password, company code, servers and partition, pick the mode, press **Run**.
4. Read the log at the end: it lists anything left to do by hand.

Nothing is installed and nothing is left behind: no service, no scheduled task, no registry keys outside the Outlook profile itself.

## Fields

- **Email address** — the full address; the local part also names the PST.
- **Password** — used in the new-profile mode only, kept in memory, written into the profile encrypted with DPAPI. It is never written to a file or to the log.
- **Company code** — 1-10 letters or digits, defaults to the first three letters of the domain. It becomes the profile name and part of the PST name.
- **Domain folder name** — the folder under the partition that holds the PST, defaults to the mail domain.
- **POP3 / SMTP server and ports** — ports default to 995 and 465 with SSL on.
- **Partition** — any local fixed drive with enough free space; the tool shows free space per drive and picks a sensible default.
- **Mode** — new profile, current profile, or preview only.

## How it works

- Profile creation is a PRF file written to a temp folder and imported with `outlook.exe /importprf`; the temp file is deleted afterwards.
- The password is encrypted with `ProtectedData` (DPAPI, current user) and written to the profile's `POP3 Password` value.
- The PST is attached through the Outlook object model (`MAPI` namespace, `Stores`), and delivery location is set for the account.
- Rules are created through the Outlook rules collection, and any rule with the same name is replaced first, so re-running the tool is safe.
- Server copy settings are read and written as the profile's POP3 binary values.

## Self-test

The script ships with a logic self-test that needs no Outlook and no window:

```powershell
powershell -ExecutionPolicy Bypass -File .\Setup-OutlookCompanyMailbox-GUI.ps1 -SelfTest
```

It exercises the pure helpers (address normalisation, company code, PST naming, path joining, drive picking, PRF generation, server copy planning) with 53 checks and prints PASS/FAIL for each. All 53 checks pass on PowerShell 7.4.6.

## What it prints

Real output of the logic self-test (`-SelfTest`, PowerShell 7.4.6):

```
== Logic self-test ==
  PASS  valid email
  PASS  company code: contoso.com
  PASS  PST name
  PASS  PRF: no password
  PASS  PRF: PST is the DefaultStore
  PASS  PRF: LeaveOnServer
  PASS  PRF: SMTP off uses incoming server
  ...
All good: 53 checks passed.
```

In the window, a run ends with a log of what was done and anything left for a human:

```
1) Profile "ACME" created from the PRF file.
2) PST created: D:\Outlook\contoso.com\j ACME 12-2026.pst
3) Delivery location set to that PST.
4) Password written into the profile (DPAPI).
5) Rule "CC self on send" created.
6) Rule "Copy sent to folder" created.
Finished successfully.
```

## Limitations

- POP3 only; IMAP and Exchange/Microsoft 365 accounts are not created by the tool.
- The rules are client-side rules and need Outlook to be running to fire.
- The password step depends on the Outlook build; on some builds Outlook ignores the DPAPI value and asks once.
- Windows only. The GUI needs .NET Framework WinForms.

## License

MIT. See [LICENSE](LICENSE).
