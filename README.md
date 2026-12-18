# ad-stale-account-report

Read-only PowerShell report of stale Active Directory accounts: users and computers that have not signed in for N days. Writes a CSV and a one-page HTML report an IT manager can forward.

## Why

Every domain collects accounts nobody uses: leavers whose accounts were never disabled, service accounts created for a project that ended, computer objects from machines that were reimaged or scrapped. They are the accounts nobody is watching, and they are exactly what an auditor asks about.

This tool answers one question with evidence: **which accounts have not been used in N days, and where do they live in the directory?** It never changes anything.

## What it reports

| Column | Meaning |
| --- | --- |
| Account | Display name |
| Logon name | sAMAccountName |
| Type | User or Computer |
| Status | `Stale`, `Never signed in`, or `Disabled` |
| Last seen (UTC) | `lastLogonTimestamp` (the replicated attribute) |
| Days | Days since that timestamp |
| Created (UTC) | `whenCreated` |
| OU | Where the object sits |

The HTML report adds four counters: accounts in report, stale, never signed in, disabled.

## Requirements

- Windows PowerShell 5.1 or PowerShell 7 on Windows for AD mode. No RSAT module is needed; it reads the directory over ADSI.
- Read access to the domain you query.
- CSV mode runs on any platform.

## Usage

```powershell
# Whole domain, default threshold 90 days
.\Invoke-AdStaleAccountReport.ps1 -Domain contoso.com

# Users and computers, 120 days, start from one OU
.\Invoke-AdStaleAccountReport.ps1 -Domain contoso.com -Days 120 -IncludeComputers -SearchBase 'OU=Egypt,DC=contoso,DC=com'

# Include disabled accounts too (useful before a cleanup)
.\Invoke-AdStaleAccountReport.ps1 -Domain contoso.com -IncludeDisabled

# No domain at hand: run it on an export you already have
.\Invoke-AdStaleAccountReport.ps1 -InputCsv .\samples\sample-accounts.csv -Days 90 -OutputPath .\out
```

Output defaults to `ad-stale-accounts-<yyyy-MM-dd>.csv` and `.html` in the current folder.

### CSV mode columns

`Domain, SamAccountName, DisplayName, ObjectType, Enabled, LastLogonTimestamp, WhenCreated, DistinguishedName`

`LastLogonTimestamp` is the raw AD value (a FILETIME integer). `WhenCreated` is the AD generalized time (`20240115093012.0Z`). Both are what a plain `Get-ADUser -Properties *` export gives you.

## Self-test

```powershell
.\Invoke-AdStaleAccountReport.ps1 -SelfTest
```

28 checks over the pure logic: FILETIME and generalized-time parsing, DN-to-OU parsing (including escaped commas), day maths, status decisions, HTML escaping, row filtering and sorting. It needs no domain and no Windows.

## What it prints

Real run against the sample export in this repository:

```
PS> .\Invoke-AdStaleAccountReport.ps1 -InputCsv .\samples\sample-accounts.csv -Days 90 -OutputPath .\out

Accounts checked : 6
Rows in report   : 4
CSV              : ./out.csv
HTML             : ./out.html
```

`out.csv`:

```
"SamAccountName","DisplayName","ObjectType","Status","LastSeen","DaysSince","Created","Ou"
"svc-backup","Backup service","User","Never signed in","","","2023-05-20 00:00","OU=Service Accounts,DC=contoso,DC=com"
"a.smith","Ahmed Smith","User","Stale","2025-11-01 19:15","412","2019-03-11 00:00","OU=Sales,OU=Egypt,DC=contoso,DC=com"
"PC-OLD01$","PC-OLD01","Computer","Stale","2026-04-22 19:15","240","2018-09-01 00:00","OU=Workstations,DC=contoso,DC=com"
"m.hassan","Mona Hassan","User","Stale","2026-09-14 19:15","95","2021-07-02 00:00","OU=Finance,DC=contoso,DC=com"
```

The HTML report is the same data with four counters (accounts in report, stale, never signed in, disabled) and the status coloured per row.

## Notes and limits

- Staleness uses `lastLogonTimestamp`, which AD replicates with up to a 14-day lag. That is fine for a 90-day question and not fine for a 3-day one. For exact last-logon data, query each domain controller's `lastLogon`.
- Accounts with no `lastLogonTimestamp` show as `Never signed in` rather than being silently treated as old.
- Disabled accounts are excluded unless you ask for them.
- Read-only. There is no cleanup, no `Disable-ADAccount`, nothing that writes to the directory.

## License

MIT. See [LICENSE](LICENSE).
