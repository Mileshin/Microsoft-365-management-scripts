# Microsoft 365 management scripts

PowerShell and Python utilities for common on-premises Active Directory, SQL Server, and Microsoft 365 administration tasks. They are provided as examples: review, test, and adapt them for a non-production environment before use.

## Security and public sharing

This repository contains no credentials or organization-specific configuration. Do not commit client secrets, connection strings, host names, user data, exported tenant configuration, or generated logs.

`Connect-ToGraph.ps1` reads Microsoft Graph application credentials from environment variables:

```powershell
$env:M365_GRAPH_APP_ID = '<application-client-id>'
$env:M365_GRAPH_TENANT_ID = '<tenant-id>'
$env:M365_GRAPH_CLIENT_SECRET = '<client-secret>'
```

Use a secret manager or your CI/CD platform's secret store in production. Rotate a credential immediately if it was ever committed or shared outside its intended audience.

Scripts that use Active Directory and SQL Server also require these environment variables:

```powershell
$env:M365_AD_USER_SEARCH_BASE = 'OU=Users,DC=example,DC=com'
$env:M365_SQL_CONNECTION_STRING = 'Server=sql.example.com;Database=Identity;Integrated Security=True;'
$env:M365_SQL_SOURCE_TABLE = 'dbo.IdentitySource'
$env:M365_UPN_DOMAIN = 'example.com'
$env:M365_WORKER_SKU_ID = '<worker-license-sku-guid>'
$env:M365_STUDENT_SKU_ID = '<student-license-sku-guid>'
$env:M365_USAGE_LOCATION = 'US'
$env:M365_WORKER_JOB_TITLE = 'Employee'
```

`M365_SQL_SOURCE_TABLE` is inserted into SQL statements, so set it only to a trusted, administrator-controlled table name.

Optional settings for `achangeo365pwd.py` (the host key must already be in `known_hosts`):

```powershell
$env:M365_REMOTE_HOST = 'windows-host.example.com'
$env:M365_REMOTE_USERNAME = '<ssh-user>'
$env:M365_REMOTE_PASSWORD_SCRIPT = 'C:\taskscheduller\changepasswords.ps1'
```

Optional settings:

```powershell
# changeuseraliases_GraphApi.ps1: PRIDs that must never get an alias (digits and commas only)
$env:M365_EXCLUDED_PRIDS = '153276,159126'
```

## Source table

The scripts expect a table with these columns: `PRID` (character, the AD `sAMAccountName`), `FirstName`, `SecondName`, `LastName`, `Title`, `WindowsLiveID`, `DateAdd`, and `CustomAttribute3` (`REMOVED` marks a deleted person), `CustomAttribute9` (requested alias), `CustomAttribute10` (`ExistInAd`: account created), `CustomAttribute11` (initial password), `CustomAttribute12` (`PWDNOSEND` / `PWDSEND`), `CustomAttribute13` (`AliasChanged`: alias applied).

Keep `PRID` a character column and always compare it with a character value (`'123'`, not `123`): a numeric literal forces an implicit conversion, the query scans the whole table, and concurrent writers can deadlock. Add an index on `PRID`:

```sql
CREATE INDEX IX_Source_PRID ON dbo.IdentitySource (PRID);
```

If other jobs write to the same table (for example a scheduled job that sets aliases), commit after every small batch there: a long transaction keeps row locks for minutes and blocks these scripts. The scripts read their rows into memory before writing and retry a write once SQL Server picks it as a deadlock victim (error 1205), but they cannot fix a long-running writer.

## Prerequisites

- PowerShell 7 or Windows PowerShell with the ActiveDirectory module where applicable.
- Microsoft Graph PowerShell SDK (`Microsoft.Graph`).
- Permission to manage the relevant Microsoft Graph resources, Active Directory objects, and SQL Server data.
- Python 3 and `paramiko` only for `achangeo365pwd.py`.

## Scripts

| Script | Purpose |
| --- | --- |
| `Connect-ToGraph.ps1` | Authenticates to Microsoft Graph using an app registration. |
| `createusersinad.ps1` | Creates missing Active Directory users from a SQL source. |
| `deleteaduser.ps1` | Deletes AD users and their source records; supports `-WhatIf` and prompts for confirmation. |
| `changeuseraliases_GraphApi.ps1` | Updates AD proxy addresses, UPNs, and Microsoft 365 UPNs from a SQL source. |
| `changepasswords.ps1` | Updates a Microsoft 365 user's password through Graph. Prints only `Success` or `Error: <reason>`, logs details to a file, and checks account ownership when the SQL source is configured. For users synchronized from on-premises AD, reset the password in AD instead. |
| `createusersinad.ps1` | Creates missing Active Directory users from a SQL source and sets the `ExistInAd` flag. Looks users up in the whole domain, finishes half-created accounts, and does not flag foreign or older accounts that happen to share the `sAMAccountName`. |
| `deleteaduser.ps1` | Deletes AD users and their source records; supports `-WhatIf` and prompts for confirmation. Deletes only exact `sAMAccountName` matches inside the managed OU, refuses to run if AD is not readable, and deletes nothing when more than 100 removals are planned unless you pass `-ConfirmDeleteCount <total>`. |
| `changeuseraliases_GraphApi.ps1` | Updates AD proxy addresses, UPNs, and Microsoft 365 UPNs from a SQL source. Validates aliases, checks that the alias is free in AD and in the cloud (users, secondary addresses, groups), and sets `AliasChanged` only when the alias in the source did not change during the run. Needs `Microsoft.Graph.Groups` for the group check (skipped with a warning if missing). |
| `changepasswords.ps1` | Updates a Microsoft 365 user's password. Avoid passing passwords on a command line in production. |
| `setlicense_GraphApi.ps1` | Assigns Microsoft 365 licenses to unlicensed member users, skips service accounts, and retries while a new usage location propagates. Configure the SKU IDs and location for your tenant. |
| `enable_sshd.ps1` | Installs and enables the Windows OpenSSH Server. |
| `logcleaner.ps1` | Removes old task logs. |
| `achangeo365pwd.py` | Runs the password script remotely over SSH, using a known-hosts check. Arguments are validated and passed through `-EncodedCommand`, so they cannot inject commands. |

The previous Azure AD Connect synchronization export was intentionally excluded: such exports are environment-specific and can disclose internal connector identifiers and directory topology. Export a fresh configuration from the target environment when needed.

## License

This project is available under the [MIT License](LICENSE).

## Operational notes

- Run destructive scripts with `-WhatIf` first, for example: `./deleteaduser.ps1 -WhatIf`.
- Verify SQL queries against a copy of production data before enabling writes.
- The scripts write operational details to console and, in some cases, local transcripts. Store and protect logs appropriately.
- Review Graph permissions under least privilege and periodically remove unused credentials and app registrations.
