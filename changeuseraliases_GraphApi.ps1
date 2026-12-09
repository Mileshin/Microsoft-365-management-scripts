$date = Get-Date -Format "yyyy-MM-dd"
Start-Transcript -Path "C:\taskscheduller\logs\createuseraliases-$date.log" -Append

Import-Module ActiveDirectory

# Path to create users in
$path = $env:M365_AD_USER_SEARCH_BASE

# Connection string to SQL Server database
$connectionString = $env:M365_SQL_CONNECTION_STRING
$sourceTable = $env:M365_SQL_SOURCE_TABLE
$upnDomain = $env:M365_UPN_DOMAIN

if ([string]::IsNullOrWhiteSpace($path) -or [string]::IsNullOrWhiteSpace($connectionString) -or [string]::IsNullOrWhiteSpace($sourceTable) -or [string]::IsNullOrWhiteSpace($upnDomain)) {
	throw "Set M365_AD_USER_SEARCH_BASE, M365_SQL_CONNECTION_STRING, M365_SQL_SOURCE_TABLE, and M365_UPN_DOMAIN before running this script."
}

# Optional: PRIDs that must never get an alias, e.g. M365_EXCLUDED_PRIDS='153276,159126'.
# Only digits and commas are accepted because the list is inserted into the SQL text.
$excludedPridFilter = ''
if (-not [string]::IsNullOrWhiteSpace($env:M365_EXCLUDED_PRIDS)) {
	if ($env:M365_EXCLUDED_PRIDS -cnotmatch '^[0-9]+(\s*,\s*[0-9]+)*$') {
		throw "M365_EXCLUDED_PRIDS must be a comma-separated list of numbers."
	}
	# Quoted values: PRID is a character column, a numeric literal would force a conversion
	# and prevent index use.
	$excludedList = ($env:M365_EXCLUDED_PRIDS -split ',' | ForEach-Object { "'" + $_.Trim() + "'" }) -join ', '
	$excludedPridFilter = "AND l.PRID NOT IN ($excludedList)"
}

# Select statement to return user accounts whose alias is not applied yet
# Needs to return "sAMAccountName" & "Alias" columns
$sql=@"
SELECT DISTINCT
    l.PRID AS sAMAccountName,
    l.PRID + '@' + '$upnDomain' AS userPrincipalName,
    l.CustomAttribute9 AS Alias
FROM
    $sourceTable l
WHERE
    l.CustomAttribute9 IS NOT NULL
    $excludedPridFilter
    AND l.CustomAttribute10 = 'ExistInAd'
    AND COALESCE(l.CustomAttribute3, '0') != 'REMOVED'
    AND l.CustomAttribute13 IS NULL;
"@

# Open database connection
$cn = new-object system.data.sqlclient.sqlconnection
$cn.ConnectionString = $connectionString
$cn.Open()

# Read all rows into memory first and close the reader. An open reader keeps locks on the
# source-table index that the UPDATE below changes (CustomAttribute13): with other writers
# (e.g. scheduled jobs) running at the same time this ended in deadlocks.
$cmd = $cn.CreateCommand()
$cmd.CommandText = $sql
$cmd.CommandTimeout = 600
$table = New-Object System.Data.DataTable
$table.Load($cmd.ExecuteReader())
Write-Host "Rows to process: $($table.Rows.Count)"

# Runs a write command; repeats it when SQL Server chose it as a deadlock victim (error 1205)
function Invoke-SqlWithRetry($command, [int]$attempts = 3) {
    for ($i = 1; ; $i++) {
        try {
            return $command.ExecuteNonQuery()
        } catch {
            $sqlError = $_.Exception
            while ($sqlError -and $sqlError -isnot [System.Data.SqlClient.SqlException]) { $sqlError = $sqlError.InnerException }
            if ($sqlError -and $sqlError.Number -eq 1205 -and $i -lt $attempts) {
                Start-Sleep -Seconds (2 * $i)
                continue
            }
            throw
        }
    }
}

# Login to MgGraph
. "$PSScriptRoot\Connect-ToGraph.ps1"

# Role addresses that must never become a person's alias
$reservedAliases = @('admin', 'administrator', 'root', 'postmaster', 'hostmaster', 'webmaster', 'abuse',
                     'noc', 'security', 'noreply', 'no-reply', 'mailer-daemon')

# "Not found" (404) from Graph; any other error (throttling, auth, network) is a real error
function Test-GraphNotFound($errorRecord) {
    $errorRecord.Exception.Message -match 'Request_ResourceNotFound|NotFound|does not exist'
}

# The tenant refuses a query itself (missing permission or unsupported filter) or the cmdlet is
# missing: not a per-user problem. (Exception type, not text: PowerShell messages are localized.)
function Test-GraphConfigError($errorRecord) {
    ($errorRecord.Exception -is [System.Management.Automation.CommandNotFoundException]) -or
    ($errorRecord.Exception.Message -match 'Authorization_RequestDenied|Insufficient privileges|Request_UnsupportedQuery|Unsupported Query|Invalid filter')
}

# A cloud check is switched off for the rest of the run (with one warning) if the tenant refuses it,
# so that a missing permission does not block every alias.
$script:checkCloudProxies = $true
$script:checkCloudGroups = $true

# Get-MgGroup is in another Graph module (Microsoft.Graph.Groups) than the cmdlets used before:
# if it is not installed or does not load, groups are not checked (one warning), aliases still work.
try {
    Import-Module Microsoft.Graph.Groups -ErrorAction Stop
} catch {
    Write-Warning "Microsoft.Graph.Groups is not available: cloud group addresses are NOT checked in this run ($($_.Exception.Message))"
    $script:checkCloudGroups = $false
}

# Other cloud objects that already use the address: secondary address (proxyAddresses) of another
# user, or address of a group (Microsoft 365 group, distribution list). Returns their descriptions.
# Throws on transient Graph errors (the row is then retried on the next run).
function Get-CloudAddressHolders([string]$address, [string]$ownId) {
    $holders = @()
    foreach ($prefix in @('smtp:', 'SMTP:')) {
        $flt = "proxyAddresses/any(p:p eq '$prefix$address')"
        if ($script:checkCloudProxies) {
            try {
                $holders += @(Get-MgUser -Filter $flt -ConsistencyLevel eventual -CountVariable proxyUserCount -All -Property Id, UserPrincipalName -ErrorAction Stop |
                    Where-Object { $_.Id -ne $ownId } | ForEach-Object { "user $($_.UserPrincipalName)" })
            } catch {
                if (-not (Test-GraphConfigError $_)) { throw }
                Write-Warning "Secondary addresses of cloud users are NOT checked in this run: $($_.Exception.Message)"
                $script:checkCloudProxies = $false
            }
        }
        if ($script:checkCloudGroups) {
            try {
                $holders += @(Get-MgGroup -Filter $flt -ConsistencyLevel eventual -CountVariable proxyGroupCount -All -Property Id, DisplayName -ErrorAction Stop |
                    ForEach-Object { "group $($_.DisplayName)" })
            } catch {
                if (-not (Test-GraphConfigError $_)) { throw }
                Write-Warning "Cloud group addresses are NOT checked in this run (needs Group.Read.All): $($_.Exception.Message)"
                $script:checkCloudGroups = $false
            }
        }
    }
    $holders | Select-Object -Unique
}

foreach ($row in $table.Rows) {
	# Get value of sAMAccountName column
    $sAMAccountName = ([string]$row["sAMAccountName"]).Trim()
    $alias = ([string]$row["Alias"]).Trim()
    if (-not $sAMAccountName -or -not $alias) {
        Write-Warning "Row with empty PRID/alias skipped (PRID='$sAMAccountName')"
        continue
    }
    # Alias becomes the local part of UPN/e-mail: ASCII letters, digits, '_' and '-', dots only
    # between parts (no leading, trailing or double dot), at most 64 characters. Not only digits:
    # such addresses belong to PRIDs (another person's PRID@domain). Not a role address.
    # -cnotmatch (case-sensitive): with IgnoreCase .NET lets e.g. U+0130 (dotted capital I) and the
    # Kelvin sign U+212A match [A-Za-z].
    if ($alias.Length -gt 64 -or $alias -cnotmatch '^[A-Za-z0-9_-]+(\.[A-Za-z0-9_-]+)*$' -or
        $alias -cmatch '^[0-9]+$' -or $alias -in $reservedAliases) {
        Write-Warning "Invalid alias '$alias' for PRID '$sAMAccountName' (allowed: A-Z a-z 0-9 _ - and dots between parts, max 64; not only digits; not a role address), skipped."
        continue
    }

    $Sam = "$sAMAccountName@$upnDomain"
    $SamAlias = "$alias@$upnDomain"

    # 1. AD account. Read first: its current UPN is also a key to find the cloud user.
    try {
        $adUser = Get-ADUser -Identity $sAMAccountName -Properties ProxyAddresses, UserPrincipalName -ErrorAction Stop
    } catch {
        Write-Error "AD lookup failed for '$sAMAccountName': $_"
        continue
    }
    # Only accounts in the managed OU are renamed (protection for service/foreign accounts)
    if ($adUser.DistinguishedName -notlike "*,$path") {
        Write-Warning "AD user '$sAMAccountName' is outside $path ($($adUser.DistinguishedName)), skipped."
        continue
    }

    # 2. Cloud user. Candidates: the current AD UPN first (the cloud follows AD, so usually it is
    #    found at once and no 404 errors fill the log), then the new alias and PRID@domain.
    #    The AD UPN also covers an older alias that was already synced to the cloud before the
    #    alias was changed in the source (then neither PRID@ nor the new alias exists in the cloud).
    $candidates = New-Object System.Collections.Generic.List[string]
    foreach ($c in @([string]$adUser.UserPrincipalName, $SamAlias, $Sam)) {
        if ($c -and -not ($candidates -contains $c)) { $candidates.Add($c) }
    }

    $user = $null
    $foundBy = $null
    $lookupError = $null
    foreach ($upnToTry in $candidates) {
        try {
            $user = Get-MgUser -UserId $upnToTry -Property Id, UserPrincipalName, OnPremisesSamAccountName -ErrorAction Stop
            $foundBy = $upnToTry
            break
        } catch {
            if (-not (Test-GraphNotFound $_)) {
                $lookupError = $_.Exception.Message
                break
            }
        }
    }
    if ($lookupError) {
        Write-Error "Graph lookup failed for PRID '$sAMAccountName': $lookupError"
        continue
    }
    if (-not $user) {
        Write-Host "Error: User not found in Office 365 by $($candidates -join ', ')"
        continue
    }
    # The cloud user must be this PRID. Checked by OnPremisesSamAccountName whenever it is set,
    # also when found by PRID@domain (that address may have been given to someone else).
    # A user found by an alias UPN without OnPremisesSamAccountName cannot be confirmed.
    if ($user.OnPremisesSamAccountName) {
        if ($user.OnPremisesSamAccountName -ne $sAMAccountName) {
            Write-Warning "UPN $foundBy belongs to another user ('$($user.OnPremisesSamAccountName)'), PRID '$sAMAccountName' skipped."
            continue
        }
    } elseif ($foundBy -ne $Sam) {
        Write-Warning "Cloud user $foundBy has no OnPremisesSamAccountName, cannot confirm it is PRID '$sAMAccountName', skipped."
        continue
    }
    # The new alias UPN must not belong to another cloud user
    if ($user.UserPrincipalName -ne $SamAlias) {
        try {
            $other = Get-MgUser -UserId $SamAlias -Property Id -ErrorAction Stop
            if ($other.Id -ne $user.Id) {
                Write-Warning "Alias $SamAlias is already used by another cloud user, PRID '$sAMAccountName' skipped."
                continue
            }
        } catch {
            if (-not (Test-GraphNotFound $_)) {
                Write-Error "Graph lookup failed for ${SamAlias}: $($_.Exception.Message)"
                continue
            }
        }
    }
    # ...nor be a secondary address of another cloud user or the address of a cloud group
    # (otherwise sync hits a duplicate: the address goes to quarantine or the UPN is replaced)
    try {
        $cloudHolders = @(Get-CloudAddressHolders $SamAlias $user.Id)
    } catch {
        Write-Error "Graph check of $SamAlias failed: $($_.Exception.Message)"
        continue
    }
    if ($cloudHolders.Count -gt 0) {
        Write-Warning "Alias $SamAlias is already used in the cloud by: $($cloudHolders -join '; '). PRID '$sAMAccountName' skipped."
        continue
    }

    # 3. AD: the alias must be free; change AD only if it does not have the alias yet
    try {
        # AD does not enforce unique UPN/e-mail: make sure no OTHER object already has the alias
        # (alias is validated above, it has no LDAP special characters)
        $owners = @(Get-ADObject -LDAPFilter "(|(userPrincipalName=$SamAlias)(proxyAddresses=smtp:$SamAlias)(mail=$SamAlias))" -ErrorAction Stop |
            Where-Object { $_.DistinguishedName -ne $adUser.DistinguishedName })
        if ($owners.Count -gt 0) {
            Write-Warning "Alias $SamAlias is already used in AD by: $(($owners | ForEach-Object DistinguishedName) -join '; '). PRID '$sAMAccountName' skipped."
            continue
        }

        # Rows are re-checked on every run until the cloud UPN is changed:
        # do not rewrite AD if it already has the alias (UPN + primary SMTP + old address).
        $primary = @($adUser.ProxyAddresses | Where-Object { $_.StartsWith('SMTP:', [System.StringComparison]::Ordinal) })
        $adDone = ($adUser.UserPrincipalName -eq $SamAlias) -and
                  ($primary.Count -eq 1) -and ($primary[0].Substring(5) -eq $SamAlias) -and
                  (@($adUser.ProxyAddresses | Where-Object { $_ -eq "smtp:$Sam" }).Count -gt 0)
        if ($adDone) {
            Write-Host "AD already has alias for $sAMAccountName, checking cloud UPN..."
        } else {
            # Keep existing addresses: demote the current primary (SMTP:) to secondary (smtp:),
            # then add the alias as primary and the old UPN as secondary.
            $proxy = New-Object System.Collections.Generic.List[string]
            foreach ($addr in $adUser.ProxyAddresses) {
                if ($addr -like "smtp:*") {
                    $plain = $addr.Substring(5)
                    if ($plain -in @($SamAlias, $Sam)) { continue }   # re-added below
                    $proxy.Add("smtp:$plain")
                } else {
                    $proxy.Add($addr)                                   # x500:, sip: etc. unchanged
                }
            }
            $proxy.Add("SMTP:$SamAlias")
            $proxy.Add("smtp:$Sam")

            Set-ADUser -Identity $adUser -Replace @{ProxyAddresses = [string[]]$proxy} -UserPrincipalName $SamAlias -ErrorAction Stop
            Write-Host "AD updated for $sAMAccountName -> $SamAlias"
        }
    } catch {
        Write-Error "Failed to update AD user '$sAMAccountName': $_"
        continue
    }

    # 4. Cloud UPN: try to change it directly; for synced users this may be refused and the UPN
    #    comes from AD through Azure AD Connect. The SQL flag is written ONLY when the cloud UPN
    #    is really the alias, otherwise the row is re-checked on the next run.
    if ($user.UserPrincipalName -ne $SamAlias) {
        try {
            Update-MgUser -UserId $user.Id -UserPrincipalName $SamAlias -ErrorAction Stop
            Write-Host "Cloud UPN changed: $($user.UserPrincipalName) -> $SamAlias"
        } catch {
            Write-Warning "Cloud UPN for $sAMAccountName is still $($user.UserPrincipalName), waiting for AD sync; will re-check next run. ($($_.Exception.Message))"
            continue
        }
    }

    # 5. Update the status in the database: AD and cloud both have the alias.
    #    Only if CustomAttribute9 still holds the alias that was applied: another writer may have
    #    written a newer alias meanwhile (rows were read at the start of the run). Then the flag is
    #    not set and the next run applies the new alias.
    $cmd2 = $cn.CreateCommand()
    $cmd2.CommandText = "UPDATE $sourceTable SET CustomAttribute13 = @AliasChanged WHERE PRID = @PRID AND CustomAttribute9 = @Alias"
    $null = $cmd2.Parameters.Add("@AliasChanged", [System.Data.SqlDbType]::VarChar, 50)
    $cmd2.Parameters["@AliasChanged"].Value = 'AliasChanged'
    $null = $cmd2.Parameters.Add("@PRID", [System.Data.SqlDbType]::VarChar, 50)
    $cmd2.Parameters["@PRID"].Value = [string]$sAMAccountName
    $null = $cmd2.Parameters.Add("@Alias", [System.Data.SqlDbType]::NVarChar, 50)
    $cmd2.Parameters["@Alias"].Value = [string]$row["Alias"]   # value as read from the table, not trimmed
    try {
        $rows = Invoke-SqlWithRetry $cmd2
        if ($rows -eq 0) {
            Write-Warning "SQL UPDATE matched 0 rows for PRID='$sAMAccountName': the alias in the source table changed during the run (or the row is gone); will be re-checked next run."
        } else {
            Write-Host "AliasChanged set for $sAMAccountName ($SamAlias)"
        }
    } catch {
        Write-Error "SQL UPDATE failed for PRID='$sAMAccountName': $_"
    } finally {
        $cmd2.Dispose()
    }
}
$cn.Close()

Stop-Transcript
