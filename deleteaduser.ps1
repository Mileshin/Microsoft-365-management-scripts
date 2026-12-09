[CmdletBinding(SupportsShouldProcess=$true, ConfirmImpact='High')]
param(
	# Confirmation of a large removal (e.g. at the end of the academic year): if more than
	# $maxDeletesPerRun deletions are planned, nothing is deleted and the planned list with its
	# total is written to the log. After checking the list, run the script once by hand with
	# -ConfirmDeleteCount <that total>. If the plan has changed since (the total differs),
	# nothing is deleted again.
	[int]$ConfirmDeleteCount = -1
)

$date = Get-Date -Format "yyyy-MM-dd"
Start-Transcript -Path "C:\taskscheduller\logs\deleteuserinad-$date.log" -Append
Import-Module ActiveDirectory

######## Edit Here ########

# Path to create users in
$path = $env:M365_AD_USER_SEARCH_BASE

# Connection string to SQL Server database
$connectionString = $env:M365_SQL_CONNECTION_STRING
$sourceTable = $env:M365_SQL_SOURCE_TABLE
$upnDomain = $env:M365_UPN_DOMAIN

if ([string]::IsNullOrWhiteSpace($path) -or [string]::IsNullOrWhiteSpace($connectionString) -or [string]::IsNullOrWhiteSpace($sourceTable) -or [string]::IsNullOrWhiteSpace($upnDomain)) {
	throw "Set M365_AD_USER_SEARCH_BASE, M365_SQL_CONNECTION_STRING, M365_SQL_SOURCE_TABLE, and M365_UPN_DOMAIN before running this script."
}

# REMOVED rows of users that were created in AD
$sql="SELECT DISTINCT
    l.PRID AS sAMAccountName
FROM
    $sourceTable l
WHERE
    COALESCE(l.CustomAttribute3, '0') = 'REMOVED'
    AND l.CustomAttribute10 = 'ExistInAd';"

# Fuse: if more deletions than this are planned in one run, NOTHING is deleted (a mass REMOVED
# marking may be a mistake). The planned list is written to the log; if it is correct, run the
# script once by hand with -ConfirmDeleteCount <planned total>.
$maxDeletesPerRun = 100

# OUs where users may be deleted (sub-OUs included). The user is searched in the whole domain,
# but deleted only if it is inside one of these OUs (protection against deleting a service/admin account).
# Add OUs here if users are moved out of the main OU.
$allowedPaths = @($path)
###########################

function Test-InAllowedOU([string]$dn) {
	# The user must be inside one of $allowedPaths, including sub-OUs (same rule as in
	# changeuseraliases_GraphApi.ps1).
	foreach ($p in $allowedPaths) {
		if ($dn -like "*,$p") { return $true }
	}
	return $false
}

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

# Escape a value for an LDAP filter (RFC 4515)
function ConvertTo-LdapFilterValue([string]$value) {
	$value.Replace('\', '\5c').Replace('*', '\2a').Replace('(', '\28').Replace(')', '\29').Replace("`0", '\00')
}

# Pre-flight: AD must be readable. If searches returned nothing because of missing rights or a
# DC problem, every REMOVED row would look "not found in AD" and its SQL record would be deleted.
$probeError = $null
try {
	$probe = @(Get-ADUser -SearchBase $path -LDAPFilter "(objectClass=user)" -ResultSetSize 1 -ErrorAction Stop)
} catch {
	$probe = @()
	$probeError = $_
}
if ($probe.Count -eq 0) {
	Write-Error "AD check failed: no users visible in $path ($probeError). Nothing is deleted."
	Stop-Transcript
	exit 1
}

$cn = New-Object System.Data.SqlClient.SqlConnection
$cn.ConnectionString = $connectionString
$cn.Open()
try {
	# 1. Read the rows (the reader is closed before any DELETE, one connection is enough)
	$cmd = $cn.CreateCommand()
	$cmd.CommandText = $sql
	$cmd.CommandTimeout = 600
	$table = New-Object System.Data.DataTable
	$table.Load($cmd.ExecuteReader())

	# 2. Plan what to do with every row
	$plan = New-Object System.Collections.Generic.List[object]
	foreach ($row in $table.Rows) {
		$raw = $row.sAMAccountName
		$sAMAccountName = if ($raw -is [System.DBNull]) { '' } else { ([string]$raw).Trim() }
		if (-not $sAMAccountName) {
			Write-Warning "Row with empty PRID skipped"
			continue
		}

		# Search the whole domain by sAMAccountName, CN or UPN: old accounts may have CN = PRID
		# but a different sAMAccountName.
		$v = ConvertTo-LdapFilterValue $sAMAccountName
		$ldap = "(&(objectClass=user)(|(sAMAccountName=$v)(cn=$v)(userPrincipalName=$v@$upnDomain)))"
		try {
			$found = @(Get-ADUser -LDAPFilter $ldap -ErrorAction Stop)
		} catch {
			Write-Error "AD lookup failed for '$sAMAccountName': $_"
			continue
		}
		$bySam = @($found | Where-Object { $_.SamAccountName -eq $sAMAccountName })

		if ($found.Count -eq 0) {
			# Not found by sAMAccountName, CN or UPN anywhere in the domain: the account is really gone
			# (deleted by hand or never created). Only the SQL row is cleaned up.
			$plan.Add([pscustomobject]@{ Prid = $sAMAccountName; Action = 'DeleteRowOnly'; DN = $null })
		} elseif ($bySam.Count -ne 1) {
			# Only a sAMAccountName match is deleted. A CN/UPN-only match may be a different
			# (renamed/legacy) account: it is reported for manual check, nothing is deleted.
			Write-Warning "User '$sAMAccountName' has no exact sAMAccountName match; CN/UPN matches: $(($found | ForEach-Object DistinguishedName) -join '; '). Not deleted, SQL record kept, check manually."
		} elseif (-not (Test-InAllowedOU $bySam[0].DistinguishedName)) {
			Write-Warning "User '$sAMAccountName' is outside allowed OUs ($($bySam[0].DistinguishedName)), not deleted. Add its OU to `$allowedPaths if it must be deleted."
		} else {
			$plan.Add([pscustomobject]@{ Prid = $sAMAccountName; Action = 'DeleteAD'; DN = $bySam[0].DistinguishedName })
		}
	}

	# 3. Fuse against a mass deletion by mistake
	$adCount = @($plan | Where-Object { $_.Action -eq 'DeleteAD' }).Count
	$rowOnlyCount = @($plan | Where-Object { $_.Action -eq 'DeleteRowOnly' }).Count
	$total = $adCount + $rowOnlyCount
	Write-Host "Planned: $adCount AD account(s) to delete, $rowOnlyCount SQL record(s) of users already missing in AD."
	if ($adCount -gt $maxDeletesPerRun -or $rowOnlyCount -gt $maxDeletesPerRun) {
		if ($ConfirmDeleteCount -eq $total) {
			Write-Warning "Mass deletion of $total confirmed by -ConfirmDeleteCount."
		} else {
			$plan | ForEach-Object { Write-Host "  planned: $($_.Action) $($_.Prid) $($_.DN)" }
			Write-Error "$total deletions planned (more than $maxDeletesPerRun): NOTHING is deleted. Check the list above; if it is correct, run the script once by hand with -ConfirmDeleteCount $total."
			$plan.Clear()
		}
	}

	# 4. Delete
	foreach ($p in $plan) {
		if (-not $PSCmdlet.ShouldProcess("User '$($p.Prid)' ($($p.Action)) and its source SQL record", "Delete")) {
			continue
		}

		if ($p.Action -eq 'DeleteAD') {
			write-host "Deleting user account..." $p.Prid
			try {
				# Remove-ADObject -Recursive also removes child objects (e.g. ActiveSync devices),
				# Remove-ADUser fails on them with "leaf object" error.
				Remove-ADObject -Identity $p.DN -Recursive -Confirm:$false -ErrorAction Stop
			} catch {
				Write-Error "Failed to delete AD user '$($p.Prid)': $_"
				continue
			}
		} else {
			Write-Host "User not found in AD by sAMAccountName/CN/UPN, removing SQL record..." $p.Prid
		}

		$cmd2 = $cn.CreateCommand()
		$cmd2.CommandText = @"
DELETE $sourceTable
WHERE PRID = @PRID
"@
		$paramPrid = $cmd2.Parameters.Add("@PRID", [System.Data.SqlDbType]::VarChar, 50)
		$paramPrid.Value = [string]$p.Prid

		try {
			$rows = Invoke-SqlWithRetry $cmd2
			if ($rows -eq 0) {
				Write-Warning "SQL DELETE matched 0 rows for PRID='$($p.Prid)'. Check PRID type/whitespace in $sourceTable."
			} else {
				Write-Host "Record for user $($p.Prid) was deleted"
			}
		} catch {
			Write-Error "SQL DELETE failed for PRID='$($p.Prid)': $_"
		} finally {
			$cmd2.Dispose()
		}
	}
}
finally {
	$cn.Close()
	Stop-Transcript
}
