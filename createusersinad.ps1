$date = Get-Date -Format "yyyy-MM-dd"
#Start-Transcript -Path "C:\taskscheduller\logs\createuserinad-$date.log" -Append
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

# Select statement to return new user accounts
# Needs to return "sAMAccountName", "Password" & "DateAdd" columns
# Note: Other columns names should match AD attribute same
$sql = @"
SELECT
	l.PRID AS sAMAccountName,
	l.PRID + '@' + '$upnDomain' AS userPrincipalName,
	ISNULL(FirstName, '') + ' ' + ISNULL(SecondName, '') AS givenName,
	ISNULL(LastName, '') AS sn,
	l.Title AS title,
	l.WindowsLiveID AS mail,
	l.CustomAttribute11 AS Password,
	ISNULL(LastName, '') + ' ' + ISNULL(FirstName, '') + ' ' + ISNULL(SecondName, '') AS DisplayName,
	l.DateAdd AS DateAdd
FROM
	$sourceTable l
WHERE
	(l.CustomAttribute3 IS NULL OR l.CustomAttribute3 != 'REMOVED')
	AND l.DateAdd >= DATEADD(DAY, -7, GETDATE())
	AND ISNULL(l.CustomAttribute10, '') <> 'ExistInAd'
"@

# Columns of the SELECT that are NOT AD attributes (not passed to New-ADUser -OtherAttributes)
$nonAdColumns = @("Password", "sAMAccountName", "DateAdd")

# Open database connection
$cn = new-object system.data.sqlclient.sqlconnection
$cn.ConnectionString = $connectionString
$cn.Open()

# Read users for database: all rows into memory first, the reader is closed before any UPDATE
# (an open reader keeps locks on the source table; together with other writers this leads to deadlocks).
$cmd = $cn.CreateCommand()
$cmd.CommandText = $sql
$cmd.CommandTimeout = 600
$table = New-Object System.Data.DataTable
$table.Load($cmd.ExecuteReader())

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

function Get-ADUserBySam([string]$sam) {
	# Search the whole domain by sAMAccountName (unique per domain), not by Name inside one OU:
	# otherwise a user that exists elsewhere makes New-ADUser fail with "already exists".
	# LDAP filter with escaped value (RFC 4515): a quote or bracket in PRID must not break the filter
	$v = $sam.Replace('\', '\5c').Replace('*', '\2a').Replace('(', '\28').Replace(')', '\29').Replace("`0", '\00')
	Get-ADUser -LDAPFilter "(&(objectClass=user)(sAMAccountName=$v))" -Properties Enabled, pwdLastSet, whenCreated -ErrorAction Stop
}

# Password of the current row (CustomAttribute11) as SecureString, $null if it is empty
function Get-RowPassword {
	$plain = $row["Password"]
	if ($plain -is [System.DBNull] -or [string]::IsNullOrWhiteSpace([string]$plain)) { return $null }
	ConvertTo-SecureString -AsPlainText ([string]$plain) -Force
}

foreach ($row in $table.Rows) {
	# Get value of sAMAccountName column
	$sAMAccountName = ([string]$row["sAMAccountName"]).Trim()
	if (-not $sAMAccountName) {
		Write-Warning "Row with empty PRID skipped"
		continue
	}
	$dateAddValue = $row["DateAdd"]
	$dateAdd = if ($dateAddValue -is [System.DBNull]) { $null } else { [DateTime]$dateAddValue }

	try {
		$aduser = Get-ADUserBySam $sAMAccountName
	} catch {
		Write-Error "AD lookup failed for '$sAMAccountName': $_"
		continue
	}
    $syncSql = $false
    if (!$aduser) {
		# Get value password column (converted to secure string for New-ADUser Cmdlet)
		$password = Get-RowPassword
		if (-not $password) {
			Write-Error "Empty password (CustomAttribute11) for '$sAMAccountName', skipping"
			continue
		}

		write-host "Creating user account..." $sAMAccountName

		$otherAttributes = New-Object System.Collections.HashTable

		# Create a hash table of attribute names and attribute values
		# Used to populate other attributes.
        foreach ($column in $table.Columns) {
            $attribute = $column.ColumnName
            $value = $row[$column]
            # NULL / empty values make New-ADUser fail, skip them
            if ($attribute -notin $nonAdColumns -and $value -isnot [System.DBNull] -and -not [string]::IsNullOrWhiteSpace([string]$value)) {
                $otherAttributes[$attribute] = ([string]$value).Trim()
            }
        }

		try {
			New-ADUser -sAMAccountName $sAMAccountName -Name $sAMAccountName -Path $path -otherAttributes $otherAttributes -Enable $true -AccountPassword $password -ErrorAction Stop
			$syncSql = $true
		} catch {
			# If the password is rejected, AD still creates the account (disabled, without password).
			# It is not flagged now: the next run finds it and finishes it (see the branch below).
			Write-Error "Failed to create AD user '$sAMAccountName': $_"
		}
    } elseif ($aduser.DistinguishedName -notlike "*,$path") {
		# Same sAMAccountName outside our OU: this account was not created for this row.
		# Flagging it would send the user an e-mail with CustomAttribute11, which is not its password.
		Write-Warning "User '$sAMAccountName' already exists outside $path ($($aduser.DistinguishedName)): not flagged, check it manually (fix_existinad.ps1 report)."
    } elseif ($dateAdd -and $aduser.whenCreated -lt $dateAdd.AddDays(-1)) {
		# The account is older than the SQL row (e.g. the person returned and the source system added a new row
		# with a new password): its password is not CustomAttribute11. Not flagged, same reason as above.
		# (1 day margin: DateAdd is SQL Server time, whenCreated is converted to local time.)
		Write-Warning "User '$sAMAccountName' was created in AD at $($aduser.whenCreated), before the row was added ($dateAdd): old account, not flagged, check it manually."
    } elseif (-not $aduser.Enabled -and $aduser.pwdLastSet -eq 0) {
		# Created half-way by a previous run (New-ADUser created the object, but setting the password failed):
		# finish it with the row's password; flag it only if that works.
		$password = Get-RowPassword
		if (-not $password) {
			Write-Error "Empty password (CustomAttribute11) for '$sAMAccountName', cannot finish the account"
			continue
		}
		try {
			Set-ADAccountPassword -Identity $aduser -Reset -NewPassword $password -ErrorAction Stop
			Enable-ADAccount -Identity $aduser -ErrorAction Stop
			Write-Warning "User '$sAMAccountName' was created partially; password set and account enabled."
			$syncSql = $true
		} catch {
			Write-Error "User '$sAMAccountName' exists but is disabled and has no password, cannot finish it: $_"
		}
    } else {
		if (-not $aduser.Enabled) {
			Write-Warning "User '$sAMAccountName' exists but is disabled."
		}
		Write-Host "User already exists in AD, syncing SQL flags..." $sAMAccountName
		$syncSql = $true
    }

	if ($syncSql) {
        $cmd2 = $cn.CreateCommand()
        $cmd2.CommandText = "UPDATE $sourceTable SET CustomAttribute10=@ExistInAd, CustomAttribute12=@PWDNOSEND WHERE PRID = @PRID"
        $null = $cmd2.Parameters.Add("@ExistInAd", [System.Data.SqlDbType]::VarChar, 50)
        $cmd2.Parameters["@ExistInAd"].Value = 'ExistInAd'
        $null = $cmd2.Parameters.Add("@PWDNOSEND", [System.Data.SqlDbType]::VarChar, 50)
        $cmd2.Parameters["@PWDNOSEND"].Value = 'PWDNOSEND'
        $null = $cmd2.Parameters.Add("@PRID", [System.Data.SqlDbType]::VarChar, 50)
        $cmd2.Parameters["@PRID"].Value = [string]$sAMAccountName
		try {
			$rows = Invoke-SqlWithRetry $cmd2
			if ($rows -eq 0) {
				Write-Warning "SQL UPDATE matched 0 rows for PRID='$sAMAccountName'. Check PRID type/whitespace in $sourceTable."
			}
		} catch {
			Write-Error "SQL UPDATE failed for PRID='$sAMAccountName': $_"
		} finally {
			$cmd2.Dispose()
		}
    }
}
$cn.Close()

#Stop-Transcript
