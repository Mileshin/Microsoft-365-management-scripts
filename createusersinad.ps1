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
# Needs to return "sAMAccountName" & "Password" columns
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
	ISNULL(LastName, '') + ' ' + ISNULL(FirstName, '') + ' ' + ISNULL(SecondName, '') AS DisplayName
FROM 
	$sourceTable l
WHERE 
	(l.CustomAttribute3 IS NULL OR l.CustomAttribute3 != 'REMOVED')
	AND l.DateAdd >= DATEADD(DAY, -7, GETDATE())
"@

# Open database connection 
$cn = new-object system.data.sqlclient.sqlconnection
$cn.ConnectionString = $connectionString
$cn.Open()

# Separate connection for UPDATE while the SELECT DataReader is open (MARS is not enabled by default).
$cnUpdate = New-Object System.Data.SqlClient.SqlConnection
$cnUpdate.ConnectionString = $connectionString
$cnUpdate.Open()

# Read users for database
$cmd = New-Object System.Data.SqlClient.SqlCommand
$cmd.CommandText = $sql
$cmd.connection = $cn
$cmd.CommandTimeout = 600
$dr = $cmd.ExecuteReader()

$sAMAccountNameOrdinal = $dr.GetOrdinal("sAMAccountName")
$PasswordOrdinal = $dr.GetOrdinal("Password")

# Read all users from ad
$adusers = Get-ADUser -Filter * -SearchBase $path

while ($dr.Read()) {
	# Get value of sAMAccountName column
	$sAMAccountName = $dr.GetValue($sAMAccountNameOrdinal)
	# Get user from user list
	$aduser = $adusers | Where-Object { $_.Name -eq $sAMAccountName }
	#write-host "Check user account..." $sAMAccountName
    $syncSql = $false
    if (!$aduser) {
		# Get value password column (converted to secure string for New-ADUser Cmdlet)
		$password = ConvertTo-SecureString -AsPlainText $dr.GetValue($PasswordOrdinal) -Force
		
		write-host "Creating user account..." $sAMAccountName

		$otherAttributes = New-Object System.Collections.HashTable

		# Create a hash table of attribute names and attribute values
		# Used to populate other attributes. 
        for ($i=0; $i -le $dr.FieldCount - 1; $i++) {
            $attribute = $dr.GetName($i)
            if ($attribute -notin @("Password", "SAMAccountName")) {
                $otherAttributes[$attribute] = $dr.GetValue($i)
            }
        }

		try {
			New-ADUser -sAMAccountName $sAMAccountName -Name $sAMAccountName -Path $path -otherAttributes $otherAttributes -Enable $true -AccountPassword $password
			$syncSql = $true
		} catch {
			Write-Error "Failed to create AD user '$sAMAccountName': $_"
		}
    } else {
		Write-Host "User already exists in AD, syncing SQL flags..." $sAMAccountName
		$syncSql = $true
    }

	if ($syncSql) {
        $cmd2 = New-Object System.Data.SqlClient.SqlCommand
        $cmd2.CommandText = "UPDATE $sourceTable SET CustomAttribute10=@ExistInAd, CustomAttribute12=@PWDNOSEND WHERE PRID = @PRID"
        $cmd2.Connection = $cnUpdate
        $null = $cmd2.Parameters.Add((New-Object Data.SqlClient.SqlParameter("@ExistInAd", [System.Data.SqlDbType]::VarChar, 50))).Value = 'ExistInAd'
        $null = $cmd2.Parameters.Add((New-Object Data.SqlClient.SqlParameter("@PWDNOSEND", [System.Data.SqlDbType]::VarChar, 50))).Value = 'PWDNOSEND'
        $paramPrid = $cmd2.Parameters.Add((New-Object Data.SqlClient.SqlParameter("@PRID", [System.Data.SqlDbType]::VarChar, 50)))
        $paramPrid.Value = [string]$sAMAccountName
		try {
			$rows = $cmd2.ExecuteNonQuery()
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
$dr.Close()
$cn.Close()
$cnUpdate.Close()

#Stop-Transcript
