[CmdletBinding(SupportsShouldProcess=$true, ConfirmImpact='High')]
param()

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

# Select statement to return new user accounts
# Needs to return "sAMAccountName" & "Password" columns
# Note: Other columns names should match AD attribute same
$sql="SELECT DISTINCT 
    l.PRID AS sAMAccountName,
    l.PRID + '@' + '$upnDomain' AS userPrincipalName,
    ISNULL(l.FirstName, '') + ' ' + ISNULL(l.SecondName, '') AS givenName,
    ISNULL(l.LastName, '') AS sn,
    l.Title AS title,
    l.WindowsLiveID AS mail,
    l.CustomAttribute11 AS Password,
    ISNULL(l.LastName, '') + ' ' + ISNULL(l.FirstName, '') + ' ' + ISNULL(l.SecondName, '') AS DisplayName
FROM 
    $sourceTable l
WHERE 
    COALESCE(l.CustomAttribute3, '0') = 'REMOVED'
    AND l.CustomAttribute10 = 'ExistInAd';"
$info=0;
###########################

$cn = new-object system.data.sqlclient.sqlconnection
$cn.ConnectionString = $connectionString
$cn.Open()

# Separate connection for DELETE while the SELECT DataReader is open (MARS is not enabled by default).
$cnUpdate = New-Object System.Data.SqlClient.SqlConnection
$cnUpdate.ConnectionString = $connectionString
$cnUpdate.Open()

$cmd = New-Object System.Data.SqlClient.SqlCommand
$cmd.CommandText = $sql
$cmd.connection = $cn
$cmd.CommandTimeout = 600
$dr = $cmd.ExecuteReader()

$sAMAccountNameOrdinal = $dr.GetOrdinal("sAMAccountName")

# Read all users from ad
$adusers = Get-ADUser -Filter * -SearchBase $path

while ($dr.Read()) {
	# Get value of sAMAccountName column
	$sAMAccountName = $dr.GetValue($sAMAccountNameOrdinal)

	# Get user from user list
	$aduser = $adusers | Where-Object { $_.Name -eq $sAMAccountName }

    if ($aduser -and $PSCmdlet.ShouldProcess("Active Directory user '$sAMAccountName' and its source SQL record", "Delete")) {
		# Deleting user
		
		write-host "Deleting user account..." $sAMAccountName

		try {
			$aduser | Remove-ADUser -Confirm:$false
		} catch {
			Write-Error "Failed to delete AD user '$sAMAccountName': $_"
			continue
		}

		$cmd2 = New-Object System.Data.SqlClient.SqlCommand
		$cmd2.CommandText = @"
DELETE $sourceTable 
WHERE PRID = @PRID
"@
		$cmd2.Connection = $cnUpdate

		$paramPrid = $cmd2.Parameters.Add((New-Object Data.SqlClient.SqlParameter("@PRID", [System.Data.SqlDbType]::VarChar, 50)))
		$paramPrid.Value = [string]$sAMAccountName

		try {
			$rows = $cmd2.ExecuteNonQuery()
			if ($rows -eq 0) {
				Write-Warning "SQL DELETE matched 0 rows for PRID='$sAMAccountName'. Check PRID type/whitespace in $sourceTable."
			} else {
				Write-Host "Record for user $sAMAccountName was deleted"
			}
		} catch {
			Write-Error "SQL DELETE failed for PRID='$sAMAccountName': $_"
		} finally {
			$cmd2.Dispose()
		}
    } 
}
$dr.Close()
$cn.Close()
$cnUpdate.Close()

Stop-Transcript
