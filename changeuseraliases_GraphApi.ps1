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

# Select statement to return new user accounts
# Needs to return "sAMAccountName" & "Password" columns
# Note: Other columns names should match AD attribute same
$sql=@"
SELECT DISTINCT 
    l.PRID AS sAMAccountName, 
    l.PRID + '@' + '$upnDomain' AS userPrincipalName, 
    l.CustomAttribute9 AS Alias 
FROM 
    $sourceTable l
WHERE 
    l.CustomAttribute9 IS NOT NULL
    AND l.PRID NOT IN (153276, 159126, 149545, 145744)
    AND l.CustomAttribute10 = 'ExistInAd'
    AND COALESCE(l.CustomAttribute3, '0') != 'REMOVED'
    AND l.CustomAttribute13 IS NULL;
"@

# Open database connection 
$cn = new-object system.data.sqlclient.sqlconnection
$cn.ConnectionString = $connectionString
$cn.Open()

$cnUpdate = New-Object System.Data.SqlClient.SqlConnection
$cnUpdate.ConnectionString = $connectionString
$cnUpdate.Open()

# Read users for database
$cmd = New-Object System.Data.SqlClient.SqlCommand
$cmd.CommandText = $sql
$cmd.connection = $cn
$cmd.CommandTimeout = 600
$dr = $cmd.ExecuteReader()

# Login to MgGraph
. "$PSScriptRoot\Connect-ToGraph.ps1"

$colCount = $dr.FieldCount
$sAMAccountNameOrdinal = $dr.GetOrdinal("sAMAccountName")
$AliasOrdinal = $dr.GetOrdinal("Alias")

while ($dr.Read()) {
	# Get value of sAMAccountName column
    $sAMAccountName = $dr["sAMAccountName"]
    $alias = $dr["Alias"]
	
    $Sam = "$sAMAccountName@$upnDomain"
    $SamAlias = "$alias@$upnDomain"

    try {
        # Try to get the user from Microsoft Graph using the UserPrincipalName (UPN)
        $user = Get-MgUser -UserId $Sam -ErrorAction Stop

        # If the user exists, proceed with changes
        if ($user) {
            # Update ProxyAddresses in Active Directory
            Set-ADUser -Identity $sAMAccountName -Replace @{ProxyAddresses = "SMTP:$SamAlias"}
            Set-ADUser -Identity $sAMAccountName -Add @{ProxyAddresses = "smtp:$Sam"}

            # Update the UserPrincipalName (UPN) in Active Directory
            Set-ADUser -Identity $sAMAccountName -UserPrincipalName $SamAlias

            # Update the UPN in Office 365 via Microsoft Graph
            Update-MgUser -UserId $Sam -UserPrincipalName $SamAlias

            # Update the status in the database to reflect that the alias was changed
			$cmd2 = New-Object System.Data.SqlClient.SqlCommand
			$cmd2.CommandText = "UPDATE $sourceTable SET CustomAttribute13 = @AliasChanged WHERE PRID = @PRID"
            $cmd2.Connection = $cnUpdate
            $null = $cmd2.Parameters.Add((New-Object Data.SqlClient.SqlParameter("@AliasChanged", [System.Data.SqlDbType]::VarChar, 50))).Value = 'AliasChanged'
            $paramPrid = $cmd2.Parameters.Add((New-Object Data.SqlClient.SqlParameter("@PRID", [System.Data.SqlDbType]::VarChar, 50)))
            $paramPrid.Value = [string]$sAMAccountName
			try {
				$rows = $cmd2.ExecuteNonQuery()
				if ($rows -eq 0) {
					Write-Warning "SQL UPDATE matched 0 rows for PRID='$sAMAccountName'."
				}
			} catch {
				Write-Error "SQL UPDATE failed for PRID='$sAMAccountName': $_"
			} finally {
				$cmd2.Dispose()
			}
        }
    } catch {
        # Log error when user is not found in Office 365
        Write-Host "Error: User with UPN $Sam does not exist in Office 365"
    }
}
$dr.Close()
$cn.Close()
$cnUpdate.Close()

Stop-Transcript
