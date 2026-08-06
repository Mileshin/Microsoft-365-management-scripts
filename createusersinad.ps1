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


		# Create Active Directory User Account
		New-ADUser -sAMAccountName $sAMAccountName -Name $sAMAccountName -Path $path -otherAttributes $otherAttributes -Enable $true -AccountPassword $password 

		# Set that user ExistInAd to database
        $cmd2 = New-Object System.Data.SqlClient.SqlCommand
        $cmd2.CommandText = "UPDATE $sourceTable SET CustomAttribute10=@ExistInAd, CustomAttribute12=@PWDNOSEND WHERE PRID = @PRID"
        $cmd2.Parameters.Add((New-Object Data.SqlClient.SqlParameter("@ExistInAd", "ExistInAd")))
        $cmd2.Parameters.Add((New-Object Data.SqlClient.SqlParameter("@PWDNOSEND", "PWDNOSEND")))
        $cmd2.Parameters.Add((New-Object Data.SqlClient.SqlParameter("@PRID", $sAMAccountName)))
        $cmd2.connection = $cn
        $cmd2.ExecuteNonQuery()

    } 
}
$dr.Close()
$cn.Close()

#Stop-Transcript
