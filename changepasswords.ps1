# Parameters for user and password
param(
    [string]$UPN,
    [string]$Password
)

# Called by achangeo365pwd.py over SSH.
# The caller treats ANY stdout containing "Success" as a successful change. Therefore stdout gets
# only fixed texts: "Success" or "Error: <reason>" (no UPN, no exception text); details go to
# the log file.
#
# Note: for users synchronized from on-premises Active Directory (Azure AD Connect with password
# hash synchronization) the password is managed on-premises. A password set through Graph for such
# an account may be overwritten or not usable for sign-in: reset it in Active Directory instead.

# Domain of the accepted UPNs
$domain = $env:M365_UPN_DOMAIN
if ([string]::IsNullOrWhiteSpace($domain)) {
    Write-Host "Error: M365_UPN_DOMAIN is not set"
    exit 1
}

# Optional ownership check: when the SQL source is configured, an account whose UPN local part is
# an alias claimed in the source table must belong to the owner of that alias (see README).
$connectionString = $env:M365_SQL_CONNECTION_STRING
$sourceTable = $env:M365_SQL_SOURCE_TABLE
$requireAliasOwnership = -not ([string]::IsNullOrWhiteSpace($connectionString) -or [string]::IsNullOrWhiteSpace($sourceTable))

$logFile = "C:\taskscheduller\logs\changepasswords-$(Get-Date -Format 'yyyy-MM-dd').log"

function Write-Log([string]$message) {
    try {
        Add-Content -Path $logFile -Value ("{0} {1}" -f (Get-Date -Format 's'), $message) -Encoding UTF8 -ErrorAction Stop
    } catch {}
}

function Exit-WithError([string]$reason, [string]$details) {
    Write-Log "ERROR upn='$UPN': $reason. $details"
    Write-Host "Error: $reason"
    exit 1
}

# PRIDs of the non-removed source rows that claim this alias (CustomAttribute9)
function Get-AliasOwners([string]$alias) {
    $cn = New-Object System.Data.SqlClient.SqlConnection $connectionString
    try {
        $cn.Open()
        $cmd = $cn.CreateCommand()
        $cmd.CommandText = "SELECT LTRIM(RTRIM(PRID)) FROM $sourceTable WHERE CustomAttribute9 = @Alias AND ISNULL(CustomAttribute3, '') <> 'REMOVED'"
        $null = $cmd.Parameters.Add("@Alias", [System.Data.SqlDbType]::NVarChar, 50)
        $cmd.Parameters["@Alias"].Value = $alias
        $reader = $cmd.ExecuteReader()
        while ($reader.Read()) { [string]$reader.GetValue(0) }
        $reader.Close()
    } finally {
        $cn.Close()
    }
}

# 1. Arguments (-cnotmatch: case-sensitive, otherwise .NET lets non-ASCII letters such as
#    U+0130 or the Kelvin sign U+212A match [A-Za-z])
if ($UPN -cnotmatch "^[A-Za-z0-9._-]+@$([regex]::Escape($domain))$" -or [string]::IsNullOrEmpty($Password)) {
    Exit-WithError "invalid arguments" ""
}
$localPart = $UPN.Split('@')[0]

# 2. Owner of the UPN according to the source table (CustomAttribute9 = alias):
#    alias@domain -> exactly one non-removed row must claim the alias;
#    PRID@domain  -> the person's own address, but no OTHER row may claim these digits as an
#                    alias (then the UPN may lead to another person's account).
$ownerPrid = $null
if ($requireAliasOwnership) {
    try {
        $owners = @(Get-AliasOwners $localPart)
    } catch {
        Exit-WithError "database check failed" $_.Exception.Message
    }
    if ($localPart -cmatch '^[0-9]+$') {
        $others = @($owners | Where-Object { $_ -ne $localPart })
        if ($others.Count -gt 0) {
            Exit-WithError "account ownership check failed" "'$localPart' is used as an alias by PRID(s): $($others -join ', ')"
        }
        $ownerPrid = $localPart
    } else {
        if ($owners.Count -ne 1) {
            Exit-WithError "account ownership check failed" "alias '$localPart' is claimed by $($owners.Count) rows: $($owners -join ', ')"
        }
        $ownerPrid = $owners[0]
        if (-not $ownerPrid) {
            Exit-WithError "account ownership check failed" "alias '$localPart' is claimed by a row with empty PRID"
        }
    }
}

# 3. Login to MgGraph.
# Write-Host of Connect-ToGraph is hidden (6>): it prints "Successfully connected...".
# Errors stay visible on stderr.
try {
    . "$PSScriptRoot\Connect-ToGraph.ps1" 6> $null
    # Connect-MgGraph may only write a non-terminating error: check that we are really connected
    if (-not (Get-MgContext)) { throw "no Graph context after Connect-MgGraph" }
} catch {
    Exit-WithError "cannot connect to Microsoft Graph" $_.Exception.Message
}

# Graph cmdlets write non-terminating errors by default: -ErrorAction Stop is required,
# otherwise catch is never reached and "Success" is printed even when nothing was changed.
try {
    $user = Get-MgUser -UserId $UPN -Property Id, UserPrincipalName, OnPremisesSamAccountName, ProxyAddresses -ErrorAction Stop
} catch {
    Exit-WithError "user lookup failed" $_.Exception.Message
}

# 4. The account must belong to the owner: a synced account must be the owner's AD account;
#    a cloud account must carry the owner's PRID@domain address (as UPN or secondary address)
if ($requireAliasOwnership) {
    $ownerAddress = "$ownerPrid@$domain"
    if ($user.OnPremisesSamAccountName -and $user.OnPremisesSamAccountName -ne $ownerPrid) {
        Exit-WithError "account ownership check failed" "synced account sam='$($user.OnPremisesSamAccountName)' is not PRID $ownerPrid"
    }
    $belongs = ($user.OnPremisesSamAccountName -eq $ownerPrid) -or
               ($user.UserPrincipalName -eq $ownerAddress) -or
               (@($user.ProxyAddresses | Where-Object { $_ -eq "smtp:$ownerAddress" }).Count -gt 0)
    if (-not $belongs) {
        Exit-WithError "account ownership check failed" "account sam='$($user.OnPremisesSamAccountName)' is not PRID $ownerPrid and has no address $ownerAddress"
    }
}

# 5. Update user password via Microsoft Graph API
try {
    $userPasswordProfile = @{
        ForceChangePasswordNextSignIn = $true
        Password = $Password
    }
    Update-MgUser -UserId $user.Id -PasswordProfile $userPasswordProfile -ErrorAction Stop
} catch {
    Exit-WithError "password change failed" $_.Exception.Message
}

Write-Log "OK upn='$UPN': password changed"
Write-Host "Success"
