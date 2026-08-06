$date = Get-Date -Format "yyyy-MM-dd"
Start-Transcript -Path "C:\taskscheduller\logs\setlicense-$date.log" -Append

# Tenant-specific licensing settings are supplied at run time.
$workerSkuId = $env:M365_WORKER_SKU_ID
$studentSkuId = $env:M365_STUDENT_SKU_ID
$usageLocation = $env:M365_USAGE_LOCATION
$workerJobTitle = $env:M365_WORKER_JOB_TITLE

if ([string]::IsNullOrWhiteSpace($workerSkuId) -or [string]::IsNullOrWhiteSpace($studentSkuId) -or [string]::IsNullOrWhiteSpace($usageLocation) -or [string]::IsNullOrWhiteSpace($workerJobTitle)) {
    throw "Set M365_WORKER_SKU_ID, M365_STUDENT_SKU_ID, M365_USAGE_LOCATION, and M365_WORKER_JOB_TITLE before running this script."
}

$licenseSkuId_worker = [guid]::Parse($workerSkuId)
$licenseSkuId_student = [guid]::Parse($studentSkuId)

# Login to MgGraph
. "$PSScriptRoot\Connect-ToGraph.ps1"

# Get users without licenses
$unlicensedUsers = Get-MgUser -Filter "assignedLicenses/`$count eq 0 and userType eq 'Member'" -ConsistencyLevel eventual -CountVariable unlicensedUserCount -All

# Assign licenses to unlicensed users
foreach ($user in $unlicensedUsers) {
    # Get user details to check the title
    $userDetails = Get-MgUser -UserId $user.Id
    
	# Output user information
    Write-Host "Processing user: $($userDetails.DisplayName) ($($userDetails.UserPrincipalName)) - Title: $($userDetails.JobTitle)"
	$licensesToAssign = @()
	$licensesToRemove = @() # Empty array for licenses to remove
	
	Write-Host "Setting UsageLocation to '$usageLocation' for: $($user.UserPrincipalName)"
	Update-MgUser -UserId $user.Id -UsageLocation $usageLocation
	
    # Users with the configured job title receive both licenses; other users receive one.
    if ($userDetails.jobTitle -eq $workerJobTitle) {
        # Assign both licenses
        Write-Host "Assigning both licenses to: $($userDetails.UserPrincipalName)"
        $licensesToAssign += New-Object Microsoft.Graph.PowerShell.Models.MicrosoftGraphAssignedLicense -Property @{ SkuId = $licenseSkuId_worker }
        $licensesToAssign += New-Object Microsoft.Graph.PowerShell.Models.MicrosoftGraphAssignedLicense -Property @{ SkuId = $licenseSkuId_student }
    } else {
        # Assign only one license
        Write-Host "Assigning one license to: $($userDetails.UserPrincipalName)"
        $licensesToAssign += New-Object Microsoft.Graph.PowerShell.Models.MicrosoftGraphAssignedLicense -Property @{ SkuId = $licenseSkuId_student }
    }
	
	Set-MgUserLicense -UserId $user.Id -AddLicenses $licensesToAssign -RemoveLicenses $licensesToRemove
    
}
Stop-Transcript
