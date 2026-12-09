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

# Service accounts that must never get a license
$excludedUpnPrefixes = @("Sync_", "ADToAADSyncServiceAccount", "MSOL_", "AAD_")

# Login to MgGraph
. "$PSScriptRoot\Connect-ToGraph.ps1"

# Get unlicensed members (synced and cloud-only); JobTitle/UsageLocation are fetched in the same query
try {
	$unlicensedUsers = Get-MgUser `
		-Filter "assignedLicenses/`$count eq 0 and userType eq 'Member'" `
		-ConsistencyLevel eventual -CountVariable unlicensedUserCount -All `
		-Property Id, DisplayName, UserPrincipalName, JobTitle, UsageLocation `
		-ErrorAction Stop
} catch {
	# Close the log before exiting, otherwise the next run cannot append to it
	Write-Warning "Failed to get users from Microsoft Graph: $($_.Exception.Message)"
	Stop-Transcript
	exit 1
}

Write-Host "Unlicensed users: $unlicensedUserCount"

$ok = 0; $skipped = 0; $failed = 0

foreach ($user in $unlicensedUsers) {
	$upn = $user.UserPrincipalName

	if ($excludedUpnPrefixes | Where-Object { $upn.StartsWith($_, [System.StringComparison]::OrdinalIgnoreCase) }) {
		Write-Host "Skip (service account): $upn"
		$skipped++
		continue
	}

	Write-Host "Processing user: $($user.DisplayName) ($upn) - Title: $($user.JobTitle)"

	try {
		# UsageLocation is required for license assignment; the API call is skipped when it is
		# already set to the configured value
		if ($user.UsageLocation -ne $usageLocation) {
			Write-Host "  Setting UsageLocation to '$usageLocation'"
			Update-MgUser -UserId $user.Id -UsageLocation $usageLocation -ErrorAction Stop
		}

		# Users with the configured job title receive both licenses; other users receive one.
		$licensesToAssign = @(@{ SkuId = $licenseSkuId_student })
		if ($user.JobTitle -eq $workerJobTitle) {
			Write-Host "  Assigning both licenses"
			$licensesToAssign += @{ SkuId = $licenseSkuId_worker }
		} else {
			Write-Host "  Assigning one license"
		}

		# A just-set UsageLocation is not visible to every Graph replica at once, so the license call
		# may fail with "invalid usage location": wait and repeat (5, 10, 15 s)
		for ($attempt = 1; ; $attempt++) {
			try {
				Set-MgUserLicense -UserId $user.Id -AddLicenses $licensesToAssign -RemoveLicenses @() -ErrorAction Stop | Out-Null
				break
			} catch {
				if ($attempt -ge 4 -or $_.Exception.Message -notmatch 'usage location') { throw }
				Write-Host "  UsageLocation not applied yet, retry in $(5 * $attempt) s"
				Start-Sleep -Seconds (5 * $attempt)
			}
		}
		$ok++
	} catch {
		Write-Warning "  Failed for ${upn}: $($_.Exception.Message)"
		$failed++
	}
}

Write-Host "Done. Licensed: $ok, skipped: $skipped, failed: $failed"
Stop-Transcript
