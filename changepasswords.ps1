# Parameters for user and password
param(
    [string]$UPN,
    [string]$Password
)

# Login to MgGraph
. "$PSScriptRoot\Connect-ToGraph.ps1"

try {
    $user = Get-MgUser -UserId $UPN
    Write-Host "User found: $UPN"

    # Update user password via Microsoft Graph API
    $userPasswordProfile = @{
        ForceChangePasswordNextSignIn = $true
        Password = $Password
    }

    # Perform the password update
    Update-MgUser -UserId $UPN -PasswordProfile $userPasswordProfile

    Write-Host "Success"
} catch {
    Write-Host "Error: User $UPN not found in Microsoft Graph"
}
