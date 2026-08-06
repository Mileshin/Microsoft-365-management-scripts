# Authentication values are intentionally read from the environment so they are
# never committed to source control.
$AppId = $env:M365_GRAPH_APP_ID
$TenantId = $env:M365_GRAPH_TENANT_ID
$ClientSecret = $env:M365_GRAPH_CLIENT_SECRET

# Function to connect to Microsoft Graph
function Connect-ToGraph {
    $missingSettings = @()
    foreach ($setting in @{
        'M365_GRAPH_APP_ID' = $AppId
        'M365_GRAPH_TENANT_ID' = $TenantId
        'M365_GRAPH_CLIENT_SECRET' = $ClientSecret
    }.GetEnumerator()) {
        if ([string]::IsNullOrWhiteSpace($setting.Value)) {
            $missingSettings += $setting.Key
        }
    }

    if ($missingSettings) {
        throw "Missing required environment variable(s): $($missingSettings -join ', ')"
    }

    # Convert client secret to a secure string
    $secureClientSecret = ConvertTo-SecureString $ClientSecret -AsPlainText -Force
    $credential = New-Object System.Management.Automation.PSCredential($AppId, $secureClientSecret)
    
    # Connect to Microsoft Graph
    Connect-MgGraph -TenantId $TenantId -ClientSecretCredential $credential -NoWelcome
    Write-Host "Successfully connected to Microsoft Graph"
}

# Call the function to establish the connection
Connect-ToGraph
