<#
.SYNOPSIS
Sets the Intune primary user to the most recent logged-on user, but only when different.

.DESCRIPTION
Retrieves Microsoft Intune managed Windows devices, checks the current primary user,
compares it to the most recent logged-on user from the managedDevice UsersLoggedOn
property, and updates only devices where they differ.

.PARAMETER Device
Filters devices by exact device name.

.PARAMETER DeviceContains
Filters devices where the device name contains a specific substring.

.PARAMETER All
Retrieves all Windows devices.

.PARAMETER Top
Limits the number of devices retrieved.

.PARAMETER WhatIf
Preview mode. Shows which devices would be updated without making changes.

.EXAMPLES
.\Set-IntunePrimaryUserFromLastLogon.ps1 -Device "Device123" -WhatIf

.\Set-IntunePrimaryUserFromLastLogon.ps1 -DeviceContains "LAPTOP" -Top 10 -WhatIf

.\Set-IntunePrimaryUserFromLastLogon.ps1 -All -WhatIf

.\Set-IntunePrimaryUserFromLastLogon.ps1 -All

.NOTES
Required Graph permissions/scopes:
- DeviceManagementManagedDevices.ReadWrite.All
- User.Read.All
- Directory.Read.All

Recommended first run:
.\Set-IntunePrimaryUserFromLastLogon.ps1 -All -WhatIf
#>

param (
    [string]$Device,
    [string]$DeviceContains,
    [int]$Top,
    [switch]$All,
    [switch]$WhatIf
)

# Require at least one targeting option
if (-not $Device -and -not $DeviceContains -and -not $All) {
    Write-Error "You must specify at least one of the following parameters: -Device, -DeviceContains, or -All."
    exit 1
}

# Required modules
$requiredModules = @(
    'Microsoft.Graph.Authentication',
    'Microsoft.Graph.Beta.DeviceManagement'
)

foreach ($module in $requiredModules) {
    if (-not (Get-Module -ListAvailable -Name $module)) {
        Write-Host "Installing module: $module"
        Install-Module -Name $module -Scope CurrentUser -Force
    }

    Import-Module -Name $module -ErrorAction Stop
}

# Connect to Microsoft Graph
if (-not (Get-MgContext)) {
    Connect-MgGraph -Scopes `
        "DeviceManagementManagedDevices.ReadWrite.All", `
        "User.Read.All", `
        "Directory.Read.All"
}

# Escape single quotes for OData filter strings
function Escape-ODataString {
    param ([string]$Value)
    return $Value.Replace("'", "''")
}

# Build device filter
if ($All) {
    $filter = "operatingSystem eq 'Windows'"
}
elseif ($Device) {
    $safeDevice = Escape-ODataString -Value $Device
    $filter = "deviceName eq '$safeDevice'"
}
elseif ($DeviceContains) {
    $safeDeviceContains = Escape-ODataString -Value $DeviceContains
    $filter = "contains(deviceName, '$safeDeviceContains')"
}

Write-Host "Filter Query: $filter" -ForegroundColor Cyan

# Retrieve devices
try {
    $deviceParams = @{
        Filter      = $filter
        ErrorAction = 'Stop'
    }

    if ($Top -gt 0) {
        $deviceParams.Top = $Top
    }
    else {
        $deviceParams.All = $true
    }

    $devices = Get-MgBetaDeviceManagementManagedDevice @deviceParams
}
catch {
    Write-Error "Failed to retrieve devices. Error: $_"
    exit 1
}

if (-not $devices -or $devices.Count -eq 0) {
    Write-Warning "No devices were retrieved. Check your filter criteria."
    exit 0
}

Write-Host "Devices retrieved: $($devices.Count)" -ForegroundColor Yellow

# Counters
$totalDevices              = 0
$alreadyUpToDateCount     = 0
$updatedCount             = 0
$wouldUpdateCount         = 0
$skippedNoLoggedOnUser    = 0
$skippedNoLoggedOnUserId  = 0
$failedCount              = 0

$results = @()

foreach ($d in $devices) {
    $totalDevices++

    Write-Host ""
    Write-Host "Processing device: $($d.DeviceName)" -ForegroundColor Green

    # Get the most recent logged-on user
    $lastLoggedOnUser = $null

    if ($d.UsersLoggedOn) {
        $lastLoggedOnUser = $d.UsersLoggedOn |
            Where-Object { $_.UserId } |
            Sort-Object {
                if ($_.LastLogOnDateTime) {
                    [datetime]$_.LastLogOnDateTime
                }
                else {
                    [datetime]::MinValue
                }
            } -Descending |
            Select-Object -First 1
    }

    if (-not $lastLoggedOnUser) {
        Write-Warning "No logged-on user found for device: $($d.DeviceName)"
        $skippedNoLoggedOnUser++

        $results += [PSCustomObject]@{
            DeviceName          = $d.DeviceName
            ManagedDeviceId     = $d.Id
            CurrentPrimaryUser  = $null
            LastLoggedOnUserId  = $null
            LastLogOnDateTime   = $null
            Action              = "Skipped - no logged-on user"
        }

        continue
    }

    if (-not $lastLoggedOnUser.UserId) {
        Write-Warning "Logged-on user found, but UserId is missing for device: $($d.DeviceName)"
        $skippedNoLoggedOnUserId++

        $results += [PSCustomObject]@{
            DeviceName          = $d.DeviceName
            ManagedDeviceId     = $d.Id
            CurrentPrimaryUser  = $null
            LastLoggedOnUserId  = $null
            LastLogOnDateTime   = $lastLoggedOnUser.LastLogOnDateTime
            Action              = "Skipped - logged-on user missing UserId"
        }

        continue
    }

    $lastLoggedOnUserId = $lastLoggedOnUser.UserId

    # Get current primary user from Intune relationship endpoint
    try {
        $primaryUserUri = "https://graph.microsoft.com/beta/deviceManagement/managedDevices('$($d.Id)')/users"
        $primaryUserResponse = Invoke-MgGraphRequest -Method GET -Uri $primaryUserUri -ErrorAction Stop

        $currentPrimaryUser = $primaryUserResponse.value | Select-Object -First 1
        $currentPrimaryUserId = $currentPrimaryUser.id
        $currentPrimaryUserUpn = $currentPrimaryUser.userPrincipalName
    }
    catch {
        Write-Warning "Failed to retrieve current primary user for device: $($d.DeviceName). Error: $_"
        $failedCount++

        $results += [PSCustomObject]@{
            DeviceName          = $d.DeviceName
            ManagedDeviceId     = $d.Id
            CurrentPrimaryUser  = "Failed to retrieve"
            LastLoggedOnUserId  = $lastLoggedOnUserId
            LastLogOnDateTime   = $lastLoggedOnUser.LastLogOnDateTime
            Action              = "Failed - could not retrieve current primary user"
        }

        continue
    }

    # Compare current primary user with most recent logged-on user
    if ($currentPrimaryUserId -and ($currentPrimaryUserId.ToLower() -eq $lastLoggedOnUserId.ToLower())) {
        Write-Host "Already up to date. Current primary user matches last logged-on user." -ForegroundColor Cyan
        $alreadyUpToDateCount++

        $results += [PSCustomObject]@{
            DeviceName          = $d.DeviceName
            ManagedDeviceId     = $d.Id
            CurrentPrimaryUser  = $currentPrimaryUserUpn
            LastLoggedOnUserId  = $lastLoggedOnUserId
            LastLogOnDateTime   = $lastLoggedOnUser.LastLogOnDateTime
            Action              = "Already up to date"
        }

        continue
    }

    # Update primary user if different
    if ($WhatIf) {
        Write-Host "WHATIF: Would update primary user." -ForegroundColor Yellow
        Write-Host "Current primary user: $currentPrimaryUserUpn"
        Write-Host "New primary user ID:  $lastLoggedOnUserId"
        $wouldUpdateCount++

        $results += [PSCustomObject]@{
            DeviceName          = $d.DeviceName
            ManagedDeviceId     = $d.Id
            CurrentPrimaryUser  = $currentPrimaryUserUpn
            LastLoggedOnUserId  = $lastLoggedOnUserId
            LastLogOnDateTime   = $lastLoggedOnUser.LastLogOnDateTime
            Action              = "Would update"
        }

        continue
    }

    try {
        $setPrimaryUserUri = "https://graph.microsoft.com/beta/deviceManagement/managedDevices('$($d.Id)')/users/`$ref"

        $body = @{
            "@odata.id" = "https://graph.microsoft.com/beta/users/$lastLoggedOnUserId"
        } | ConvertTo-Json

        Invoke-MgGraphRequest `
            -Method POST `
            -Uri $setPrimaryUserUri `
            -Body $body `
            -ContentType "application/json" `
            -ErrorAction Stop

        Write-Host "Updated primary user to last logged-on user ID: $lastLoggedOnUserId" -ForegroundColor Green
        $updatedCount++

        $results += [PSCustomObject]@{
            DeviceName          = $d.DeviceName
            ManagedDeviceId     = $d.Id
            CurrentPrimaryUser  = $currentPrimaryUserUpn
            LastLoggedOnUserId  = $lastLoggedOnUserId
            LastLogOnDateTime   = $lastLoggedOnUser.LastLogOnDateTime
            Action              = "Updated"
        }
    }
    catch {
        Write-Warning "Failed to update primary user for device: $($d.DeviceName). Error: $_"
        $failedCount++

        $results += [PSCustomObject]@{
            DeviceName          = $d.DeviceName
            ManagedDeviceId     = $d.Id
            CurrentPrimaryUser  = $currentPrimaryUserUpn
            LastLoggedOnUserId  = $lastLoggedOnUserId
            LastLogOnDateTime   = $lastLoggedOnUser.LastLogOnDateTime
            Action              = "Failed - update error"
        }
    }
}

Write-Host ""
Write-Host "Summary" -ForegroundColor Cyan
Write-Host "-------" -ForegroundColor Cyan
Write-Host "Total devices checked:               $totalDevices"
Write-Host "Already up to date:                  $alreadyUpToDateCount"
Write-Host "Updated:                             $updatedCount"
Write-Host "Would update, WhatIf mode:           $wouldUpdateCount"
Write-Host "Skipped - no logged-on user:         $skippedNoLoggedOnUser"
Write-Host "Skipped - logged-on user missing ID: $skippedNoLoggedOnUserId"
Write-Host "Failed:                              $failedCount"

Write-Host ""
Write-Host "Detailed Results:" -ForegroundColor Cyan
$results | Format-Table -AutoSize
