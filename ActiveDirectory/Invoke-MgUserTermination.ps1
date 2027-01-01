#requires -Version 7.0
#requires -RunAsAdministrator
#requires -Modules ExchangeOnlineManagement

[CmdletBinding()]
param (
    # For development: opens a prompt when the run fails, so the script's variables can be inspected
    [switch]$DebugPrompt
)

$script:GraphHeaders = $null

<#
.SYNOPSIS
    Handles Office 365/AD tasks during user termination.

.DESCRIPTION
    This script automates the termination process by handling both Active Directory
    and Microsoft 365 tasks including group removal, license removal, and mailbox management.

    The script will display a GUI window to collect:
    - User to terminate (email)
    - Mailbox access delegation
    - Email forwarding settings
    - OneDrive access delegation
    - OneDrive read-only setting

    IMPORTANT: This script must be run from the Primary Domain Controller.

    NOTE: Sensitive information (app IDs, certificates, etc.) is stored in a secure configuration file managed by Get-ScriptConfig.
    The config file should be placed at: C:\ProgramData\CompassScripts\config.json

.EXAMPLE
    .\Invoke-MgUserTermination.ps1

    This will launch the GUI window to collect the required information.

.EXAMPLE
    .\Invoke-MgUserTermination.ps1 -DebugPrompt

    For development: if the run fails, a prompt opens so variables can be inspected. Type 'exit' to end.

.NOTES
    Author: Chris Williams
    Created: 2021-12-20
    Last Modified: 2026-12-30

    Version History:
    ------------------------------------------------------------------------------
    Version    Date         Changes
    -------    ----------  -------------------------------------------------------
    4.6.0      2027-01-01   Feature Updates:
                               - Everything about the user is saved to one JSON file before any change. It replaces the CSV exports
                               - The new user script can import that file to bring the person back

    4.5.3      2026-12-30   Feature Updates:
                               - Rebuilt the form to match the new user form, with rarely used settings in a fold-out
                               - The person matched is shown under each email field
                               - Extras have their own section, including Cancel meetings and Skip notifications
                               - An out of office reply needs a message, and is shown on the review and final summary
                               - Out of office replies keep their line breaks
                               - Group ownership removal waits for the fallback owner to register, and failures show the reason and are listed for follow-up
                               - Eligible (PIM) admin roles are listed by name instead of ID
                               - The log is saved before the final pause, so closing the window no longer skips it
                               - Removed the option to add a note to an existing ConnectWise ticket
                               - Removed the start time option; terminations always start right away
                               - Added Keep license, on by default, which keeps their main license and removes the extra ones
                               - Fixed inbox rules not being removed because the mailbox was given to Exchange twice
                               - Licenses that come from groups are waited for, and any license not removed is listed with the reason
                               - Failed license removals are retried for about two minutes instead of 15 seconds
                               - Mailbox changes are retried for about a minute when Exchange has a temporary problem
                               - Live runs show the same details as Preview before asking for confirmation
                               - Final summary uses the same layout and is always shown, listing every problem from the run
                               - Renamed Test Mode to Skip notifications, moved it under Extras and removed its debug prompt
                               - Added the -DebugPrompt switch, which opens that prompt when a run fails

    4.5.2      2026-12-30   Bug Fixes:
                               - Fixed inbox rule removal failing because Exchange rejected the ResultSize setting
                               - Removed an obsolete export setting that caused warnings in newer PowerShell versions

    4.5.1      2026-12-30   Feature Updates:
                               - Preview is laid out in sections, with groups in two columns

    4.5.0      2026-12-30   Feature Updates:
                               - Added Preview, which lists the planned changes and stops before making any
                               - Added a start time (up to 24 hours ahead; this window must stay open)
                               - Added removal of inbox rules, eligible (PIM) roles, app assignments and app consents
                               - Added optional meeting cancellation and Intune retire/wipe
                               - Added permission and ConnectWise checks before anything is changed
                               - Added a run log and an optional ConnectWise ticket note
                               - Secrets can come from SecretManagement; ConnectWise address and board can be set in config.json

    4.4.3      2026-12-30   Bug Fixes:
                               - Fixed Test Mode continuing after a cancelled or failed prompt; Exit-Script now always stops
                               - Licenses are kept if the mailbox is not shared, is over 50 GB, on hold, or has an archive
                               - Fixed AD account staying enabled when it is not linked to the Entra user
                               - Synced users are now disabled in Entra directly, get a random AD password, and trigger an AD sync
                               - Accounts are disabled and sessions revoked before cleanup; later failures no longer stop the run
                               - Entra attributes are exported before being cleared
                               - Fixed managedservices mailbox removal and Salesforce notice being skipped for cloud-only users
                               - Fixed failed PSA lookups being reported as "not in PSA"
                               - Mail-enabled security groups are now removed through Exchange

    4.4.2      2026-05-07   Bug Fixes and Code Quality:
                               - Fixed ConvertTo-Json missing -Depth parameter in config save
                               - Fixed incorrect comment on Remove-UserFromEntraGroups group filter (code was correct, comment was wrong)
                               - Removed unnecessary 2-second sleep per license in Remove-UserLicenses
                               - Improved OneDrive access validation failure message to prompt manual follow-up

    4.4.1      2026-05-06   Feature Update:
                               - Added Connectwise PSA user removal for offboarding process

    4.4.0      2026-04-27   Refactor:
                               - Migrated all Graph calls from Microsoft.Graph module to Invoke-RestMethod
                               - Replaced Connect-MgGraph/Disconnect-MgGraph with Get-GraphToken certificate auth
                               - Removed dependency on Microsoft.Graph.Users and Microsoft.Graph.Groups modules

    4.3.0      2025-06-25   Feature Updates:
                                - Started conversion process to move away from Graph Powershell to GraphAPI via Invoke-MgGraphRequest.

    4.2.0      2025-06-25   Minor Error Fix:
                                - Fixed errors when running Entra only offboarding.

    4.1.0      2025-04-29   Feature Updates:
                                - Added Cloud Only Switch

    4.0.0      2025-07-04   UI Refactor:
                                - Refactored the UI to use winui 3 styles for easier management and better visuals

    3.3.0      2025-04-01   Zoom Phone Removal:
                                - Removed provisioning steps for Zoom Phone and Contact Center as we are moving to 8x8

    3.2.0      2025-02-03   Zoom Phone Offboarding:
                                - Added removal steps for Zoom Phone and Contact Center (removed in 3.3.0)

    3.0.0      2025-01-20   Major Rework:
                                - Complete script reorganization and optimization
                                - Optimized UI spacing and element alignment
                                - Enhanced form layout for improved readability
                                - Added secure configuration management via Get-ScriptConfig
                                - Enhanced error handling and logging system
                                - Added progress tracking and status messaging
                                - Added Zoom phone offboarding

    2.1.0      2024-11-25   Feature Update:
                                - Reworked GUI interface
                                - Added QuickEdit and InsertMode management
                                - Removed KnowBe4 SCIM integration per SecurePath Team
                                - Added Email Forwarding functionality - KnowBe4 Notification

    2.0.0      2024-07-15   Major Feature Update:
                                - Added GUI input system
                                - Enhanced UI for variable collection
                                - Added KB4 offboarding integration
                                - Added OneDrive read-only functionality
                                - Updated KnowBe4 SCIM integration
                                - Added directory role management

    1.2.0      2023-02-12   Feature Updates:
                                - Enhanced license management
                                - Improved group handling
                                - Added KnowBe4 integration
                                - Enhanced group function cleanup
                                - Added OneDrive access management

    1.1.0      2022-06-27   Enhancement Update:
                                - Added group and license exports
                                - Improved user management functions
                                - Enhanced manager removal process
                                - Fixed group member removal
                                - Added sign-in revocation

    1.0.0      2021-12-20   Initial Release:
                                - Basic termination functionality
                                - AD user management
                                - Group removal
                                - License removal
    ------------------------------------------------------------------------------
#>

# Disable console quick edit
function Set-ConsoleProperties {
    [CmdletBinding()]
    param (
        [Parameter()]
        [ValidateSet('Enable', 'Disable')]
        [string]$QuickEditMode = 'Enable',

        [Parameter()]
        [ValidateSet('Enable', 'Disable')]
        [string]$InsertMode = 'Enable'
    )

    $signature = @'
        using System;
        using System.Runtime.InteropServices;

        public static class ConsoleMode {
            private const uint ENABLE_QUICK_EDIT = 0x0040;
            private const uint ENABLE_INSERT_MODE = 0x0020;
            private const int STD_INPUT_HANDLE = -10;

            [DllImport("kernel32.dll", SetLastError = true)]
            private static extern IntPtr GetStdHandle(int nStdHandle);

            [DllImport("kernel32.dll")]
            private static extern bool GetConsoleMode(IntPtr hConsoleHandle, out uint lpMode);

            [DllImport("kernel32.dll")]
            private static extern bool SetConsoleMode(IntPtr hConsoleHandle, uint dwMode);

            public static void SetMode(bool enableQuickEdit, bool enableInsert) {
                IntPtr handle = GetStdHandle(STD_INPUT_HANDLE);
                uint mode;

                if (!GetConsoleMode(handle, out mode)) {
                    throw new Exception("Failed to get console mode");
                }

                mode = enableQuickEdit ? mode | ENABLE_QUICK_EDIT : mode & ~ENABLE_QUICK_EDIT;
                mode = enableInsert ? mode | ENABLE_INSERT_MODE : mode & ~ENABLE_INSERT_MODE;

                if (!SetConsoleMode(handle, mode)) {
                    throw new Exception("Failed to set console mode");
                }
            }
        }
'@

    try {
        # Add the type if it doesn't exist
        if (-not ('ConsoleMode' -as [type])) {
            Add-Type -TypeDefinition $signature -Language CSharp
        }

        # Convert parameters to boolean values
        $quickEdit = $QuickEditMode -eq 'Enable'
        $insert = $InsertMode -eq 'Enable'

        # Set the console modes
        [ConsoleMode]::SetMode($quickEdit, $insert)

        Write-Verbose "Console properties updated successfully: QuickEdit=$QuickEditMode, Insert=$InsertMode"
    } catch {
        Write-Error "Failed to set console properties: $($_.Exception.Message)"
    }
}

Set-ConsoleProperties -QuickEditMode Disable -InsertMode Disable

$script:TestMode = $false  # Default to false
$script:PreviewMode = $false
$script:PsaHeaders = $null
$script:RunSubject = $null
$script:OneDriveUrl = $null
$script:OneDriveIsReadOnly = $false
$script:RunRecordSaved = $false
$script:RunLog = [System.Collections.Generic.List[string]]::new()
$script:RunFolder = 'C:\ProgramData\CompassScripts\Logs'

$ErrorActionPreference = 'Stop'
# Only show verbose output if -Verbose is specified
if (-not $PSBoundParameters['Verbose']) {
    $VerbosePreference = 'SilentlyContinue'
}

# Initialize loading animation
Clear-Host

$script:Version = (Select-String -Path $PSCommandPath -Pattern '^\s+(\d+\.\d+\.\d+)\s+\d{4}-\d{2}-\d{2}' | Select-Object -First 1).Matches.Groups[1].Value
Write-Host "`n  Initializing User Termination Script v$script:Version..." -ForegroundColor Cyan
$startTime = Get-Date
Write-Host "  Started at: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Gray

Write-Host "  [ ] Loading functions..." -NoNewline -ForegroundColor Yellow

function Write-ProgressStep {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$StepName
    )

    # Find the step object by name
    $step = $progressSteps | Where-Object { $_.Name -eq $StepName }

    if (-not $step) {
        Write-Warning "Progress step '$StepName' not found."
        return
    }

    $stepNumber = $script:currentStep
    $status = $step.Description

    # Guard against division by zero or missing values
    if ($null -eq $stepNumber -or $script:totalSteps -eq 0) {
        Write-StatusMessage -Message "Step $StepName - $status" -Type INFO
        Write-Progress -Activity "User Termination" -Status $status
    } else {
        Write-StatusMessage -Message "Step $stepNumber of $script:totalSteps : $StepName - $status" -Type INFO
        Write-Progress -Activity "User Termination" -Status $status -PercentComplete (($stepNumber / $script:totalSteps) * 100)
    }
    $script:currentStep += 1
}

#Region Standard Functions

function Write-StatusMessage {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [Parameter(Mandatory = $false)]
        [ValidateSet('INFO', 'OK', 'ERROR', 'WARN', 'SUMMARY')]
        [string]$Type = 'INFO'
    )

    $config = @{
        'INFO'    = @{ Status = 'INFO'; Color = 'White' }
        'OK'      = @{ Status = 'OK'; Color = 'Green' }
        'ERROR'   = @{ Status = 'ERROR'; Color = 'Red' }
        'WARN'    = @{ Status = 'WARN'; Color = 'Yellow' }
        'SUMMARY' = @{ Status = ''; Color = 'Cyan' }
    }

    try {
        if ($Type -eq 'SUMMARY') {
            Write-Host $Message -ForegroundColor $config[$Type].Color
        } else {
            $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            $statusPadded = $config[$Type].Status.PadRight(7)
            Write-Host "[$timestamp] [$statusPadded] $Message" -ForegroundColor $config[$Type].Color
        }
        $script:RunLog.Add("[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [$Type] $Message")
    } catch {
        Write-Host "Failed to write status message: $_" -ForegroundColor Red
    }
}

function Save-RunRecord {
    <#
        .SYNOPSIS
            Saves the run log.
    #>
    param ([string]$Outcome)

    if ($script:RunRecordSaved -or -not $script:RunSubject) { return }
    $script:RunRecordSaved = $true

    try {
        $runType = if ($script:PreviewMode) { 'Preview' } else { 'Termination' }
        $header = "$runType | $script:RunSubject | Outcome: $Outcome | Run by: $env:USERDOMAIN\$env:USERNAME on $env:COMPUTERNAME | Script v$script:Version"

        # Logs name staff, so only administrators and SYSTEM can read them
        if (-not (Test-Path $script:RunFolder)) {
            $null = New-Item -Path $script:RunFolder -ItemType Directory -Force
            $null = icacls $script:RunFolder /inheritance:r /grant:r '*S-1-5-32-544:(OI)(CI)F' '*S-1-5-18:(OI)(CI)F'
            if ($LASTEXITCODE -ne 0) { Write-Host "  Could not restrict access to $script:RunFolder" -ForegroundColor Yellow }
        }
        $safeSubject = $script:RunSubject -replace '[^\w@.\-]', '_'
        $logPath = Join-Path $script:RunFolder "Termination_${safeSubject}_$(Get-Date -Format 'yyyyMMdd-HHmmss').log"
        Set-Content -Path $logPath -Value "$header`r`n`r`n$($script:RunLog -join "`r`n")" -Encoding utf8
        Write-Host "  Run log saved to $logPath" -ForegroundColor Gray
    } catch {
        Write-Host "  Could not save the run record: $_" -ForegroundColor Yellow
    }
}

function Get-ConfigValue {
    # Reads an optional config.json value such as 'ConnectWiseManage.BaseUrl'
    param ([string]$Path, $Default)

    $value = $script:config
    foreach ($part in $Path.Split('.')) {
        if ($null -eq $value) { break }
        $value = $value.$part
    }
    if ($null -eq $value -or "$value" -eq '') { return $Default }
    return $value
}

function Get-ConfigSecret {
    # Uses SecretManagement when the secret exists there, otherwise the config.json value
    param ([string]$Name, [string]$Fallback)

    if (Get-Command Get-Secret -ErrorAction SilentlyContinue) {
        try {
            $secret = Get-Secret -Name $Name -AsPlainText -ErrorAction Stop
            if ($secret) { return $secret }
        } catch {
            Write-Verbose "Secret '$Name' is not in SecretManagement. Using config.json."
        }
    }
    return $Fallback
}

function Invoke-GraphWithRetry {
    # Calls Graph, retrying when throttled or temporarily unavailable
    param (
        [string]$Method = 'GET',
        [Parameter(Mandatory)][string]$Uri,
        [object]$Body,
        [int]$MaxAttempts = 6
    )

    for ($attempt = 1; $true; $attempt++) {
        try {
            $request = @{ Method = $Method; Uri = $Uri; Headers = $script:GraphHeaders; ErrorAction = 'Stop' }
            if ($null -ne $Body) {
                $request.Body = $Body | ConvertTo-Json -Depth 10
                $request.ContentType = 'application/json; charset=utf-8'
            }
            return Invoke-RestMethod @request
        } catch {
            $status = [int]$_.Exception.Response.StatusCode
            if ($status -notin @(429, 502, 503, 504) -or $attempt -ge $MaxAttempts) { throw }

            $delay = [Math]::Min(30, [Math]::Pow(2, $attempt))
            $retryAfter = $_.Exception.Response.Headers.RetryAfter.Delta.TotalSeconds
            if ($retryAfter) { $delay = [Math]::Min(120, [Math]::Ceiling($retryAfter)) }
            Start-Sleep -Seconds $delay
        }
    }
}

function Get-GraphItems {
    # Returns every item of a Graph list, following all pages
    param ([Parameter(Mandatory)][string]$Uri)

    while ($Uri) {
        $page = Invoke-GraphWithRetry -Uri $Uri
        $page.value
        $Uri = $page.'@odata.nextLink'
    }
}

function Test-RunReadiness {
    # Checks Graph permissions and ConnectWise access before anything is changed. Returns the problems found.
    param ([hashtable]$Permissions)

    try {
        $payload = ("$($script:GraphHeaders.Authorization)" -replace '^Bearer\s+').Split('.')[1].Replace('-', '+').Replace('_', '/')
        $payload = $payload.PadRight($payload.Length + (4 - $payload.Length % 4) % 4, '=')
        $granted = @(([System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($payload)) | ConvertFrom-Json).roles)

        foreach ($task in $Permissions.Keys) {
            if (-not ($Permissions[$task] | Where-Object { $_ -in $granted })) {
                "Graph app may lack permission to $task (needs one of: $($Permissions[$task] -join ', '))"
            }
        }
    } catch {
        "Graph permissions could not be read from the token"
    }

    $psaCheck = Invoke-ConnectWiseManageAPI -Method 'GET' -Headers $script:PsaHeaders -Endpoint 'system/info' -NoPagination
    if (-not $psaCheck.Success) { "ConnectWise could not be reached: $($psaCheck.Error.Message)" }
}

function Exit-Script {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Message,

        [Parameter()]
        [ValidateSet(
            'Success',
            'Cancelled',
            'ConfigError',
            'ConnectionError',
            'UserNotFound',
            'PermissionError',
            'DuplicateUser',
            'GeneralError'
        )]
        [string]$ExitCode = 'GeneralError'
    )

    try {
        # Map exit codes to numeric values
        $exitCodes = @{
            'Success'         = 0
            'Cancelled'       = 1
            'ConfigError'     = 2
            'ConnectionError' = 3
            'UserNotFound'    = 4
            'PermissionError' = 5
            'DuplicateUser'   = 6
            'GeneralError'    = 99
        }

        # Map exit codes to message types
        $messageTypes = @{
            'Success'         = 'OK'
            'Cancelled'       = 'WARN'
            'ConfigError'     = 'ERROR'
            'ConnectionError' = 'ERROR'
            'UserNotFound'    = 'ERROR'
            'PermissionError' = 'ERROR'
            'DuplicateUser'   = 'ERROR'
            'GeneralError'    = 'ERROR'
        }

        # Log the exit message
        Write-StatusMessage -Message $Message -Type $messageTypes[$ExitCode]
        Save-RunRecord -Outcome $ExitCode

        # Started with -DebugPrompt: allow inspection of a failed run while still connected
        if ($script:DebugPrompt -and $ExitCode -notin @('Success', 'Cancelled')) {
            Write-Host "`nDebug prompt: the script's variables and connections are available. Type 'exit' to end the script." -ForegroundColor Yellow
            $host.EnterNestedPrompt()
        }

        Write-StatusMessage -Message "Disconnecting from services..." -Type INFO
        try {
            $script:GraphHeaders = $null
            Disconnect-ExchangeOnline -Confirm:$false
        } catch {
            Write-StatusMessage -Message "Failed to disconnect services during exit" -Type ERROR
        }

        # Always stop here: callers rely on Exit-Script never returning
        exit $exitCodes[$ExitCode]
    } catch {
        # Catch-all for any unexpected errors during exit
        Write-StatusMessage -Message "Critical error during script exit" -Type ERROR
        exit 99
    }
}

function Get-GraphToken {
    [CmdletBinding(DefaultParameterSetName = 'Secret')]
    param (
        [Parameter(Mandatory)]
        [string]$TenantId,
        [Parameter(Mandatory)]
        [string]$ClientId,

        [Parameter(Mandatory, ParameterSetName = 'Secret')]
        [string]$ClientSecret,

        [Parameter(Mandatory, ParameterSetName = 'Certificate')]
        [System.Security.Cryptography.X509Certificates.X509Certificate2]$ClientCert,

        [string]$ExchangeOrg,
        [string]$AnchorMailbox,
        [switch]$Exchange,
        [switch]$EXORest
    )

    $scope = if ($Exchange -or $EXORest) {
        if (-not $ExchangeOrg) { throw "-ExchangeOrg is required for Exchange API" }
        "https://outlook.office365.com/.default"
    } else {
        "https://graph.microsoft.com/.default"
    }

    $body = @{
        client_id  = $ClientId
        scope      = $scope
        grant_type = "client_credentials"
    }

    if ($PSCmdlet.ParameterSetName -eq 'Certificate') {
        $tokenUrl = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"

        # Build x5t (base64url SHA-1 thumbprint)
        $thumbBytes = [byte[]]::new($ClientCert.Thumbprint.Length / 2)
        for ($i = 0; $i -lt $ClientCert.Thumbprint.Length; $i += 2) {
            $thumbBytes[$i / 2] = [Convert]::ToByte($ClientCert.Thumbprint.Substring($i, 2), 16)
        }
        $x5t = [Convert]::ToBase64String($thumbBytes).TrimEnd('=').Replace('+', '-').Replace('/', '_')

        $header = [Convert]::ToBase64String(
            [System.Text.Encoding]::UTF8.GetBytes(
                (@{ alg = 'RS256'; typ = 'JWT'; x5t = $x5t } | ConvertTo-Json -Compress)
            )
        ).TrimEnd('=').Replace('+', '-').Replace('/', '_')

        $now = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
        $payload = [Convert]::ToBase64String(
            [System.Text.Encoding]::UTF8.GetBytes(
                (@{
                    aud = $tokenUrl
                    iss = $ClientId
                    sub = $ClientId
                    jti = [Guid]::NewGuid().ToString()
                    nbf = $now
                    exp = $now + 600
                } | ConvertTo-Json -Compress)
            )
        ).TrimEnd('=').Replace('+', '-').Replace('/', '_')

        $sigInput = "$header.$payload"

        # .PrivateKey works for CAPI keys; CNG keys require the extension method via static call
        $rsa = $ClientCert.PrivateKey
        if (-not $rsa) {
            $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($ClientCert)
        }
        if (-not $rsa) { throw "Cannot access private key for cert '$($ClientCert.Subject)'. Ensure the key is accessible under the current user/process." }

        $sigBytes = if ($rsa -is [System.Security.Cryptography.RSACryptoServiceProvider]) {
            $rsa.SignData([System.Text.Encoding]::UTF8.GetBytes($sigInput), 'SHA256')
        } else {
            $rsa.SignData(
                [System.Text.Encoding]::UTF8.GetBytes($sigInput),
                [System.Security.Cryptography.HashAlgorithmName]::SHA256,
                [System.Security.Cryptography.RSASignaturePadding]::Pkcs1
            )
        }
        $signature = [Convert]::ToBase64String($sigBytes).TrimEnd('=').Replace('+', '-').Replace('/', '_')

        $body['client_assertion_type'] = 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer'
        $body['client_assertion'] = "$sigInput.$signature"
    } else {
        $body['client_secret'] = $ClientSecret
    }

    try {
        $response = Invoke-RestMethod -Method Post `
            -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" `
            -Body $body -ErrorAction Stop

        if ($EXORest) {
            return @{
                Authorization  = "Bearer $($response.access_token)"
                'Content-Type' = 'application/json'
            }
        } elseif ($Exchange) {
            $existing = Get-ConnectionInformation -ErrorAction SilentlyContinue
            if (-not $existing) {
                Connect-ExchangeOnline -AccessToken $response.access_token -Organization $ExchangeOrg -ShowBanner:$false
            }
            return "Connected to Exchange Online for $ExchangeOrg"
        } else {
            return @{ Authorization = "Bearer $($response.access_token)"; 'Content-Type' = 'application/json' }
        }

    } catch {
        throw "Failed to get access token: $($_.Exception.Message)"
    }
}

function Get-ServiceCert {
    param([string]$Subject)
    $cert = Get-ChildItem Cert:\LocalMachine\My |
    Where-Object { $_.Subject -like "*$Subject*" -and $_.NotAfter -gt [DateTime]::Now } |
    Sort-Object NotAfter -Descending |
    Select-Object -First 1
    if (-not $cert) { Exit-Script -Message "No valid certificate found matching '$Subject'" -ExitCode ConfigError }
    $cert
}

function Get-ScriptConfig {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $false)]
        [string]$ConfigPath = "C:\ProgramData\CompassScripts\config.json"
    )

    # Add comment-based help here
    <#
        .SYNOPSIS
            Gets or creates configuration for Compass scripts.
        .DESCRIPTION
            Loads configuration from JSON file or creates new config with user prompts.
        .PARAMETER ConfigPath
            Path to the configuration file. Defaults to C:\ProgramData\CompassScripts\config.json
        .EXAMPLE
            $config = Get-ScriptConfig
            Loads or creates default configuration
        #>

    try {
        # Check for local config first
        Write-StatusMessage -Message "Checking for local configuration file..." -Type INFO

        if (Test-Path $ConfigPath) {
            $config = Get-Content $ConfigPath -Raw | ConvertFrom-Json
            Write-StatusMessage -Message "Loaded configuration from $ConfigPath" -Type OK
            return $config
        }

        # If no config exists, create template with prompt
        Write-StatusMessage "No configuration file found. Creating template at $ConfigPath"

        # Ensure directory exists
        $configDir = Split-Path $ConfigPath -Parent
        if (-not (Test-Path $configDir)) {
            New-Item -Path $configDir -ItemType Directory -Force | Out-Null
        }

        # Prompt for required values
        $config = @{
            ExchangeOnline    = @{
                AppId              = Read-Host "Enter Exchange Online AppId"
                Organization       = Read-Host "Enter Organization (e.g., company.onmicrosoft.com)"
                CertificateSubject = Read-Host "Enter Exchange Online certificate subject (e.g., CN=ExO PowerShell)"
            }
            Graph             = @{
                AppId              = Read-Host "Enter Graph AppId"
                TenantId           = Read-Host "Enter TenantId"
                CertificateSubject = Read-Host "Enter Graph certificate subject (e.g., CN=Graph PowerShell)"
            }
            PnPSharePoint     = @{
                AppId              = Read-Host "Enter PnP SharePoint AppId"
                Url                = Read-Host "Enter SharePoint Online URL"
                CertificateSubject = Read-Host "Enter PnP certificate subject (e.g., CN=PnP PowerShell)"
            }
            Paths             = @{
                NewUserLogPath = "C:\Temp\NewUserCreation.log"
                LogPath        = "C:\Temp\UserTermination.log"
                TermExportPath = "C:\Temp\terminated_users_exports"
            }
            Email             = @{
                NotificationFrom  = Read-Host "Enter notification from address"
                SecurityTeamEmail = Read-Host "Enter security team email"
            }
            TestMode          = @{
                Email = Read-Host "Enter test email address for development"
            }
            Offboarding       = @{
                FallbackOwnerId = Read-Host "Enter fallback owner object ID for group ownership transfer"
            }
            ConnectWiseManage = @{
                CompanyId  = Read-Host "Enter ConnectWise CompanyId"
                PublicKey  = Read-Host "Enter ConnectWise PublicKey"
                PrivateKey = Read-Host "Enter ConnectWise PrivateKey"
                ClientId   = Read-Host "Enter ConnectWise ClientId"
            }
        }

        # Save config
        $config | ConvertTo-Json -Depth 5 | Set-Content $ConfigPath

        return $config
    } catch {
        Write-StatusMessage -Message "Critical error in configuration: $_" -Type ERROR
        throw
    }
}

function Connect-ServiceEndpoints {
    <#
    .SYNOPSIS
        Manages connections to Microsoft 365 service endpoints.

    .DESCRIPTION
        Handles both connection and disconnection to Exchange Online, Microsoft Graph,
        and SharePoint Online services. Can connect/disconnect to all services or
        specific services as needed.

    .PARAMETER ExchangeOnline
        Switch to specify Exchange Online service operations.

    .PARAMETER Graph
        Switch to specify Microsoft Graph service operations.

    .PARAMETER SharePoint
        Switch to specify SharePoint Online service operations.

    .PARAMETER Disconnect
        Switch to disconnect instead of connect. If used without other switches,
        disconnects from all services.

    .EXAMPLE
        Connect-ServiceEndpoints
        Connects to all services using default configuration.

    .EXAMPLE
        Connect-ServiceEndpoints -ExchangeOnline -Graph
        Connects only to Exchange Online and Microsoft Graph services.

    .EXAMPLE
        Connect-ServiceEndpoints -Disconnect
        Disconnects from all connected services.

    .EXAMPLE
        Connect-ServiceEndpoints -Disconnect -SharePoint
        Disconnects only from SharePoint Online.

    .EXAMPLE
        Connect-ServiceEndpoints -ExchangeOnline
        Connects only to Exchange Online service.

    .NOTES
        Requires appropriate certificates and permissions configured in config.json.
        Uses global configuration variables for connection parameters.
    #>

    [CmdletBinding()]
    param(
        [Parameter()]
        [switch]$ExchangeOnline,

        [Parameter()]
        [switch]$Graph,

        [Parameter()]
        [switch]$SharePoint,

        [Parameter()]
        [switch]$Disconnect
    )

    # If Disconnect is specified, handle disconnections
    if ($Disconnect) {
        Write-StatusMessage -Message "Disconnecting from services..." -Type INFO
        # If no specific services selected, set all to true for disconnecting everything
        $disconnectAll = -not ($ExchangeOnline -or $Graph -or $SharePoint)

        # Disconnect from Exchange Online
        if (($ExchangeOnline -or $disconnectAll) -and (Get-ConnectionInformation)) {
            try {
                Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop
                Write-StatusMessage -Message "Disconnected from Exchange Online" -Type OK
            } catch {
                Write-StatusMessage -Message "Failed to disconnect from Exchange Online: $_" -Type WARN
            }
        }

        # Disconnect from Microsoft Graph
        if ($Graph -or $disconnectAll) {
            $script:GraphHeaders = $null
            Write-StatusMessage -Message "Disconnected from Microsoft Graph" -Type OK
        }

        # Disconnect from SharePoint
        if (($SharePoint -or $disconnectAll)) {
            try {
                # Try to disconnect only if there's an active connection
                $pnpContext = Get-PnPContext -ErrorAction Stop
                if ($pnpContext) {
                    Disconnect-PnPOnline -ErrorAction Stop
                    Write-StatusMessage -Message "Disconnected from SharePoint Online" -Type OK
                }
            } catch {
                Write-StatusMessage -Message "Failed to disconnect from SharePoint Online: $_" -Type WARN
            }
        }

        return
    }

    # If not disconnecting, handle connections
    if (-not $Disconnect) {
        # If no specific services selected, connect to all
        $connectAll = -not ($ExchangeOnline -or $Graph -or $SharePoint)
        Write-StatusMessage -Message "Connecting to services..." -Type INFO

        # Connect to Exchange Online
        if ($ExchangeOnline -or $connectAll) {
            $requiredExOParams = @('ExOAppId', 'Organization', 'ExOCertSubject')
            $missingExOParams = $requiredExOParams.Where({ -not (Get-Variable -Name $_ -ErrorAction SilentlyContinue) })

            if ($missingExOParams) {
                throw "Exchange Online connection requires the following parameters: $($missingExOParams -join ', ')"
            }

            Write-StatusMessage -Message "Connecting to Exchange Online..." -Type 'INFO'
            $ExOCert = Get-ChildItem Cert:\LocalMachine\My |
            Where-Object { ($_.Subject -like "*$($ExOCertSubject)*") -and ($_.NotAfter -gt $([DateTime]::Now)) } |
            Sort-Object NotAfter -Descending |
            Select-Object -First 1

            if ($null -eq $ExOCert) {
                Exit-Script -Message "No valid ExO PowerShell certificates found in the LocalMachine\My store" -ExitCode ConfigError
            }

            Connect-ExchangeOnline -AppId $ExOAppId -Organization $Organization -CertificateThumbprint $($ExOCert.Thumbprint) -ShowBanner:$false
            Write-StatusMessage -Message "Connected to Exchange Online" -Type 'OK'
        }

        # Connect to Microsoft Graph
        if ($Graph -or $connectAll) {
            Write-StatusMessage -Message "Connecting to Microsoft Graph..." -Type 'INFO'
            $GraphCert = Get-ServiceCert -Subject $GraphCertSubject
            $script:GraphHeaders = Get-GraphToken -TenantId $TenantId -ClientId $GraphAppId -ClientCert $GraphCert
            Write-StatusMessage -Message "Connected to Microsoft Graph" -Type 'OK'
        }

        # Connect to SharePoint Online
        if ($SharePoint -or $connectAll) {
            $requiredPnPParams = @('PnPAppId', 'PnPUrl', 'Organization', 'PnPCertSubject')
            $missingPnPParams = $requiredPnPParams.Where({ -not (Get-Variable -Name $_ -ErrorAction SilentlyContinue) })

            if ($missingPnPParams) {
                throw "SharePoint connection requires the following parameters: $($missingPnPParams -join ', ')"
            }

            Write-StatusMessage -Message "Connecting to SharePoint Online..." -Type 'INFO'
            $PnPCert = Get-ChildItem Cert:\LocalMachine\My |
            Where-Object { ($_.Subject -like "*$($PnPCertSubject)*") -and ($_.NotAfter -gt $([DateTime]::Now)) } |
            Sort-Object NotAfter -Descending |
            Select-Object -First 1

            if ($null -eq $PnPCert) {
                Exit-Script -Message "No valid PnP PowerShell certificates found in the LocalMachine\My store." -ExitCode ConfigError
            }

            Connect-PnPOnline -Url $PnPUrl -ClientId $PnPAppId -Tenant $Organization -Thumbprint $($PnPCert.Thumbprint)
            Write-StatusMessage -Message "Connected to SharePoint Online" -Type 'OK'
        }
    }
}

function Send-GraphMailMessage {
    <#
        .SYNOPSIS
            Sends an email message using Microsoft Graph API.

        .DESCRIPTION
            This function sends an email message using Microsoft Graph API with support for HTML content,
            CC recipients, and file attachments.

        .PARAMETER Subject
            The subject line of the email.

        .PARAMETER Content
            The body content of the email.

        .PARAMETER FromAddress
            The sender's email address. Defaults to value in $config.Email.NotificationFrom.

        .PARAMETER ToAddress
            The recipient's email address. Defaults to value in $config.Email.SecurityTeamEmail.

        .PARAMETER CcAddress
            Optional array of CC recipient email addresses.

        .PARAMETER ContentType
            The type of content in the email body. Must be either 'HTML' or 'Text'. Defaults to 'HTML'.

        .PARAMETER AttachmentPath
            Optional path to a file to attach to the email.

        .PARAMETER AttachmentName
            Optional custom name for the attached file. If not specified, uses the original filename.

        .EXAMPLE
            Send-GraphMailMessage -Subject "Test Email" -Content "Hello World"
            Sends a simple HTML email with default sender and recipient.

        .EXAMPLE
            Send-GraphMailMessage `
                -Subject "Device Setup Complete: $ENV:COMPUTERNAME" ` `
                -Content "<h1>Report Ready</h1><p>The monthly report is attached.</p>" `
                -ToAddress "user@domain.com" `
                -AttachmentPath "C:\Reports\monthly.pdf"
            Sends an HTML email with an attachment.

        .EXAMPLE
            Send-GraphMailMessage `
                -Subject "Team Update" `
                -Content "Weekly update attached" `
                -ToAddress "manager@domain.com" `
                -CcAddress @("team1@domain.com", "team2@domain.com") `
                -ContentType "Text" `
                -AttachmentPath "C:\Updates\weekly.docx"
            Sends a plain text email with CC recipients and an attachment.

        .EXAMPLE
            Send-GraphMailMessage `
                -Subject "Device Setup Complete: $ENV:COMPUTERNAME" `
                -Content "The device $ENV:COMPUTERNAME has completed configuration" `
                -ToAddress "cwooden@compassmsp.com" `
                -CcAddress "cwilliams@compassmsp.com" `
                -AttachmentPath "C:\Logs\setup.log" `
                -AttachmentName "SetupLog.txt"
            Example usage with attachment

        .NOTES
            Requires Microsoft.Graph PowerShell module and appropriate permissions.
            Uses Write-StatusMessage function for logging.
        #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Subject,

        [Parameter(Mandatory)]
        [string]$Content,

        [Parameter()]
        [string]$FromAddress,

        [Parameter()]
        [string]$ToAddress,

        [Parameter()]
        [string[]]$CcAddress,

        [Parameter()]
        [ValidateSet('HTML', 'Text')]
        [string]$ContentType = 'HTML',

        [Parameter()]
        [string]$AttachmentPath,

        [Parameter()]
        [string]$AttachmentName
    )

    try {
        # Validate required email addresses
        if ([string]::IsNullOrWhiteSpace($FromAddress)) {
            throw "FromAddress cannot be empty"
        }
        if ([string]::IsNullOrWhiteSpace($ToAddress)) {
            throw "ToAddress cannot be empty"
        }

        # If in test mode, override the ToAddress
        if ($script:TestMode) {
            Write-StatusMessage -Message "Notifications are skipped: redirecting email to $script:TestEmailAddress" -Type WARN
            $ToAddress = $script:TestEmailAddress
            $CcAddress = @() # Clear CC in test mode
        }

        $messageParams = @{
            message         = @{
                subject      = $Subject
                body         = @{
                    contentType = $ContentType
                    content     = $Content
                }
                toRecipients = @(
                    @{
                        emailAddress = @{
                            address = $ToAddress.Trim()
                        }
                    }
                )
            }
            saveToSentItems = $false
        }

        # Add CC recipients if specified
        if ($CcAddress) {
            # Convert input to array if it's not already one
            $ccArray = if ($CcAddress -is [array]) {
                $CcAddress
            } else {
                @($CcAddress)
            }

            # Ensure CcAddress is an array and create recipient objects
            $ccRecipients = @(
                foreach ($cc in $ccArray) {
                    @{
                        emailAddress = @{
                            address = $cc.ToString().Trim()
                        }
                    }
                }
            )
            $messageParams.message['ccRecipients'] = $ccRecipients
        }

        # Add attachment if specified
        if ($AttachmentPath) {
            $attachmentContent = Get-Content -Path $AttachmentPath -AsByteStream -Raw
            $attachmentBase64 = [System.Convert]::ToBase64String($attachmentContent)

            $messageParams.message['attachments'] = @(
                @{
                    '@odata.type' = '#microsoft.graph.fileAttachment'
                    name          = $AttachmentName ?? (Split-Path $AttachmentPath -Leaf)
                    contentType   = 'text/plain'
                    contentBytes  = $attachmentBase64
                }
            )
        }

        # Convert message parameters to JSON explicitly
        $jsonBody = $messageParams | ConvertTo-Json -Depth 10 -Compress

        # Use Graph API directly
        $graphUri = "https://graph.microsoft.com/v1.0/users/$FromAddress/sendMail"
        Invoke-RestMethod -Method POST -Uri $graphUri -Headers $script:GraphHeaders -Body $jsonBody -ContentType "application/json"
        Write-StatusMessage -Message "Email notification sent successfully" -Type OK
    } catch {
        Write-StatusMessage -Message "Failed to send email notification: $_" -Type ERROR
    }
}

#Region Custom Functions

function Show-CustomAlert {
    param (
        [string]$Message,
        [ValidateSet("Error", "Warning", "Info", "Success")]
        [string]$AlertType = "Error",
        [string]$Title
    )

    if (-not $Title) {
        $Title = $AlertType
    }

    switch ($AlertType) {
        "Error" { $color = "#E81123"; $sound = [System.Media.SystemSounds]::Hand }
        "Warning" { $color = "#FFB900"; $sound = [System.Media.SystemSounds]::Exclamation }
        "Info" { $color = "#0078D7"; $sound = [System.Media.SystemSounds]::Asterisk }
        "Success" { $color = "#107C10"; $sound = [System.Media.SystemSounds]::Beep }
    }

    $XAML = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="$Title" Height="110" Width="400"
        WindowStartupLocation="CenterScreen"
        ResizeMode="NoResize"
        WindowStyle="None"
        AllowsTransparency="True"
        Background="Transparent">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/PresentationFramework.Fluent;component/Themes/Fluent.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <Style TargetType="TextBlock">
                <Setter Property="Foreground" Value="White"/>
                <Setter Property="FontSize" Value="14"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>

    <Border CornerRadius="12" Background="#2D2D30" Padding="15" BorderBrush="$color" BorderThickness="2">
        <Grid>
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="*"/>
            </Grid.RowDefinitions>

            <!-- Top Bar for Dragging -->
            <Border Name="Top_Bar" Background="Transparent" Height="5" Grid.Row="0" />

            <!-- Content -->
            <Grid Grid.Row="1">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="Auto"/>
                    <ColumnDefinition Width="*"/>
                </Grid.ColumnDefinitions>
                <Grid.RowDefinitions>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="Auto"/>
                </Grid.RowDefinitions>

                <!-- Icon -->
                <Viewbox Grid.Row="0" Grid.RowSpan="2" Margin="0,0,15,0" Width="40" Height="40" VerticalAlignment="Top">
                    <Canvas Width="48" Height="48">
                        <Ellipse Width="48" Height="48" Fill="$color"/>
                        <Rectangle Width="6" Height="20" Fill="White" Canvas.Left="21" Canvas.Top="10"/>
                        <Rectangle Width="6" Height="6" Fill="White" Canvas.Left="21" Canvas.Top="34"/>
                    </Canvas>
                </Viewbox>

                <!-- Message -->
                <TextBlock Grid.Column="1" Grid.Row="0" TextWrapping="Wrap" Text="$Message" Margin="0,0,0,10"/>

                <!-- Button -->
                <Button Name="OkButton" Grid.Column="1" Grid.Row="1" Content="OK" Width="80" HorizontalAlignment="Right" IsDefault="True"/>
            </Grid>
        </Grid>
    </Border>
</Window>
"@

    Add-Type -AssemblyName PresentationFramework

    $stringReader = New-Object System.IO.StringReader $xaml
    $xmlReader = [System.Xml.XmlReader]::Create($stringReader)
    $alertWindow = [Windows.Markup.XamlReader]::Load($xmlReader)

    $okButton = $alertWindow.FindName("OkButton")
    $okButton.Add_Click({ $alertWindow.Close() })

    # Find the top bar and add the MouseDown event
    $topBar = $alertWindow.FindName("Top_Bar")
    $topBar.Add_MouseDown({
            param($e)
            if ($e.ChangedButton -eq [System.Windows.Input.MouseButton]::Left) {
                $alertWindow.DragMove()
            }
        })

    # Play the appropriate sound
    $sound.Play()

    $alertWindow.ShowDialog() | Out-Null
}

function Get-UserTermination {
    <#
    .SYNOPSIS
    Shows a modern GUI window for processing a user termination request.

    .DESCRIPTION
    Displays a WPF window that collects information needed to terminate a user,
    including delegation of access rights and mailbox settings.

    .OUTPUTS
    [PSCustomObject] Returns a custom object with the following properties:
        InputUser               : [string] Email address of the user to terminate
        InputUserFullControl    : [string] Email of user to receive full mailbox control (empty if not specified)
        InputUserFWD           : [string] Email address for mail forwarding (empty if not specified)
        InputUserOneDriveAccess: [string] Email of user to receive OneDrive access (empty if not specified)
        SetOneDriveReadOnly    : [bool] Whether to set OneDrive as read-only
        TestModeEnabled        : [bool] Whether test mode is enabled
    Returns $null if the user cancels the operation.
    #>

    # Add required assemblies
    Add-Type -AssemblyName PresentationFramework
    Add-Type -AssemblyName PresentationCore
    Add-Type -AssemblyName WindowsBase
    Add-Type -AssemblyName System.Windows.Forms

    # Build one labelled field, and a row of two fields, so the page layout below stays readable
    function New-FormField {
        param ([string]$Label, [string]$Control, [switch]$Required)
        $mark = if ($Required) { '<Run Text=" *" Foreground="#E5484D"/>' }
        return "<StackPanel><TextBlock Margin=`"0,0,0,4`"><Run Text=`"$Label`"/>$mark</TextBlock>$Control</StackPanel>"
    }

    function New-FormRow {
        param ([string]$Left, [string]$Right)
        $columns = '<Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="20"/><ColumnDefinition/></Grid.ColumnDefinitions>'
        return "<Grid Margin=`"0,0,0,14`">$columns$Left$($Right -replace '^<StackPanel>', '<StackPanel Grid.Column="2">')</Grid>"
    }

    # XAML Design
    [xml]$XAML = @"
<Window
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    Title="Terminate User" Height="690" Width="880" MinWidth="760" MinHeight="500"
    WindowStartupLocation="CenterScreen">

    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/PresentationFramework.Fluent;component/Themes/Fluent.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <BooleanToVisibilityConverter x:Key="ShowWhenTicked"/>
            <Style x:Key="SectionTitle" TargetType="TextBlock">
                <Setter Property="FontSize" Value="16"/>
                <Setter Property="FontWeight" Value="SemiBold"/>
                <Setter Property="Margin" Value="0,0,0,12"/>
            </Style>
            <Style x:Key="Match" TargetType="TextBlock">
                <Setter Property="FontSize" Value="12"/>
                <Setter Property="TextWrapping" Value="Wrap"/>
                <Setter Property="Margin" Value="0,4,0,0"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>

    <Grid Margin="20,16,20,16">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <TextBlock Text="Terminate User" FontSize="24" FontWeight="SemiBold" Margin="0,0,0,14"/>

        <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" Padding="0,0,16,0">
            <StackPanel>
                <!-- Person -->
                <TextBlock Style="{StaticResource SectionTitle}" Text="Person"/>
                <StackPanel Margin="0,0,0,26">
                    $(New-FormField 'User to terminate (email)' '<TextBox x:Name="txtUserToTerminate"/><TextBlock x:Name="tbUserMatch" Style="{StaticResource Match}"/>' -Required)
                </StackPanel>

                <!-- Mailbox and OneDrive -->
                <TextBlock Style="{StaticResource SectionTitle}" Text="Mailbox and OneDrive"/>
                $(New-FormRow (New-FormField 'Give full mailbox access to (email)' '<TextBox x:Name="txtMailboxControl"/><TextBlock x:Name="tbMailboxMatch" Style="{StaticResource Match}"/>') (New-FormField 'Forward email to (email)' '<TextBox x:Name="txtForwardMailbox"/><TextBlock x:Name="tbForwardMatch" Style="{StaticResource Match}"/>'))
                <StackPanel Margin="0,0,0,26">
                    $(New-FormField 'Give OneDrive access to (email)' '<TextBox x:Name="txtOneDriveAccess"/><TextBlock x:Name="tbOneDriveMatch" Style="{StaticResource Match}"/>')
                </StackPanel>

                <!-- Extras -->
                <TextBlock Style="{StaticResource SectionTitle}" Text="Extras"/>
                $(New-FormRow '<StackPanel><CheckBox x:Name="chkOneDriveReadOnly" Content="Make OneDrive read-only"/><CheckBox x:Name="chkCancelMeetings" Content="Cancel meetings they organized" ToolTip="Sends a cancellation to everyone invited. This cannot be undone."/><CheckBox x:Name="chkKeepMainLicense" Content="Keep license" IsChecked="True" ToolTip="Keeps the license picked as the main one on the new user form, such as Microsoft 365 E3. Extra licenses are still removed."/></StackPanel>' '<StackPanel><CheckBox x:Name="chkTestMode" Content="Skip notifications" ToolTip="Sends no Salesforce or Vanta email, and creates no 8x8 ticket. The user is still terminated for real."/><CheckBox x:Name="chkSetOOO" Content="Set an out of office reply"/></StackPanel>')
                <StackPanel Margin="0,0,0,14" Visibility="{Binding IsChecked, ElementName=chkSetOOO, Converter={StaticResource ShowWhenTicked}}">
                    $(New-FormField 'Out of office message (sent to people outside the company)' '<TextBox x:Name="txtOutOfOffice" Height="80" IsEnabled="False" TextWrapping="Wrap" AcceptsReturn="True" VerticalScrollBarVisibility="Auto"/>')
                </StackPanel>

                <Expander x:Name="expOptions" Header="More options" Margin="0,0,0,8">
                    <StackPanel Margin="0,12,0,0">
                        $(New-FormField 'Intune devices' '<ComboBox x:Name="cboDevices" SelectedIndex="0" HorizontalAlignment="Stretch" ToolTip="Retire removes company data only. Wipe erases company-owned devices."><ComboBoxItem Content="Leave as they are"/><ComboBoxItem Content="Retire all"/><ComboBoxItem Content="Wipe company-owned, retire others"/></ComboBox>')
                    </StackPanel>
                </Expander>
            </StackPanel>
        </ScrollViewer>

        <!-- What is missing, and the buttons -->
        <DockPanel Grid.Row="2" Margin="0,12,0,0">
            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                <Button x:Name="btnReset" Content="Reset" Margin="0,0,8,0"/>
                <Button x:Name="btnCancel" Content="Cancel" Margin="0,0,8,0"/>
                <Button x:Name="btnPreview" Content="Preview only" ToolTip="Lists what would be done, without changing anything." Margin="0,0,8,0"/>
                <Button x:Name="btnSubmit" Content="Terminate user" Style="{DynamicResource AccentButtonStyle}"/>
            </StackPanel>
            <StackPanel VerticalAlignment="Center" Margin="0,0,12,0">
                <TextBlock x:Name="tbMissing" TextWrapping="Wrap" Opacity="0.75"/>
                <TextBlock x:Name="tbStatus" TextWrapping="Wrap"/>
            </StackPanel>
        </DockPanel>
    </Grid>
</Window>
"@

    # Parse XAML
    $XAMLReader = [System.Xml.XmlNodeReader]::new($XAML)
    $Window = [Windows.Markup.XamlReader]::Load($XAMLReader)

    # Create namespace manager for XPath queries
    $nsManager = New-Object System.Xml.XmlNamespaceManager($XAML.NameTable)
    $nsManager.AddNamespace("x", "http://schemas.microsoft.com/winfx/2006/xaml")

    # Get all form controls by name and create variables
    $XAML.SelectNodes("//*[@x:Name]", $nsManager) | ForEach-Object {
        $Name = $_.Name
        Set-Variable -Name $Name -Value $Window.FindName($Name) -Force
    }

    # Validation function
    function Test-EmailAddress {
        param ([string]$Email)
        return $Email -match '^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
    }

    function Show-ValidationError {
        param (
            [string]$Message,
            [string]$Title = "Validation Error"
        )
        Show-CustomAlert -Message $Message -AlertType "Error" -Title $Title
    }

    function Show-StatusMessage {
        param (
            [string]$Message,
            [ValidateSet("Info", "Success", "Warning", "Error")]
            [string]$Type = "Info"
        )
        $tbStatus.Text = $Message
        switch ($Type) {
            "Info" { $tbStatus.Foreground = "#0078D7" }
            "Success" { $tbStatus.Foreground = "#107C10" }
            "Warning" { $tbStatus.Foreground = "#FFB900" }
            "Error" { $tbStatus.Foreground = "#E81123" }
        }
    }

    # Function to reset the form
    function Reset-Form {
        $txtUserToTerminate.Text = ""
        $txtMailboxControl.Text = ""
        $txtForwardMailbox.Text = ""
        $txtOneDriveAccess.Text = ""
        $chkOneDriveReadOnly.IsChecked = $false
        $chkTestMode.IsChecked = $false
        $chkSetOOO.IsChecked = $false
        $txtOutOfOffice.Text = ""
        $txtOutOfOffice.IsEnabled = $false
        $cboDevices.SelectedIndex = 0
        $chkCancelMeetings.IsChecked = $false
        $chkKeepMainLicense.IsChecked = $true
        Show-StatusMessage -Message "Form has been reset" -Type "Info"
    }

    # Function to get form data
    function Get-FormData {
        return [PSCustomObject]@{
            InputUser               = $txtUserToTerminate.Text
            InputUserFullControl    = $txtMailboxControl.Text
            InputUserFWD            = $txtForwardMailbox.Text
            InputUserOneDriveAccess = $txtOneDriveAccess.Text
            SetOneDriveReadOnly     = $chkOneDriveReadOnly.IsChecked
            TestModeEnabled         = $chkTestMode.IsChecked
            OutOfOfficeMessage      = $txtOutOfOffice.Text.Trim()
            SetOOO                  = [bool]$chkSetOOO.IsChecked
            DeviceAction            = @('None', 'Retire', 'Wipe')[[Math]::Max(0, $cboDevices.SelectedIndex)]
            CancelMeetings          = [bool]$chkCancelMeetings.IsChecked
            KeepMainLicense         = [bool]$chkKeepMainLicense.IsChecked
        }
    }

    # Wire OOO checkbox to enable/disable message text box
    $chkSetOOO.Add_Checked({ $txtOutOfOffice.IsEnabled = $true })
    $chkSetOOO.Add_Unchecked({ $txtOutOfOffice.IsEnabled = $false; $txtOutOfOffice.Text = "" })

    function Update-FormHints {
        # Shows what is still missing, and what is switched on inside the closed fold-out
        $missing = @(
            if (-not (Test-EmailAddress -Email $txtUserToTerminate.Text)) { 'user to terminate' }
            if ($chkSetOOO.IsChecked -and -not $txtOutOfOffice.Text.Trim()) { 'out of office message' }
        )
        $tbMissing.Text = if ($missing) { "Still needed: $($missing -join ', ')" } else { '' }
        $options = @(
            if ($cboDevices.SelectedIndex -eq 1) { 'retire devices' } elseif ($cboDevices.SelectedIndex -eq 2) { 'WIPE DEVICES' }
        )
        $expOptions.Header = if ($options) { "More options: $($options -join ', ')" } else { 'More options' }
    }

    # Show who was matched under each email field when leaving it
    $txtUserToTerminate.Tag = $tbUserMatch
    $txtMailboxControl.Tag = $tbMailboxMatch
    $txtForwardMailbox.Tag = $tbForwardMatch
    $txtOneDriveAccess.Tag = $tbOneDriveMatch
    foreach ($textBox in @($txtUserToTerminate, $txtMailboxControl, $txtForwardMailbox, $txtOneDriveAccess)) {
        $textBox.Add_TextChanged({ $this.Tag.Text = ''; Update-FormHints })
        $textBox.Add_LostFocus({
                $label = $this.Tag
                $label.Foreground = '#E5484D'
                if (-not $this.Text) { return }
                if (-not (Test-EmailAddress -Email $this.Text)) { $label.Text = 'Not a valid email address'; return }
                try {
                    $person = Invoke-RestMethod -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($this.Text))?`$select=displayName,jobTitle,accountEnabled" -Headers $script:GraphHeaders -ErrorAction Stop
                    $title = if ($person.jobTitle) { $person.jobTitle } else { 'no job title' }
                    $label.Text = "$($person.displayName), $title$(if (-not $person.accountEnabled) { ' - ACCOUNT DISABLED' })"
                    if ($person.accountEnabled) { $label.Foreground = '#2EA043' }
                } catch {
                    $label.Text = if ([int]$_.Exception.Response.StatusCode -eq 404) { "No user found for $($this.Text)" } else { "Could not look up $($this.Text)" }
                }
            })
    }

    # Keep the hints current
    $updateHints = { Update-FormHints }
    $cboDevices.Add_SelectionChanged($updateHints)
    $chkSetOOO.Add_Checked($updateHints)
    $chkSetOOO.Add_Unchecked($updateHints)
    $txtOutOfOffice.Add_TextChanged($updateHints)
    Update-FormHints

    # Add button click handlers. Preview and Submit share the same validation.
    $submitForm = {
            # Validate required user email
            if (-not $txtUserToTerminate.Text -or -not (Test-EmailAddress -Email $txtUserToTerminate.Text)) {
                Show-ValidationError -Message "Please enter a valid email address for the user to terminate."
                return
            }

            if ($chkSetOOO.IsChecked -and -not $txtOutOfOffice.Text.Trim()) {
                Show-ValidationError -Message "Enter the out of office message, or untick 'Set an out of office reply'."
                return
            }

            # Validate optional email fields if they're not empty
            $optionalEmails = @{
                'full mailbox access' = $txtMailboxControl
                'email forwarding'    = $txtForwardMailbox
                'OneDrive access'     = $txtOneDriveAccess
            }

            foreach ($field in $optionalEmails.GetEnumerator()) {
                if ($field.Value.Text -and -not (Test-EmailAddress -Email $field.Value.Text)) {
                    Show-ValidationError -Message "Please enter a valid email address for $($field.Key)."
                    return
                }
            }

            $Window.DialogResult = $true
            $Window.Close()
        }
    $btnSubmit.Add_Click({ $script:PreviewMode = $false; & $submitForm })
    $btnPreview.Add_Click({ $script:PreviewMode = $true; & $submitForm })

    $btnCancel.Add_Click({
            $Window.DialogResult = $false
            $Window.Close()
        })

    $btnReset.Add_Click({ Reset-Form })

    # Show the window
    $result = $Window.ShowDialog()

    # Return results if the form was submitted
    if ($result -eq $true) {
        return Get-FormData
    } else {
        return $null
    }
}

function Get-TerminationPrerequisites {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$User
    )

    try {

        try {
            $properties = @(
                'Id',
                'Mail',
                'UserPrincipalName',
                'DisplayName',
                'Department',
                'OfficeLocation',
                'OnPremisesSyncEnabled'
            )

            $selectQuery = [string]::Join(',', $properties)

            $termUserQuery = "https://graph.microsoft.com/v1.0/users/$User`?`$select=$selectQuery"
            $termUserResponse = Invoke-RestMethod -Method GET -Uri $termUserQuery -Headers $script:GraphHeaders

            # Build Hashtable from Response
            $MgUser = @{}
            foreach ($prop in $properties) {
                $MgUser[$prop] = $termUserResponse.$prop
            }

            $SkipADTasks = $false

        } catch {
            Exit-Script -Message "Could not find user in EntraID/Azure: $_" -ExitCode UserNotFound
        }

        if ($mgUser.OnPremisesSyncEnabled -ne $true) {
            $SkipADTasks = $true

            if (Get-Command Get-ADUser -ErrorAction SilentlyContinue) {
                $checkUserFromAD = Get-ADUser -Filter "userPrincipalName -eq '$User'" -Properties MemberOf -ErrorAction SilentlyContinue
                if ($checkUserFromAD) {
                    $SkipADTasks = $false
                    $AccountNotLinked = $true
                }
            } else {
                Write-Verbose "Get-ADUser is not available. Skipping AD check."
            }
        }

        if (-not $SkipADTasks) {
            # Find user in AD with more flexible search
            Write-StatusMessage -Message "Attempting to find $User in Active Directory" -Type 'INFO'

            # Try exact UPN match first
            $UserFromAD = Get-ADUser -Filter "userPrincipalName -eq '$User'" -Properties MemberOf -ErrorAction SilentlyContinue

            # If no exact UPN match, try email match
            if (-not $UserFromAD) {
                $UserFromAD = Get-ADUser -Filter "mail -eq '$User'" -Properties MemberOf -ErrorAction SilentlyContinue
            }

            # If still no match, try partial matches
            if (-not $UserFromAD) {
                $partialMatches = Get-ADUser -Filter "userPrincipalName -like '*$User*' -or mail -like '*$User*' -or displayName -like '*$User*'" `
                    -Properties MemberOf, UserPrincipalName, Mail, DisplayName

                if ($partialMatches) {
                    if (@($partialMatches).Count -gt 1) {
                        $matchList = ($partialMatches | ForEach-Object { "$($_.DisplayName) ($($_.UserPrincipalName))" }) -join ', '
                        Exit-Script -Message "Multiple AD users matched '$User' — termination aborted. Matches: $matchList" -ExitCode GeneralError
                    } else {
                        $UserFromAD = Get-ADUser -Identity $partialMatches[0].DistinguishedName -Properties MemberOf
                    }
                }
            }

            if (-not $UserFromAD) {
                Exit-Script -Message "Could not find user $User in Active Directory" -ExitCode UserNotFound
            }

            # Find Disabled Users OU
            Write-StatusMessage -Message "Attempting to find Disabled users OU" -Type 'INFO'
            $DisabledOUs = @(Get-ADOrganizationalUnit -Filter 'Name -like "*disabled*"')

            if ($DisabledOUs.count -gt 0) {
                # Set the destination OU to the first one found
                $DestinationOU = $DisabledOUs[0].DistinguishedName

                # Try to find user specific OU
                foreach ($OU in $DisabledOUs) {
                    if ($OU.DistinguishedName -like '*user*') {
                        $DestinationOU = $OU.DistinguishedName
                    }
                }
            } else {
                Exit-Script -Message "Could not find disabled OU in Active Directory" -ExitCode GeneralError
            }
        } else {
            $UserFromAD = $null
            $DestinationOU = $null
        }

        # Find user in Exchange (always run)
        $MailboxIdentity = if ($UserFromAD) { $UserFromAD.UserPrincipalName } elseif ($mgUser.UserPrincipalName) { $mgUser.UserPrincipalName } else { $mgUser.Mail }
        if (-not $MailboxIdentity) {
            Exit-Script -Message "Could not determine mailbox identity: user has no UPN or mail attribute" -ExitCode UserNotFound
        }
        Write-StatusMessage -Message "Attempting to find $MailboxIdentity in Exchange" -Type 'INFO'
        try {
            $365Mailbox = Get-Mailbox -Identity $MailboxIdentity -ErrorAction Stop
            if (@($365Mailbox).Count -gt 1) {
                Exit-Script -Message "Multiple mailboxes returned for '$MailboxIdentity' — termination aborted. Provide a more specific identifier." -ExitCode GeneralError
            }
        } catch {
            Exit-Script -Message "Could not find user in Exchange: $_" -ExitCode UserNotFound
        }

        # Return all the collected information
        return @{
            EntraAttributesBackedUp = $false  # Set after Export-TerminationBackup has run
            selectUserFromAD        = $UserFromAD
            selectDestinationOU     = $DestinationOU
            selectMailbox           = $365Mailbox
            selectMgUser            = $mgUser
            OnPremisesSyncEnabled   = $($mgUser.OnPremisesSyncEnabled)
            AccountNotLinked        = $AccountNotLinked
        }

    } catch {
        Exit-Script -Message "Failed to validate termination prerequisites: $_" -ExitCode UserNotFound
    }
}

function ConvertTo-PlainValue {
    # Turns an Exchange or AD value into text, a number, true/false or a list of text, so it saves cleanly as JSON
    param ($Value)

    if ($null -eq $Value -or $Value -is [bool] -or $Value -is [int] -or $Value -is [long]) { return $Value }
    if ($Value -is [datetime]) { return $Value.ToString('o') }
    if ($Value -is [System.Collections.IEnumerable] -and $Value -isnot [string]) { return , @($Value | ForEach-Object { "$_" }) }
    return "$Value"
}

function ConvertTo-PlainObject {
    param ($InputObject, [string[]]$Properties)

    $plain = [ordered]@{}
    foreach ($property in $Properties) { $plain[$property] = ConvertTo-PlainValue $InputObject.$property }
    return $plain
}

function Get-UserBackup {
    <#
        .SYNOPSIS
            Reads everything about the user that is needed to recreate them. Makes no changes.
        .NOTES
            The new user script imports this file. Keep the section names the same in both scripts.
            Parts that could not be read are listed in 'notSaved'.
    #>
    param (
        [Parameter(Mandatory)][hashtable]$UserInfo,
        [Parameter(Mandatory)][hashtable]$PsaHeaders,
        [Parameter(Mandatory)]$Request
    )

    $userId = $UserInfo.selectMgUser.Id
    $userUri = "https://graph.microsoft.com/v1.0/users/$userId"
    $notSaved = [System.Collections.Generic.List[string]]::new()
    $backup = [ordered]@{
        backupType    = 'CompassUser'
        backupVersion = 1
        createdAt     = (Get-Date).ToString('o')
        createdBy     = "$env:USERDOMAIN\$env:USERNAME"
        scriptVersion = $script:Version
        userId        = $userId
    }

    # One unreadable part must not lose the rest
    $save = {
        param ([string]$Part, [scriptblock]$Read)
        try {
            $backup[$Part] = & $Read
        } catch {
            $backup[$Part] = $null
            $notSaved.Add($Part)
            Write-StatusMessage -Message "Could not read this for the backup: $Part ($($_.Exception.Message))" -Type WARN
        }
    }

    & $save 'entra' {
        $entraProperties = @(
            'id', 'accountEnabled', 'displayName', 'givenName', 'surname', 'userPrincipalName', 'mail', 'mailNickname', 'otherMails', 'proxyAddresses',
            'businessPhones', 'mobilePhone', 'faxNumber', 'officeLocation', 'department', 'jobTitle', 'companyName',
            'streetAddress', 'city', 'state', 'postalCode', 'country', 'usageLocation', 'preferredLanguage', 'preferredDataLocation',
            'employeeId', 'employeeType', 'employeeHireDate', 'employeeOrgData', 'userType', 'ageGroup', 'passwordPolicies', 'showInAddressList',
            'createdDateTime', 'onPremisesSyncEnabled', 'onPremisesImmutableId', 'onPremisesSamAccountName', 'onPremisesDistinguishedName',
            'onPremisesExtensionAttributes', 'licenseAssignmentStates'
        )
        Invoke-GraphWithRetry -Uri "$($userUri)?`$select=$($entraProperties -join ',')" | Select-Object $entraProperties
    }
    & $save 'manager' {
        try {
            Invoke-GraphWithRetry -Uri "$userUri/manager?`$select=id,displayName,userPrincipalName" | Select-Object id, displayName, userPrincipalName
        } catch {
            if ([int]$_.Exception.Response.StatusCode -ne 404) { throw }  # 404 means they have no manager
        }
    }
    & $save 'directReports' {
        , @(Get-GraphItems -Uri "$userUri/directReports?`$select=id,displayName,userPrincipalName" | Select-Object id, displayName, userPrincipalName)
    }
    & $save 'licenses' {
        $states = @((Invoke-GraphWithRetry -Uri "$($userUri)?`$select=licenseAssignmentStates").licenseAssignmentStates)
        $details = @((Invoke-GraphWithRetry -Uri "$userUri/licenseDetails").value)
        , @($details | Where-Object { $_ } | ForEach-Object {
                $license = $_
                $assignments = @($states | Where-Object { $_.skuId -eq $license.skuId })
                $direct = @($assignments | Where-Object { -not $_.assignedByGroup })
                [ordered]@{
                    skuId            = $license.skuId
                    skuPartNumber    = $license.skuPartNumber
                    assignedDirectly = $direct.Count -gt 0
                    assignedByGroups = @($assignments.assignedByGroup | Where-Object { $_ })
                    disabledPlans    = @(@($direct + $assignments)[0].disabledPlans | Where-Object { $_ })
                }
            })
    }

    $memberships = { @(Get-GraphItems -Uri "$userUri/memberOf") }
    & $save 'groups' {
        , @(& $memberships | Where-Object { $_.'@odata.type' -eq '#microsoft.graph.group' } | ForEach-Object {
                [ordered]@{
                    id                 = $_.id
                    displayName        = $_.displayName
                    mail               = $_.mail
                    groupType          = if ($_.groupTypes -contains 'Unified') { 'Unified' } elseif ($_.mailEnabled -and $_.securityEnabled) { 'Mail-Enabled Security' } elseif ($_.securityEnabled) { 'Security' } else { 'Distribution' }
                    dynamic            = $_.groupTypes -contains 'DynamicMembership'
                    syncedFromAD       = $_.onPremisesSyncEnabled -eq $true
                    isAssignableToRole = $_.isAssignableToRole -eq $true
                }
            })
    }
    & $save 'ownedGroups' {
        , @(Get-GraphItems -Uri "$userUri/ownedObjects/microsoft.graph.group" | Where-Object { $_.id } | Select-Object id, displayName, mail)
    }
    & $save 'adminRoles' {
        , @(& $memberships | Where-Object { $_.'@odata.type' -eq '#microsoft.graph.directoryRole' } | Select-Object id, displayName, roleTemplateId)
    }
    & $save 'eligibleAdminRoles' {
        , @(Get-UserEligibleRoles -UserId $userId | Select-Object RoleName, roleDefinitionId, directoryScopeId, startDateTime, endDateTime)
    }
    & $save 'appAssignments' {
        , @(Get-GraphItems -Uri "$userUri/appRoleAssignments" | Where-Object { $_.principalType -eq 'User' -and $_.principalId -eq $userId } |
            Select-Object resourceDisplayName, resourceId, appRoleId)
    }
    & $save 'appConsents' {
        , @(Get-GraphItems -Uri "https://graph.microsoft.com/v1.0/oauth2PermissionGrants?`$filter=principalId eq '$userId'" | Where-Object { $_.principalId -eq $userId } |
            Select-Object clientId, resourceId, consentType, scope)
    }
    & $save 'devices' {
        , @(Get-GraphItems -Uri "$userUri/ownedDevices" | Where-Object { $_.id } | Select-Object id, deviceId, displayName, operatingSystem, operatingSystemVersion, trustType)
    }

    & $save 'mailbox' {
        $mailboxProperties = @(
            'PrimarySmtpAddress', 'EmailAddresses', 'Alias', 'RecipientTypeDetails', 'ExchangeGuid', 'HiddenFromAddressListsEnabled',
            'DeliverToMailboxAndForward', 'ForwardingSmtpAddress', 'GrantSendOnBehalfTo', 'LitigationHoldEnabled', 'LitigationHoldDuration', 'InPlaceHolds',
            'ArchiveStatus', 'ArchiveName', 'RetentionPolicy', 'MaxSendSize', 'MaxReceiveSize', 'MessageCopyForSentAsEnabled', 'MessageCopyForSendOnBehalfEnabled'
        ) + @(1..15 | ForEach-Object { "CustomAttribute$_" })
        $mailbox = $UserInfo.selectMailbox
        $saved = ConvertTo-PlainObject -InputObject $mailbox -Properties $mailboxProperties

        # An address, because the name alone may not be unique later
        $saved.ForwardingAddress = if ($mailbox.ForwardingAddress) { "$((Get-Recipient -Identity "$($mailbox.ForwardingAddress)" -ErrorAction Stop).PrimarySmtpAddress)" }
        $saved
    }
    & $save 'mailboxPermissions' {
        $fullAccess = @(Get-MailboxPermission -Identity $userId -ErrorAction Stop | Where-Object { -not $_.IsInherited -and -not $_.Deny -and "$($_.User)" -notlike 'NT AUTHORITY\*' })
        $sendAs = @(Get-RecipientPermission -Identity $userId -ErrorAction Stop | Where-Object { -not $_.IsInherited -and "$($_.Trustee)" -notlike 'NT AUTHORITY\*' })
        [ordered]@{
            fullAccess = @($fullAccess | Where-Object { "$($_.AccessRights)" -match 'FullAccess' } | ForEach-Object { "$($_.User)" })
            sendAs     = @($sendAs | ForEach-Object { "$($_.Trustee)" })
        }
    }
    & $save 'regionalSettings' {
        ConvertTo-PlainObject -InputObject (Get-MailboxRegionalConfiguration -Identity $userId -ErrorAction Stop) -Properties 'TimeZone', 'Language', 'DateFormat', 'TimeFormat'
    }
    & $save 'autoReply' {
        ConvertTo-PlainObject -InputObject (Get-MailboxAutoReplyConfiguration -Identity $userId -ErrorAction Stop) -Properties 'AutoReplyState', 'StartTime', 'EndTime', 'ExternalAudience', 'InternalMessage', 'ExternalMessage'
    }
    & $save 'inboxRules' {
        , @(Get-InboxRule -Mailbox $userId -ErrorAction Stop | ForEach-Object {
                ConvertTo-PlainObject -InputObject $_ -Properties @($_.PSObject.Properties.Name | Where-Object { $_ -notmatch '^(PS|RunspaceId|ObjectState|IsValid)' })
            })
    }
    & $save 'connectWiseMember' {
        $member = Invoke-ConnectWiseManageAPI -Method 'GET' -Headers $PsaHeaders -Endpoint 'system/members' -Conditions "officeemail='$($UserInfo.selectMgUser.Mail)'"
        if (-not $member.Success) { throw $member.Error }
        , @($member.Content)
    }

    if ($UserInfo.selectUserFromAD) {
        & $save 'activeDirectory' {
            $adProperties = @(
                'displayName', 'GivenName', 'Surname', 'SamAccountName', 'UserPrincipalName', 'mail', 'proxyAddresses', 'company', 'Title', 'Manager',
                'physicalDeliveryOfficeName', 'Department', 'streetAddress', 'l', 'st', 'postalCode', 'c', 'facsimileTelephoneNumber', 'mobile',
                'telephoneNumber', 'wWWHomePage', 'Description', 'employeeID', 'DistinguishedName'
            ) + @(1..15 | ForEach-Object { "extensionAttribute$_" })
            $adUser = Get-ADUser -Identity $UserInfo.selectUserFromAD.SamAccountName -Properties $adProperties -ErrorAction Stop
            $saved = ConvertTo-PlainObject -InputObject $adUser -Properties $adProperties
            $saved.groups = @($UserInfo.selectUserFromAD.MemberOf | ForEach-Object {
                    ConvertTo-PlainObject -InputObject (Get-ADGroup -Identity $_ -Properties Description -ErrorAction Stop) -Properties 'Name', 'Description', 'GroupCategory', 'GroupScope', 'DistinguishedName'
                })
            $saved
        }
    }

    # What this termination sets on the mailbox and OneDrive, so that an import can undo it
    $backup.termination = [ordered]@{
        mailboxAccessGivenTo  = "$($Request.InputUserFullControl)".Trim()
        mailForwardedTo       = "$($Request.InputUserFWD)".Trim()
        oneDriveAccessGivenTo = "$($Request.InputUserOneDriveAccess)".Trim()
        oneDriveReadOnly      = [bool]$Request.SetOneDriveReadOnly
        outOfOfficeSet        = [bool]$Request.SetOOO
    }
    $backup.notSaved = @($notSaved)
    return $backup
}

function Export-TerminationBackup {
    # Saves the user to one JSON file before anything is changed. Stops the script if that fails.
    param (
        [Parameter(Mandatory)][hashtable]$UserInfo,
        [Parameter(Mandatory)][hashtable]$PsaHeaders,
        [Parameter(Mandatory)]$Request,
        [Parameter(Mandatory)][string]$Folder
    )

    Write-StatusMessage -Message "Saving the user's details, groups, licenses and mailbox settings..." -Type INFO
    $backup = Get-UserBackup -UserInfo $UserInfo -PsaHeaders $PsaHeaders -Request $Request

    # Timestamped, so that running this again never overwrites a good backup with cleared values
    $safeName = "$($UserInfo.selectMgUser.UserPrincipalName)" -replace '[^\w@.\-]', '_'
    $path = Join-Path $Folder "$($safeName)_Backup_$(Get-Date -Format 'yyyyMMdd-HHmmss').json"
    try {
        $backup | ConvertTo-Json -Depth 20 -ErrorAction Stop | Set-Content -Path $path -Encoding utf8 -ErrorAction Stop
        if ((Get-Content -Path $path -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop).userId -ne $UserInfo.selectMgUser.Id) { throw "The saved file could not be read back" }
    } catch {
        Exit-Script -Message "The backup could not be saved to $path. Nothing was changed: $_" -ExitCode GeneralError
    }
    Write-StatusMessage -Message "Backup saved to: $path" -Type OK

    # These cannot be read again after this run has removed them
    $important = @($backup.notSaved | Where-Object { $_ -in @('entra', 'manager', 'licenses', 'groups', 'ownedGroups', 'mailbox', 'activeDirectory') })
    if ($important) {
        Write-StatusMessage -Message "The backup is missing: $($important -join ', '). That cannot be restored later." -Type ERROR
        if ((Read-Host "Terminate anyway? (y/N)") -ne 'y') {
            Exit-Script -Message "Stopped because the backup was not complete. Nothing was changed." -ExitCode Cancelled
        }
    }

    return @{ Path = $path; EntraSaved = 'entra' -notin $backup.notSaved }
}

function Disable-ADUser {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [Microsoft.ActiveDirectory.Management.ADUser]
        $UserFromAD,

        [Parameter(Mandatory)]
        [string]$DestinationOU
    )

    try {
        Write-StatusMessage -Message "Performing Active Directory Steps" -Type INFO

        # Disable first and on its own, so a cleanup problem can never leave the account enabled
        try {
            Set-ADUser -Identity $UserFromAD.SamAccountName -Enabled $false -ErrorAction Stop
            Write-StatusMessage -Message "AD account disabled" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to disable AD account: $_" -Type ERROR
            throw
        }

        # Reset the password to a random value. Done twice so the old password is no longer the cached previous one.
        try {
            foreach ($pass in 1..2) {
                $randomPassword = [Convert]::ToBase64String([System.Security.Cryptography.RandomNumberGenerator]::GetBytes(32)) + 'aA1!'
                Set-ADAccountPassword -Identity $UserFromAD.SamAccountName -Reset -NewPassword (ConvertTo-SecureString $randomPassword -AsPlainText -Force) -ErrorAction Stop
            }
            Write-StatusMessage -Message "AD password reset to a random value" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to reset AD password: $_" -Type ERROR
            $script:failedSteps.Add('AD password reset')
        }

        # Clear attributes and hide from address lists
        try {
            $SetADUserParams = @{
                Identity    = $UserFromAD.SamAccountName
                Description = "Disabled on $(Get-Date -Format 'FileDate')"
                Replace     = @{msExchHideFromAddressLists = $true }
                Clear       = @(
                    'company',
                    'Title',
                    'Manager',
                    'physicalDeliveryOfficeName',
                    'Department',
                    'facsimileTelephoneNumber',
                    'l', # l is for Location because Microsoft AD attributes are stupid
                    'c', # c is for Country because Microsoft AD attributes are stupid
                    'wWWHomePage',
                    'mobile',
                    'telephoneNumber',
                    'extensionAttribute1',
                    'extensionAttribute2',
                    'extensionAttribute3',
                    'extensionAttribute4',
                    'extensionAttribute5',
                    'extensionAttribute6',
                    'extensionAttribute7',
                    'extensionAttribute8',
                    'extensionAttribute9',
                    'extensionAttribute10',
                    'extensionAttribute11',
                    'extensionAttribute12',
                    'extensionAttribute13',
                    'extensionAttribute14',
                    'extensionAttribute15'
                )
            }

            Set-ADUser @SetADUserParams -ErrorAction Stop
            Write-StatusMessage -Message "AD attributes cleared" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to clear AD attributes: $_" -Type ERROR
            $script:failedSteps.Add('AD attribute cleanup')
        }

        # Move user to disabled OU
        Write-StatusMessage -Message "Moving user to Disabled OU" -Type INFO
        try {
            $UserFromAD | Move-ADObject -TargetPath $DestinationOU -ErrorAction Stop
            Write-StatusMessage -Message "Successfully moved user to disabled OU" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to move user to disabled OU: $_" -Type ERROR
            $script:failedSteps.Add('Move to disabled OU')
        }
    } catch {
        Write-StatusMessage -Message "Critical error in Disable-ADUser" -Type ERROR
        throw
    }
}

function Remove-ADUserGroups {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [Microsoft.ActiveDirectory.Management.ADUser]
        $ADUser
    )

    try {
        Write-StatusMessage -Message "Starting AD group removal process" -Type INFO

        $groupDetails = $ADUser.MemberOf | ForEach-Object {
            Get-ADGroup $_ -Properties Name, DistinguishedName
        } | Select-Object Name, DistinguishedName

        # Remove from all groups
        foreach ($group in $groupDetails) {
            try {
                Remove-ADGroupMember -Identity $group.DistinguishedName -Members $ADUser.SamAccountName -Confirm:$false -ErrorAction Stop
                Write-StatusMessage -Message "Removed from group: $($group.Name)" -Type OK
            } catch {
                Write-StatusMessage -Message "Failed to remove from group $($group.Name): $_" -Type ERROR
                $script:failedSteps.Add("AD group '$($group.Name)'")
            }
        }

    } catch {
        Write-StatusMessage -Message "Error in Remove-UserGroups: $($_.Exception.Message)" -Type ERROR
        throw
    }
}

function Disable-GraphUser {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [hashtable]
        $User,

        # Only disable sign-in. Used for synced users, whose attributes are mastered in AD.
        [Parameter()]
        [switch]$AccountOnly,

        # Leave attributes in place, e.g. when they could not be backed up first.
        [Parameter()]
        [switch]$KeepAttributes
    )

    try {
        Write-StatusMessage -Message "Performing Microsoft Graph Steps" -Type INFO

        # Disable first and on its own, so a cleanup problem can never leave the account enabled
        try {
            $null = Invoke-RestMethod -Method PATCH -Uri "https://graph.microsoft.com/v1.0/users/$($User.Id)" -Headers $script:GraphHeaders -Body (@{ accountEnabled = $false } | ConvertTo-Json) -ContentType "application/json" -ErrorAction Stop
            Write-StatusMessage -Message "Entra account disabled" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to disable Entra account: $_" -Type ERROR
            throw
        }

        if ($AccountOnly) { return }

        # Clear attributes
        try {
            if ($KeepAttributes) { throw "Attributes were not backed up, so they have been left in place" }

            # Build the update payload
            $updateUserParams = @{
                businessPhones = @()
                mobilePhone    = $null
                officeLocation = $null
                department     = $null
                jobTitle       = $null
                companyName    = $null
                faxNumber      = $null
                streetAddress  = $null
                city           = $null
                state          = $null
                postalCode     = $null
                country        = $null
                employeeType   = "Disabled on $(Get-Date -Format 'FileDate')"
            }

            # Convert to JSON with nulls included
            $bodyJson = $updateUserParams | ConvertTo-Json -Depth 3

            # Send the PATCH request
            $null = Invoke-RestMethod -Method PATCH -Uri "https://graph.microsoft.com/v1.0/users/$($User.Id)" -Headers $script:GraphHeaders -Body $bodyJson -ContentType "application/json" -ErrorAction Stop

            Write-StatusMessage -Message "Entra attributes cleared" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to clear Entra attributes: $_" -Type ERROR
            $script:failedSteps.Add('Entra attribute cleanup')
        }

        # Hide user from address lists using Exchange PowerShell
        try {
            Set-Mailbox -Identity $User.Id -HiddenFromAddressListsEnabled $true -ErrorAction Stop
            Write-StatusMessage -Message "User hidden from address lists" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to hide user from address lists: $_" -Type ERROR
            $script:failedSteps.Add('Hide from address lists')
        }

    } catch {
        Write-StatusMessage -Message "Critical error in Disable-GraphUser: $_" -Type ERROR
        throw
    }
}

function Remove-UserSessions {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [hashtable]
        $User
    )

    try {
        # Revoke all sessions
        Write-StatusMessage -Message "Revoking all user signed in sessions" -Type INFO
        try {
            $null = Invoke-RestMethod -Method POST -Uri "https://graph.microsoft.com/v1.0/users/$($User.Id)/revokeSignInSessions" -Headers $script:GraphHeaders -ErrorAction Stop
            Write-StatusMessage -Message "Successfully revoked all user sessions" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to revoke user sessions: $_" -Type ERROR
            $script:failedSteps.Add('Session revocation')
        }

        # Remove authentication methods
        Write-StatusMessage -Message "Removing user authentication methods" -Type INFO

        # Define mapping of auth types to URI segments and log messages
        $authMethodMap = @{
            "#microsoft.graph.phoneAuthenticationMethod"                   = @{ Path = "phoneMethods"; Message = "Removed Phone Authentication Method" }
            "#microsoft.graph.windowsHelloForBusinessAuthenticationMethod" = @{ Path = "windowsHelloForBusinessMethods"; Message = "Removed Windows Hello for Business Method" }
            "#microsoft.graph.microsoftAuthenticatorAuthenticationMethod"  = @{ Path = "microsoftAuthenticatorMethods"; Message = "Removed Microsoft Authenticator Method" }
            "#microsoft.graph.fido2AuthenticationMethod"                   = @{ Path = "fido2Methods"; Message = "Removed FIDO2 Authenticator Method" }
            "#microsoft.graph.softwareOathAuthenticationMethod"            = @{ Path = "softwareOathMethods"; Message = "Removed Software Oath Method" }
            "#microsoft.graph.temporaryAccessPassAuthenticationMethod"     = @{ Path = "temporaryAccessPassMethods"; Message = "Removed Temporary Access Pass Method" }
        }

        try {
            # Get authentication methods
            $authMethods = Invoke-RestMethod -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$($User.Id)/authentication/methods" -Headers $script:GraphHeaders -ErrorAction Stop

            foreach ($authMethod in $authMethods.value) {
                $authType = $authMethod.'@odata.type'
                $methodId = $authMethod.id

                # Skip non-removable or unknown methods
                if ($authType -eq "#microsoft.graph.passwordAuthenticationMethod") {
                    Write-StatusMessage -Message "Skipping password authentication method (cannot be removed)" -Type INFO
                    continue
                }

                if (-not $authMethodMap.ContainsKey($authType)) {
                    Write-StatusMessage -Message "Skipping unknown authentication method: $authType" -Type WARN
                    continue
                }

                $methodInfo = $authMethodMap[$authType]
                $uri = "https://graph.microsoft.com/v1.0/users/$($User.Id)/authentication/$($methodInfo.Path)/$methodId"

                try {
                    $null = Invoke-RestMethod -Method DELETE -Uri $uri -Headers $script:GraphHeaders -ErrorAction Stop
                    Write-StatusMessage -Message "$($methodInfo.Message): $methodId" -Type OK
                } catch {
                    Write-StatusMessage -Message "Failed to remove authentication method $methodId of type $authType" -Type ERROR
                }
            }

        } catch {
            Write-StatusMessage -Message "Failed to get user authentication methods for user $($User.Id)" -Type ERROR
            Write-StatusMessage -Message "Error: $($_.Exception.Message)" -Type ERROR
            Write-StatusMessage -Message "StackTrace: $($_.ScriptStackTrace)" -Type ERROR
            if ($_.Exception.Response) {
                Write-StatusMessage -Message "Response: $($_.Exception.Response)" -Type ERROR
            }
        }

        # Remove Mobile Devices
        Write-StatusMessage -Message "Removing all mobile devices" -Type INFO
        try {
            $mobileDevices = Get-MobileDevice -Mailbox $User.mail -ErrorAction Stop
            foreach ($mobileDevice in $mobileDevices) {
                Write-StatusMessage -Message "Removing mobile device: $($mobileDevice.Id)" -Type INFO
                try {
                    Remove-MobileDevice -Identity $mobileDevice.Guid -Confirm:$false -ErrorAction Stop
                    Write-StatusMessage -Message "Successfully removed mobile device: $($mobileDevice.Id)" -Type OK
                } catch {
                    Write-StatusMessage -Message "Failed to remove mobile device $($mobileDevice.Id)" -Type ERROR
                }
            }
        } catch {
            Write-StatusMessage -Message "Failed to get mobile devices" -Type ERROR
        }

        # Disable Azure AD devices
        try {
            $termUserDevices = Invoke-RestMethod -Method GET -Uri "https://graph.microsoft.com/v1.0/users/$($User.Id)/registeredDevices" -Headers $script:GraphHeaders -ErrorAction Stop

            foreach ($termUserDevice in $termUserDevices.value) {
                Write-StatusMessage -Message "Disabling registered device: $($termUserDevice.id)" -Type INFO

                try {
                    $uri = "https://graph.microsoft.com/v1.0/devices/$($termUserDevice.id)"
                    $body = @{ accountEnabled = $false } | ConvertTo-Json

                    $null = Invoke-RestMethod -Method PATCH -Uri $uri -Headers $script:GraphHeaders -Body $body -ContentType "application/json" -ErrorAction Stop

                    Write-StatusMessage -Message "Successfully disabled device: $($termUserDevice.id)" -Type OK
                } catch {
                    Write-StatusMessage -Message "Failed to disable device $($termUserDevice.id)" -Type ERROR
                }
            }
        } catch {
            Write-StatusMessage -Message "Failed to get registered devices" -Type ERROR
        }


    } catch {
        Write-StatusMessage -Message "Critical error in Remove-UserSessions" -Type ERROR
        throw
    }
}

function Invoke-ExchangeWithRetry {
    # Runs an Exchange change, trying again when Exchange has a temporary problem. Other errors are thrown right away.
    param (
        [Parameter(Mandatory)][scriptblock]$Action,
        [int]$MaxAttempts = 5,
        [int]$RetryDelaySeconds = 15
    )

    for ($exchangeAttempt = 1; $true; $exchangeAttempt++) {
        try {
            return & $Action
        } catch {
            $isTemporary = "$_" -match 'server side error|try again|timed out|timeout|temporar|too busy|throttl|unavailable|too many requests'
            if (-not $isTemporary -or $exchangeAttempt -ge $MaxAttempts) { throw }
            Write-StatusMessage -Message "Exchange had a temporary problem, trying again in $RetryDelaySeconds seconds (attempt $($exchangeAttempt + 1) of $MaxAttempts)" -Type WARN
            Start-Sleep -Seconds $RetryDelaySeconds
        }
    }
}

function Set-TerminatedMailbox {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        $Mailbox,

        [Parameter()]
        [string]$ForwardingAddress,

        [Parameter()]
        [string]$GrantAccessTo
    )

    try {
        # Disable mailbox forwarding
        Write-StatusMessage -Message "Disabling existing mailbox forwarding" -Type INFO
        try {
            Invoke-ExchangeWithRetry { Set-Mailbox -Identity $Mailbox.Identity -ForwardingAddress $null -ForwardingSmtpAddress $null -ErrorAction Stop }
            Write-StatusMessage -Message "Successfully disabled existing forwarding" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to disable existing mailbox forwarding: $_" -Type ERROR
            $script:failedSteps.Add('Clearing old mail forwarding')
        }

        # Change mailbox to shared
        Write-StatusMessage -Message "Converting to shared mailbox" -Type INFO
        try {
            Invoke-ExchangeWithRetry { Set-Mailbox -Identity $Mailbox.Identity -Type Shared -ErrorAction Stop }
            Write-StatusMessage -Message "Successfully converted to shared mailbox" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to convert to shared mailbox: $_" -Type ERROR
            $script:failedSteps.Add('Shared mailbox conversion')
        }

        # Set forwarding if specified
        if ($ForwardingAddress) {
            try {
                $forwardUser = Invoke-ExchangeWithRetry { Get-Mailbox $ForwardingAddress -ErrorAction Stop }
                Write-StatusMessage -Message "Setting up forwarding to $($forwardUser.PrimarySmtpAddress)" -Type INFO

                $mailboxParams = @{
                    Identity                   = $Mailbox.Identity
                    ForwardingAddress          = $ForwardingAddress
                    DeliverToMailboxAndForward = $False
                    ErrorAction                = 'Stop'
                }

                Invoke-ExchangeWithRetry { Set-Mailbox @mailboxParams }
                Write-StatusMessage -Message "Successfully set up mail forwarding" -Type OK
            } catch {
                Write-StatusMessage -Message "Failed to set up mail forwarding: $_" -Type ERROR
                $script:failedSteps.Add('Mail forwarding')
            }
        }

        # Grant access if specified
        if ($GrantAccessTo) {
            try {
                $accessUser = Invoke-ExchangeWithRetry { Get-Mailbox $GrantAccessTo -ErrorAction Stop }
                Write-StatusMessage -Message "Granting full access to $($accessUser.PrimarySmtpAddress)" -Type INFO

                $mailboxPermissionParams = @{
                    Identity        = $Mailbox.Identity
                    User            = $GrantAccessTo
                    AccessRights    = 'FullAccess'
                    InheritanceType = 'All'
                    AutoMapping     = $true
                    ErrorAction     = 'Stop'
                }

                $null = Invoke-ExchangeWithRetry { Add-MailboxPermission @mailboxPermissionParams }
                Write-StatusMessage -Message "Successfully granted full access permissions" -Type OK
            } catch {
                Write-StatusMessage -Message "Failed to grant mailbox permissions: $_" -Type ERROR
                $script:failedSteps.Add('Mailbox access')
            }
        }
    } catch {
        Write-StatusMessage -Message "Critical error in Set-TerminatedMailbox" -Type ERROR
        throw
    }
}

function Remove-UserFromEntraDirectoryRoles {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [hashtable]
        $User
    )

    try {
        Write-StatusMessage -Message "Checking for directory role memberships..." -Type INFO

        try {
            # Get all objects the user is a member of (paginated)
            $memberOfValues = [System.Collections.Generic.List[object]]::new()
            $memberOfUri = "https://graph.microsoft.com/v1.0/users/$($User.Id)/memberOf"
            do {
                $memberOf = Invoke-RestMethod -Method GET -Uri $memberOfUri -Headers $script:GraphHeaders -ErrorAction Stop
                $memberOfValues.AddRange($memberOf.value)
                $memberOfUri = $memberOf.'@odata.nextLink'
            } while ($memberOfUri)

            # Filter for directoryRole memberships
            $directoryRoles = $memberOfValues | Where-Object {
                $_.'@odata.type' -eq '#microsoft.graph.directoryRole'
            }

            if (-not $directoryRoles) {
                Write-StatusMessage -Message "User is not a member of any directory roles" -Type INFO
                return
            }

            Write-StatusMessage -Message "Found $($directoryRoles.Count) directory role(s)" -Type INFO

            foreach ($role in $directoryRoles) {
                try {
                    $roleId = $role.id
                    $roleName = $role.displayName

                    Write-StatusMessage -Message "Removing from role: $roleName" -Type INFO

                    $removeUri = "https://graph.microsoft.com/v1.0/directoryRoles/$roleId/members/$($User.Id)/`$ref"
                    $null = Invoke-RestMethod -Method DELETE -Uri $removeUri -Headers $script:GraphHeaders -ErrorAction Stop

                    Write-StatusMessage -Message "Successfully removed from role: $roleName" -Type OK
                } catch {
                    Write-StatusMessage -Message "Failed to remove from role ${roleName}: $_" -Type ERROR
                    $script:failedSteps.Add("Directory role '$roleName'")
                }
            }
        } catch {
            Write-StatusMessage -Message "Failed to get directory roles" -Type ERROR
            throw
        }
    } catch {
        Write-StatusMessage -Message "Critical error in Remove-UserFromDirectoryRoles" -Type ERROR
        throw
    }
}

function Remove-UserFromEntraGroups {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [hashtable]
        $User,

        # Stay in groups that assign licenses, when those licenses must be kept
        [Parameter()]
        [switch]$KeepLicensedGroups
    )

    try {
        Write-StatusMessage -Message "Finding Azure groups" -Type INFO

        try {
            # Get group memberships for the user (paginated)
            $groupObjects = [System.Collections.Generic.List[object]]::new()
            $memberOfUri = "https://graph.microsoft.com/v1.0/users/$($User.Id)/memberOf"
            do {
                $response = Invoke-RestMethod -Method GET -Uri $memberOfUri -Headers $script:GraphHeaders -ErrorAction Stop
                $groupObjects.AddRange($response.value)
                $memberOfUri = $response.'@odata.nextLink'
            } while ($memberOfUri)

            # Filter out directory roles, dynamic groups, and on-prem synced groups (AD handles those)
            $filteredGroups = $groupObjects | Where-Object {
                $_.'@odata.type' -eq '#microsoft.graph.group' -and
                ($_.groupTypes -notcontains 'DynamicMembership') -and
                (-not $_.onPremisesSyncEnabled)
            }

            # Format groups for processing
            $All365Groups = $filteredGroups | ForEach-Object {
                [PSCustomObject]@{
                    Id              = $_.id
                    DisplayName     = $_.displayName
                    Mail            = $_.mail
                    groupType       = if ($_.groupTypes -contains 'Unified') {
                        'Unified'
                    } elseif ($_.mailEnabled -and $_.securityEnabled) {
                        'Mail-Enabled Security'
                    } elseif ($_.securityEnabled) {
                        'Security'
                    } else {
                        'Distribution'
                    }
                    securityEnabled = $_.securityEnabled
                }
            }

            Write-StatusMessage -Message "Found $($All365Groups.Count) groups to process" -Type INFO

            foreach ($group in $All365Groups) {
                Write-StatusMessage -Message "Processing group: $($group.DisplayName)" -Type INFO

                try {
                    if ($KeepLicensedGroups) {
                        $groupLicenses = Invoke-RestMethod -Method GET -Uri "https://graph.microsoft.com/v1.0/groups/$($group.Id)?`$select=assignedLicenses" -Headers $script:GraphHeaders -ErrorAction Stop
                        if (@($groupLicenses.assignedLicenses).Count -gt 0) {
                            Write-StatusMessage -Message "Keeping membership of '$($group.DisplayName)': it assigns licenses and those are being kept" -Type WARN
                            continue
                        }
                    }

                    if ($group.groupType -in @('Security', 'Unified')) {
                        $uri = "https://graph.microsoft.com/v1.0/groups/$($group.Id)/members/$($User.Id)/`$ref"
                        $null = Invoke-RestMethod -Method DELETE -Uri $uri -Headers $script:GraphHeaders -ErrorAction Stop
                        Write-StatusMessage -Message "Removed from Security/Unified Group: $($group.DisplayName)" -Type OK
                    } else {
                        # Distribution and mail-enabled security groups are managed through Exchange Online
                        Remove-DistributionGroupMember -Identity $group.Id -Member $User.Id -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop
                        Write-StatusMessage -Message "Removed from $($group.groupType) Group: $($group.DisplayName)" -Type OK
                    }
                } catch {
                    Write-StatusMessage -Message "Failed to remove from group $($group.DisplayName): $_" -Type ERROR
                    $script:failedSteps.Add("Entra group '$($group.DisplayName)'")
                }
            }
        } catch {
            Write-StatusMessage -Message "Failed to get user group memberships" -Type ERROR
            throw
        }
    } catch {
        Write-StatusMessage -Message "Critical error in Remove-UserFromGroups" -Type ERROR
        throw
    }
}

function Remove-UserGroupOwnership {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [hashtable]
        $User,

        [Parameter()]
        [switch]
        $UseFallbackOwner,

        [Parameter()]
        [string]
        $FallbackOwnerId
    )

    # Track groups where fallback was applied
    $FallbackOwnerGroups = @()

    try {
        Write-StatusMessage -Message "Finding owned groups" -Type INFO

        try {
            # Get owned groups
            $response = Invoke-RestMethod `
                -Method GET `
                -Uri "https://graph.microsoft.com/v1.0/users/$($User.Id)/ownedObjects/microsoft.graph.group" `
                -Headers $script:GraphHeaders `
                -ErrorAction Stop

            $ownedGroups = $response.value

            if (-not $ownedGroups) {
                Write-StatusMessage -Message "No owned groups found" -Type INFO
                return $null
            }

            # Format for processing
            $AllOwnedGroups = $ownedGroups | ForEach-Object {
                [PSCustomObject]@{
                    Id          = $_.id
                    DisplayName = $_.displayName
                }
            }

            Write-StatusMessage -Message "Found $($AllOwnedGroups.Count) owned groups to process" -Type INFO

            foreach ($group in $AllOwnedGroups) {

                Write-StatusMessage -Message "Processing ownership for: $($group.DisplayName)" -Type INFO

                try {
                    # Get current owners
                    $ownersResponse = Invoke-RestMethod `
                        -Method GET `
                        -Uri "https://graph.microsoft.com/v1.0/groups/$($group.Id)/owners?`$select=id" `
                        -Headers $script:GraphHeaders `
                        -ErrorAction Stop

                    $ownerCount = $ownersResponse.value.Count
                    $fallbackAdded = $false

                    if ($ownerCount -le 1) {

                        if ($UseFallbackOwner) {

                            if (-not $FallbackOwnerId) {
                                Write-StatusMessage -Message "Fallback owner switch used but no FallbackOwnerId provided" -Type ERROR
                                $script:failedSteps.Add("Ownership of '$($group.DisplayName)'")
                                continue
                            }

                            Write-StatusMessage -Message "User is sole owner. Adding fallback owner..." -Type INFO

                            $body = @{
                                "@odata.id" = "https://graph.microsoft.com/v1.0/directoryObjects/$FallbackOwnerId"
                            } | ConvertTo-Json

                            $null = Invoke-RestMethod `
                                -Method POST `
                                -Uri "https://graph.microsoft.com/v1.0/groups/$($group.Id)/owners/`$ref" `
                                -Headers $script:GraphHeaders `
                                -Body $body `
                                -ContentType "application/json" `
                                -ErrorAction Stop

                            Write-StatusMessage -Message "Fallback owner added to $($group.DisplayName)" -Type OK

                            # Track group for final export
                            $FallbackOwnerGroups += $group
                            $fallbackAdded = $true
                        } else {
                            Write-StatusMessage -Message "Skipping $($group.DisplayName) - user is only owner" -Type ERROR
                            $script:failedSteps.Add("Ownership of '$($group.DisplayName)'")
                            continue
                        }
                    }

                    # Remove ownership
                    $removeUri = "https://graph.microsoft.com/v1.0/groups/$($group.Id)/owners/$($User.Id)/`$ref"

                    # A new owner can take a moment to register, and Microsoft refuses to remove the last owner until then
                    $maxAttempts = if ($fallbackAdded) { 6 } else { 1 }
                    for ($attempt = 1; $true; $attempt++) {
                        try {
                            $null = Invoke-GraphWithRetry -Method DELETE -Uri $removeUri
                            break
                        } catch {
                            # On a later attempt, 404 means an earlier one worked after all
                            if ($attempt -gt 1 -and [int]$_.Exception.Response.StatusCode -eq 404) { break }
                            if ($attempt -ge $maxAttempts) { throw }
                            Write-StatusMessage -Message "Waiting for the new owner of $($group.DisplayName) to register..." -Type INFO
                            Start-Sleep -Seconds 10
                        }
                    }

                    Write-StatusMessage -Message "Removed ownership from: $($group.DisplayName)" -Type OK
                } catch {
                    $reason = try { ($_.ErrorDetails.Message | ConvertFrom-Json -ErrorAction Stop).error.message } catch { $null }
                    if (-not $reason) { $reason = $_.Exception.Message }
                    Write-StatusMessage -Message "Failed to remove ownership of $($group.DisplayName): $reason" -Type ERROR
                    $script:failedSteps.Add("Ownership of '$($group.DisplayName)'")
                }
            }

            # Return results for final export / summary
            return [PSCustomObject]@{
                OwnedGroups         = $AllOwnedGroups
                FallbackOwnerGroups = $FallbackOwnerGroups
            }
        } catch {
            Write-StatusMessage -Message "Failed to retrieve owned groups" -Type ERROR
            throw
        }
    } catch {
        Write-StatusMessage -Message "Critical error in Remove-UserGroupOwnership" -Type ERROR
        throw
    }
}

function Get-LicenseRemovalBlocker {
    <#
        .SYNOPSIS
            Returns the reasons a mailbox still needs its license. No output means removal is safe.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$UserId,

        [Parameter()]
        [int]$MaxAttempts = 6,

        [Parameter()]
        [int]$RetryDelaySeconds = 10
    )

    try {
        # The conversion can take a moment to show up
        for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
            $mailbox = Get-Mailbox -Identity $UserId -ErrorAction Stop
            if ("$($mailbox.RecipientTypeDetails)" -eq 'SharedMailbox') { break }
            if ($attempt -lt $MaxAttempts) { Start-Sleep -Seconds $RetryDelaySeconds }
        }

        if ("$($mailbox.RecipientTypeDetails)" -ne 'SharedMailbox') {
            "mailbox is not a shared mailbox (currently $($mailbox.RecipientTypeDetails))"
        }
        if ($mailbox.LitigationHoldEnabled) { "mailbox is on Litigation Hold" }

        # '-' marks an exclusion from a policy; 'skp' and 'grp' are not mailbox holds
        if (@($mailbox.InPlaceHolds | Where-Object { $_ -and $_ -notmatch '^(-|skp|grp)' }).Count -gt 0) {
            "mailbox has an In-Place Hold or retention policy"
        }
        if ("$($mailbox.ArchiveStatus)" -eq 'Active') { "mailbox has an online archive" }

        # No statistics means the mailbox has never been used
        $statistics = Get-MailboxStatistics -Identity $UserId -ErrorAction Stop
        if ($statistics) {
            if ("$($statistics.TotalItemSize)" -match '\(([\d,.\s]+) bytes\)') {
                $sizeBytes = [long]($Matches[1] -replace '\D')
                if ($sizeBytes -ge 50GB) { "mailbox is $([math]::Round($sizeBytes / 1GB, 1)) GB (unlicensed limit is 50 GB)" }
            } else {
                "mailbox size could not be determined"
            }
        }
    } catch {
        "mailbox state could not be verified: $($_.Exception.Message)"
    }
}

function Invoke-TerminationStep {
    <#
        .SYNOPSIS
            Runs one step, recording a failure instead of letting it stop the remaining steps.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$StepLabel,

        [Parameter(Mandatory)]
        [scriptblock]$StepAction
    )

    try {
        & $StepAction
    } catch {
        Write-StatusMessage -Message "$StepLabel failed, continuing with remaining steps: $($_.Exception.Message)" -Type ERROR
        $script:failedSteps.Add($StepLabel)
    }
}

function Remove-UserInboxRules {
    <#
        .SYNOPSIS
            Removes inbox rules, which would otherwise keep running on the shared mailbox.
        .NOTES
            Built-in hidden rules are left alone. Hidden rules that forward or redirect mail are removed.
    #>
    param (
        [Parameter(Mandatory)][string]$MailboxId
    )

    $visibleRules = @(Get-InboxRule -Mailbox $MailboxId -ErrorAction Stop)
    $visibleIds = @($visibleRules | ForEach-Object { "$($_.Identity)" })
    $hiddenForwarding = @(Get-InboxRule -Mailbox $MailboxId -IncludeHidden -ErrorAction Stop | Where-Object {
            "$($_.Identity)" -notin $visibleIds -and ($_.ForwardTo -or $_.RedirectTo -or $_.ForwardAsAttachmentTo)
        })
    $rules = $visibleRules + $hiddenForwarding

    if ($rules.Count -eq 0) {
        Write-StatusMessage -Message "No inbox rules to remove" -Type INFO
        return
    }

    foreach ($rule in $rules) {
        try {
            # RuleIdentity is the rule number alone. Identity includes the mailbox, which Exchange rejects together with -Mailbox.
            Remove-InboxRule -Identity "$($rule.RuleIdentity)" -Mailbox $MailboxId -Force -Confirm:$false -ErrorAction Stop
            Write-StatusMessage -Message "Removed inbox rule: $($rule.Name)" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to remove inbox rule '$($rule.Name)': $_" -Type ERROR
            $script:failedSteps.Add("Inbox rule '$($rule.Name)'")
        }
    }
}

function Get-UserEligibleRoles {
    # Roles the user can activate through PIM. Eligibility that comes from a group ends with the membership.
    param ([Parameter(Mandatory)][string]$UserId)

    try {
        $uri = "https://graph.microsoft.com/v1.0/roleManagement/directory/roleEligibilityScheduleInstances?`$filter=principalId eq '$UserId'"
        $roles = @(Get-GraphItems -Uri $uri | Where-Object { $_.principalId -eq $UserId -and $_.memberType -ne 'Group' })
    } catch {
        if ("$($_.ErrorDetails.Message)" -match 'PremiumLicenseRequired') {
            Write-StatusMessage -Message "Eligible roles are not in use here (no Entra ID P2 license)" -Type INFO
            return
        }
        throw
    }

    foreach ($role in $roles) {
        # The name is only for display, so the ID is shown if it cannot be read
        $name = $role.roleDefinitionId
        try {
            $definition = Invoke-RestMethod -Method GET -Uri "https://graph.microsoft.com/v1.0/roleManagement/directory/roleDefinitions/$($role.roleDefinitionId)?`$select=displayName" -Headers $script:GraphHeaders -ErrorAction Stop
            if ($definition.displayName) { $name = $definition.displayName }
        } catch { Write-Verbose "Could not read the name of role $name" }
        $role | Add-Member -NotePropertyName RoleName -NotePropertyValue $name -Force -PassThru
    }
}

function Remove-UserEligibleRoles {
    param ([Parameter(Mandatory)][string]$UserId)

    $eligibleRoles = @(Get-UserEligibleRoles -UserId $UserId)
    if ($eligibleRoles.Count -eq 0) { Write-StatusMessage -Message "No eligible admin roles to remove" -Type INFO }

    foreach ($role in $eligibleRoles) {
        try {
            $null = Invoke-GraphWithRetry -Method POST -Uri 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleEligibilityScheduleRequests' -Body @{
                action           = 'adminRemove'
                principalId      = $UserId
                roleDefinitionId = $role.roleDefinitionId
                directoryScopeId = $role.directoryScopeId
                justification    = 'User termination'
            }
            Write-StatusMessage -Message "Removed eligible admin role: $($role.RoleName)" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to remove eligible admin role $($role.RoleName): $_" -Type ERROR
            $script:failedSteps.Add("Eligible role $($role.RoleName)")
        }
    }
}

function Get-UserAppAccess {
    # Direct app assignments and the user's own app consents. Access through a group ends with the membership.
    param ([Parameter(Mandatory)][string]$UserId)

    Get-GraphItems -Uri "https://graph.microsoft.com/v1.0/users/$UserId/appRoleAssignments" |
    Where-Object { $_.principalType -eq 'User' -and $_.principalId -eq $UserId } |
    ForEach-Object { [PSCustomObject]@{ Kind = 'App assignment'; Name = $_.resourceDisplayName; Detail = $_.appRoleId; Path = "users/$UserId/appRoleAssignments/$($_.id)" } }

    Get-GraphItems -Uri "https://graph.microsoft.com/v1.0/oauth2PermissionGrants?`$filter=principalId eq '$UserId'" |
    Where-Object { $_.principalId -eq $UserId } |
    ForEach-Object { [PSCustomObject]@{ Kind = 'App consent'; Name = $_.clientId; Detail = "$($_.scope)".Trim(); Path = "oauth2PermissionGrants/$($_.id)" } }
}

function Remove-UserAppAccess {
    param (
        [Parameter(Mandatory)][string]$UserId
    )

    $appAccess = @(Get-UserAppAccess -UserId $UserId)
    if ($appAccess.Count -eq 0) {
        Write-StatusMessage -Message "No direct app access to remove" -Type INFO
        return
    }

    foreach ($access in $appAccess) {
        try {
            $null = Invoke-GraphWithRetry -Method DELETE -Uri "https://graph.microsoft.com/v1.0/$($access.Path)"
            Write-StatusMessage -Message "Removed $($access.Kind.ToLower()): $($access.Name)" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to remove $($access.Kind.ToLower()) $($access.Name): $_" -Type ERROR
            $script:failedSteps.Add("$($access.Kind) '$($access.Name)'")
        }
    }
}

function Get-UserManagedDevices {
    # The user is checked again here, so a filter that is ignored can never select someone else's device
    param ([Parameter(Mandatory)][string]$UserId)

    Get-GraphItems -Uri "https://graph.microsoft.com/v1.0/deviceManagement/managedDevices?`$filter=userId eq '$UserId'" |
    Where-Object { $_.id -and $_.userId -eq $UserId }
}

function Get-DeviceCleanupAction {
    # Only devices Intune marks as company-owned are ever wiped
    param ($Device, [string]$DeviceAction)

    if ($DeviceAction -eq 'Wipe' -and $Device.managedDeviceOwnerType -eq 'company') { return 'wipe' }
    return 'retire'
}

function Invoke-DeviceCleanup {
    param (
        [Parameter(Mandatory)][array]$Devices,
        [Parameter(Mandatory)][ValidateSet('Retire', 'Wipe')][string]$DeviceAction
    )

    foreach ($device in $Devices) {
        $action = Get-DeviceCleanupAction -Device $device -DeviceAction $DeviceAction
        try {
            $request = @{ Method = 'POST'; Uri = "https://graph.microsoft.com/v1.0/deviceManagement/managedDevices/$($device.id)/$action" }
            if ($action -eq 'wipe') { $request.Body = @{ keepEnrollmentData = $false; keepUserData = $false } }
            $null = Invoke-GraphWithRetry @request
            Write-StatusMessage -Message "Sent $action to $($device.deviceName). It runs when the device next checks in." -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to $action $($device.deviceName): $_" -Type ERROR
            $script:failedSteps.Add("Device $action '$($device.deviceName)'")
        }
    }
}

function Format-PlanColumns {
    # Lists names in two columns, read top to bottom. Long names and warnings get a line of their own.
    param ([string[]]$Items, [int]$Width = 40)

    $short = @($Items | Where-Object { $_ -and $_.Length -lt $Width -and $_ -notlike '!*' })
    $rows = [Math]::Ceiling($short.Count / 2)
    for ($i = 0; $i -lt $rows; $i++) {
        $right = if ($i + $rows -lt $short.Count) { $short[$i + $rows] }
        "$($short[$i].PadRight($Width))$right".TrimEnd()
    }
    $Items | Where-Object { $_ -and ($_.Length -ge $Width -or $_ -like '!*') }
}

function Show-Plan {
    # Prints the preview in sections and adds it to the run log. Lines that start with ! are shown in yellow.
    param ([string]$Title, [System.Collections.IDictionary]$Sections)

    Write-Host "`n$Title`n$('=' * 78)" -ForegroundColor Cyan
    $logText = @($Title)
    foreach ($name in $Sections.Keys) {
        Write-Host "`n$name" -ForegroundColor Cyan
        $logText += '', $name
        foreach ($line in $Sections[$name]) {
            Write-Host "  $line" -ForegroundColor $(if ("$line" -like '!*') { 'Yellow' } else { 'White' })
            $logText += "  $line"
        }
    }
    $script:RunLog.Add("[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [SUMMARY] $($logText -join "`r`n")")
}

function Show-TerminationPlan {
    # Reads the current state and lists what the run will do, for Preview and live runs. Makes no changes.
    param (
        [Parameter(Mandatory)][hashtable]$UserInfo,
        [Parameter(Mandatory)]$Request,
        [array]$Devices,
        [array]$ReadinessProblems
    )

    # A failed read is listed as such, so it is never mistaken for "nothing to do"
    $read = {
        param ([scriptblock]$Action)
        try { $items = @(& $Action | Where-Object { $_ } | Sort-Object); if ($items) { $items } else { 'none' } } catch { "! COULD NOT BE READ: $($_.Exception.Message)" }
    }
    $userId = $UserInfo.selectMgUser.Id
    $memberOf = @(); $memberError = $null
    try { $memberOf = @(Get-GraphItems -Uri "https://graph.microsoft.com/v1.0/users/$userId/memberOf") } catch { $memberError = $_ }
    $listMembers = { param ($Type) if ($memberError) { throw $memberError }; $memberOf | Where-Object { $_.'@odata.type' -eq $Type -and $_.groupTypes -notcontains 'DynamicMembership' } | ForEach-Object displayName }

    # The conversion to a shared mailbox has not happened yet, so that reason does not apply here
    $blockers = @(Get-LicenseRemovalBlocker -UserId $userId -MaxAttempts 1 | Where-Object { $_ -notlike 'mailbox is not a shared mailbox*' })

    $valueOrNobody = { param ($Value) if ($Value) { $Value } else { 'nobody' } }
    $sections = [ordered]@{
        'PERSON'                       = @(
            "Name          $($UserInfo.selectMgUser.DisplayName)"
            "Email         $($UserInfo.selectMgUser.UserPrincipalName)"
        )
        'ACCOUNT'                      = @(
            'Entra         Disable, sign out everywhere, remove sign-in methods'
            if ($UserInfo.selectUserFromAD) {
                'AD            Disable, reset password, clear details, remove from all groups'
                "Move to       $($UserInfo.selectDestinationOU)"
            } else { 'AD            No account' }
            "Synced by AD  $(if ($UserInfo.OnPremisesSyncEnabled -eq $true) { 'Yes' } else { 'No' })"
            if ($UserInfo.AccountNotLinked) { '! The AD account is not linked to the Entra user. Both will be disabled.' }
            'ConnectWise   Disable the member, if there is one'
            "Notify        $(if ($script:TestMode) { 'Skipped, as chosen on the form' } else { 'Emails and 8x8 ticket' })"
        )
        'MAILBOX AND ONEDRIVE'         = @(
            "Mailbox       Convert '$($UserInfo.selectMailbox.DisplayName)' to shared"
            "Forward to    $(& $valueOrNobody $Request.InputUserFWD)"
            "Full access   $(& $valueOrNobody $Request.InputUserFullControl)"
            "Meetings      $(if ($Request.CancelMeetings) { 'Cancel the ones they organized' } else { 'Leave as they are' })"
            "OneDrive      Access for $(& $valueOrNobody $Request.InputUserOneDriveAccess)$(if ($Request.SetOneDriveReadOnly) { ', set to read-only' })"
            if ($Request.SetOOO) {
                'Auto-reply    To people outside the company:'
                $Request.OutOfOfficeMessage -split '\r?\n' | ForEach-Object { "              $_" }
            } else { 'Auto-reply    None' }
        )
        'INBOX RULES TO REMOVE'        = @(Format-PlanColumns @(& $read { Get-InboxRule -Mailbox $userId -ErrorAction Stop | ForEach-Object Name }))
        'INTUNE DEVICES'               = @(
            if ($Request.DeviceAction -eq 'None') { 'Leave as they are' } elseif ($Devices) {
                foreach ($device in $Devices) {
                    if ((Get-DeviceCleanupAction -Device $device -DeviceAction $Request.DeviceAction) -eq 'wipe') { "! WIPE $($device.deviceName)" } else { "Retire $($device.deviceName)" }
                }
            } else { 'none found' }
        )
        'LICENSES'                     = @(
            if ($Request.KeepMainLicense) {
                try {
                    $licensePlan = Get-LicensePlan -UserId $userId -MailboxNeedsLicense:($blockers.Count -gt 0)
                    if (-not $licensePlan.MainFound) { '! No main license was recognized, so ALL of these will be kept:' }
                    "Keep          $(if ($licensePlan.Keep) { $licensePlan.Keep.Name -join ', ' } else { 'none' })"
                    "Remove        $(if ($licensePlan.Remove) { $licensePlan.Remove.Name -join ', ' } else { 'none' })"
                    if ($licensePlan.MainFound -and ($licensePlan.Keep | Where-Object { -not $_.IsMain })) { '! An extra license is kept to protect the mailbox, because:'; $blockers | ForEach-Object { "!   $_" } }
                } catch { "! COULD NOT BE READ: $($_.Exception.Message)" }
            } elseif ($blockers) { '! KEPT, because:'; $blockers | ForEach-Object { "!   $_" } } else {
                Format-PlanColumns @(& $read { (Invoke-GraphWithRetry -Uri "https://graph.microsoft.com/v1.0/users/$userId/licenseDetails").value.skuPartNumber })
            }
        )
        'ADMIN ROLES TO REMOVE'        = @(Format-PlanColumns @(& $read { & $listMembers '#microsoft.graph.directoryRole' }))
        'ELIGIBLE (PIM) ROLES TO REMOVE' = @(Format-PlanColumns @(& $read { Get-UserEligibleRoles -UserId $userId | ForEach-Object RoleName }))
        'APP ACCESS TO REMOVE'         = @(Format-PlanColumns @(& $read { Get-UserAppAccess -UserId $userId | ForEach-Object { "$($_.Kind): $($_.Name)" } }))
        'GROUPS TO REMOVE THEM FROM'   = @(Format-PlanColumns @(& $read { & $listMembers '#microsoft.graph.group' }))
        'PROBLEMS'                     = @(if ($ReadinessProblems) { $ReadinessProblems | ForEach-Object { "! $_" } } else { 'none' })
    }
    Show-Plan -Title $(if ($script:PreviewMode) { 'PREVIEW: nothing has been changed' } else { 'REVIEW: this will be done for REAL' }) -Sections $sections
}

function Get-MainLicenseName {
    # Returns the name of a main license, or nothing for an extra one. Same list as "Main license" on the new user form.
    param ([string]$SkuPartNumber)

    # Spaces and underscores are ignored, because Microsoft uses them inconsistently in these names
    switch ($SkuPartNumber -replace '[\s_]') {
        'EXCHANGESTANDARD' { 'Exchange Online (Plan 1)' }
        'O365BUSINESSESSENTIALS' { 'Microsoft 365 Business Basic' }
        'SPB' { 'Microsoft 365 Business Premium' }
        'SPEE3' { 'Microsoft 365 E3' }
        'SPEE5' { 'Microsoft 365 E5' }
        'Microsoft365BusinessPremium(noTeams)' { 'Microsoft 365 Business Premium (No Teams)' }
        'Microsoft365E3(noTeams)' { 'Microsoft 365 E3 (No Teams)' }
        'Microsoft365E5(noTeams)' { 'Microsoft 365 E5 (No Teams)' }
    }
}

function Get-LicensePlan {
    # Splits the user's licenses into the ones to keep and to remove, for "Keep license"
    param (
        [Parameter(Mandatory)][string]$UserId,

        # The mailbox is on hold, too large or similar, so an extra license that covers this must stay
        [switch]$MailboxNeedsLicense
    )

    $licenses = @((Invoke-GraphWithRetry -Uri "https://graph.microsoft.com/v1.0/users/$UserId/licenseDetails").value | Where-Object { $_ } | ForEach-Object {
            $mainName = Get-MainLicenseName -SkuPartNumber $_.skuPartNumber
            $planNames = @($_.servicePlans.servicePlanName)
            [PSCustomObject]@{
                SkuId  = $_.skuId
                Name   = if ($mainName) { $mainName } else { $_.skuPartNumber }
                IsMain = [bool]$mainName
                # Exchange Plan 2 (in E3 and E5) covers holds, archives and large mailboxes. Plan 1 needs the archive add-on for that.
                HasPlan2   = $planNames -contains 'EXCHANGE_S_ENTERPRISE'
                HasArchive = @($planNames -like 'EXCHANGE_S_ARCHIVE*').Count -gt 0
            }
        })

    # Without a main license to keep, nothing is removed: an unknown license could be the one they need
    $mainFound = $licenses.Count -eq 0 -or @($licenses | Where-Object IsMain).Count -gt 0
    $extraNeeded = $MailboxNeedsLicense -and -not ($licenses | Where-Object { $_.IsMain -and $_.HasPlan2 })
    $keep = @($licenses | Where-Object { -not $mainFound -or $_.IsMain -or ($extraNeeded -and ($_.HasPlan2 -or $_.HasArchive)) })

    return [PSCustomObject]@{
        MainFound = $mainFound
        Keep      = $keep
        Remove    = @($licenses | Where-Object { $_.SkuId -notin $keep.SkuId })
    }
}

function Set-DirectLicense {
    # Assigns licenses that come from a group to the user directly, so they survive leaving the group. Returns $false if any failed.
    param (
        [Parameter(Mandatory)][string]$UserId,
        [array]$Licenses
    )

    $allDirect = $true
    $states = (Invoke-GraphWithRetry -Uri "https://graph.microsoft.com/v1.0/users/$($UserId)?`$select=licenseAssignmentStates").licenseAssignmentStates
    foreach ($license in $Licenses) {
        $assignments = @($states | Where-Object { $_.skuId -eq $license.SkuId })
        if ($assignments | Where-Object { -not $_.assignedByGroup }) { continue }

        try {
            $null = Invoke-GraphWithRetry -Method POST -Uri "https://graph.microsoft.com/v1.0/users/$UserId/assignLicense" -Body @{
                addLicenses    = @(@{ skuId = $license.SkuId; disabledPlans = @($assignments | Select-Object -First 1 | ForEach-Object disabledPlans) })
                removeLicenses = @()
            }
            Write-StatusMessage -Message "$($license.Name) came from a group and is now assigned directly" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to assign $($license.Name) directly, so groups that assign licenses are kept: $_" -Type ERROR
            $script:failedSteps.Add("Keeping license '$($license.Name)'")
            $allDirect = $false
        }
    }
    return $allDirect
}

function Remove-UserLicenses {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [hashtable]
        $User,

        # Licenses to leave in place
        [Parameter()]
        [array]$Keep,

        # Total attempts per license. With the waits between them, this is about two minutes.
        [Parameter()]
        [int]$MaxRetries = 8,

        [Parameter()]
        [int]$RetryDelaySeconds = 20
    )

    try {
        Write-StatusMessage -Message "Starting license removal process" -Type INFO

        try {
            # Get current license assignments from Graph
            $uri = "https://graph.microsoft.com/v1.0/users/$($User.Id)/licenseDetails"
            $response = Invoke-RestMethod -Method GET -Uri $uri -Headers $script:GraphHeaders -ErrorAction Stop
            $licenseDetails = $response.value | Select-Object skuPartNumber, skuId, id

            if ($Keep) {
                Write-StatusMessage -Message "Keeping: $($Keep.Name -join ', ')" -Type INFO
                $licenseDetails = @($licenseDetails | Where-Object { $_.skuId -notin $Keep.SkuId })
            }

            # A license that comes from a group cannot be removed from the user. It goes away after they leave the group.
            $statesUri = "https://graph.microsoft.com/v1.0/users/$($User.Id)?`$select=licenseAssignmentStates"
            $groupLicenses = @()
            try {
                $states = @((Invoke-GraphWithRetry -Uri $statesUri).licenseAssignmentStates)
                $groupLicenses = @($licenseDetails | Where-Object { $_ -and $_.skuId -in @($states | Where-Object assignedByGroup).skuId })
                $directSkuIds = @($states | Where-Object { -not $_.assignedByGroup }).skuId
                $licenseDetails = @($licenseDetails | Where-Object { $_ -and ($_.skuId -in $directSkuIds -or $_.skuId -notin $groupLicenses.skuId) })
            } catch {
                Write-StatusMessage -Message "Could not check which licenses come from groups: $($_.Exception.Message)" -Type WARN
            }
            $failureReasons = @{}
            $getReason = { param ($Failure) try { ($Failure.ErrorDetails.Message | ConvertFrom-Json -ErrorAction Stop).error.message } catch { $Failure.Exception.Message } }

            $failedLicenses = [System.Collections.ArrayList]::new()

            # Step 1: Remove Ancillary Licenses
            foreach ($license in ($licenseDetails | Where-Object { $_ -and -not (Get-MainLicenseName $_.skuPartNumber) })) {
                try {
                    $licenseBody = @{
                        addLicenses    = @()
                        removeLicenses = @($license.skuId)
                    } | ConvertTo-Json -Depth 3

                    $null = Invoke-RestMethod -Method POST -Uri "https://graph.microsoft.com/v1.0/users/$($User.Id)/assignLicense" -Headers $script:GraphHeaders -Body $licenseBody -ContentType "application/json" -ErrorAction Stop
                    Write-StatusMessage -Message "Removed Ancillary License: $($license.skuPartNumber)" -Type OK
                } catch {
                    $failureReasons[$license.skuPartNumber] = & $getReason $_
                    Write-StatusMessage -Message "Failed to remove Ancillary License $($license.skuPartNumber) - will retry later: $($failureReasons[$license.skuPartNumber])" -Type WARN
                    $null = $failedLicenses.Add($license)
                }
            }

            # Step 2: Remove Primary Licenses
            foreach ($license in ($licenseDetails | Where-Object { $_ -and (Get-MainLicenseName $_.skuPartNumber) })) {
                try {
                    $licenseBody = @{
                        addLicenses    = @()
                        removeLicenses = @($license.skuId)
                    } | ConvertTo-Json -Depth 3

                    $null = Invoke-RestMethod -Method POST -Uri "https://graph.microsoft.com/v1.0/users/$($User.Id)/assignLicense" -Headers $script:GraphHeaders -Body $licenseBody -ContentType "application/json" -ErrorAction Stop
                    Write-StatusMessage -Message "Removed Primary License: $($license.skuPartNumber)" -Type OK
                } catch {
                    $failureReasons[$license.skuPartNumber] = & $getReason $_
                    Write-StatusMessage -Message "Failed to remove Primary License $($license.skuPartNumber) - will retry later: $($failureReasons[$license.skuPartNumber])" -Type WARN
                    $null = $failedLicenses.Add($license)
                }
            }

            # Step 3: Retry logic
            if ($failedLicenses.Count -gt 0) {
                Write-StatusMessage -Message "Waiting 10 seconds before retrying failed removals..." -Type INFO
                Start-Sleep -Seconds 10

                $remainingRetries = $MaxRetries - 1
                $stillFailed = [System.Collections.ArrayList]::new()

                while ($failedLicenses.Count -gt 0 -and $remainingRetries -gt 0) {
                    Write-StatusMessage -Message "Retrying failed removals (attempt $($MaxRetries - $remainingRetries + 1) of $MaxRetries)" -Type INFO

                    foreach ($license in $failedLicenses) {
                        try {
                            $licenseBody = @{
                                addLicenses    = @()
                                removeLicenses = @($license.skuId)
                            } | ConvertTo-Json -Depth 3

                            $null = Invoke-RestMethod -Method POST -Uri "https://graph.microsoft.com/v1.0/users/$($User.Id)/assignLicense" -Headers $script:GraphHeaders -Body $licenseBody -ContentType "application/json" -ErrorAction Stop
                            Write-StatusMessage -Message "Successfully removed license on retry: $($license.skuPartNumber)" -Type OK
                            Start-Sleep -Seconds 2
                        } catch {
                            $null = $stillFailed.Add($license)
                            $failureReasons[$license.skuPartNumber] = & $getReason $_
                            Write-StatusMessage -Message "Failed to remove license $($license.skuPartNumber) on retry: $($failureReasons[$license.skuPartNumber])" -Type WARN
                        }
                    }

                    $failedLicenses.Clear()
                    if ($stillFailed.Count -gt 0) {
                        $null = $failedLicenses.AddRange($stillFailed)
                        $stillFailed.Clear()
                        $remainingRetries--

                        if ($remainingRetries -gt 0) {
                            Write-StatusMessage -Message "Waiting $RetryDelaySeconds seconds before next retry..." -Type INFO
                            Start-Sleep -Seconds $RetryDelaySeconds
                        }
                    } else {
                        break
                    }
                }

                # Final failure report
                if ($failedLicenses.Count -gt 0) {
                    Write-StatusMessage -Message "The following licenses could not be removed after $MaxRetries attempts:" -Type ERROR
                    foreach ($license in $failedLicenses) {
                        Write-StatusMessage -Message "- $($license.skuPartNumber): $($failureReasons[$license.skuPartNumber])" -Type ERROR
                        $script:failedSteps.Add("License '$($license.skuPartNumber)'")
                    }
                }
            }

            # Step 4: Licenses from groups. Entra takes a moment to remove them after the user leaves the group.
            if ($groupLicenses) {
                Write-StatusMessage -Message "Waiting for licenses that came from groups to be removed: $($groupLicenses.skuPartNumber -join ', ')" -Type INFO
                for ($attempt = 1; $attempt -le 12; $attempt++) {
                    $remaining = @((Invoke-GraphWithRetry -Uri $statesUri).licenseAssignmentStates | Where-Object { $_.assignedByGroup -and $_.skuId -in $groupLicenses.skuId })
                    if (-not $remaining -or $attempt -eq 12) { break }
                    Start-Sleep -Seconds 10
                }

                foreach ($license in $groupLicenses) {
                    $sources = @($remaining | Where-Object { $_.skuId -eq $license.skuId })
                    if (-not $sources) {
                        Write-StatusMessage -Message "Removed license that came from a group: $($license.skuPartNumber)" -Type OK
                        continue
                    }

                    foreach ($source in $sources) {
                        try {
                            $group = Invoke-GraphWithRetry -Uri "https://graph.microsoft.com/v1.0/groups/$($source.assignedByGroup)?`$select=displayName,groupTypes,onPremisesSyncEnabled"
                            $groupName = $group.displayName
                            $reason = if ($group.groupTypes -contains 'DynamicMembership') { 'its members are set by a rule, so change the rule or exclude this user' }
                            elseif ($group.onPremisesSyncEnabled) { 'it is managed in AD, so the license goes away after the next sync if they were removed there' }
                            else { 'check that they are no longer a member; Entra can take longer to catch up' }
                        } catch {
                            $groupName = $source.assignedByGroup
                            $reason = 'the group could not be read'
                        }
                        Write-StatusMessage -Message "$($license.skuPartNumber) still comes from the group '$groupName': $reason" -Type ERROR
                    }
                    $script:failedSteps.Add("License '$($license.skuPartNumber)'")
                }
            }

        } catch {
            Write-StatusMessage -Message "Failed to get user licenses" -Type ERROR
            throw
        }
    } catch {
        Write-StatusMessage -Message "Critical error in Remove-UserLicenses" -Type ERROR
        throw
    }
}

function Set-TerminatedOneDrive {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$TermUser,

        [Parameter()]
        [switch]$SetReadOnly,

        [Parameter()]
        [string]$OneDriveUser
    )

    # Skip if no actions are requested
    if (-not $SetReadOnly -and -not $OneDriveUser) {
        Write-StatusMessage -Message "No OneDrive actions requested. Skipping OneDrive configuration." -Type INFO
        return
    }

    try {
        # Ensure SharePoint connection
        Write-StatusMessage -Message "Connecting to SharePoint Online..." -Type INFO
        Connect-ServiceEndpoints -SharePoint

        # Get OneDrive URL
        Write-StatusMessage -Message "Getting OneDrive URL for $TermUser" -Type INFO
        $onedriveProps = Get-PnPUserProfileProperty -Account $TermUser -Properties PersonalUrl -ErrorAction Stop

        if (-not $onedriveProps.PersonalUrl) {
            Write-StatusMessage -Message "No OneDrive URL found for $TermUser. Skipping OneDrive configuration." -Type WARN
            return
        }

        $UserOneDriveURL = $onedriveProps.PersonalUrl
        Write-StatusMessage -Message "Successfully retrieved OneDrive URL" -Type OK

        # Handle OneDrive access grant if specified
        if ($OneDriveUser) {
            try {
                Write-StatusMessage -Message "Granting OneDrive access to $OneDriveUser" -Type INFO
                Set-PnPTenantSite -Url $UserOneDriveURL -Owners $OneDriveUser -ErrorAction Stop
                Write-StatusMessage -Message "Successfully granted OneDrive access" -Type OK
                Write-StatusMessage -Message "OneDrive URL: $UserOneDriveURL" -Type INFO
                $script:OneDriveUrl = $UserOneDriveURL  # Shown again in the final summary
            } catch {
                Write-StatusMessage -Message "Failed to grant OneDrive access: $_" -Type ERROR
                $script:failedSteps.Add('OneDrive access')
            }
        }

        # Handle read-only setting if specified
        if ($SetReadOnly) {
            try {
                Write-StatusMessage -Message "Setting OneDrive to read-only" -Type INFO
                Set-PnPTenantSite -Url $UserOneDriveURL -LockState ReadOnly -ErrorAction Stop
                Write-StatusMessage -Message "Successfully set OneDrive to read-only" -Type OK
                $script:OneDriveIsReadOnly = $true
            } catch {
                Write-StatusMessage -Message "Failed to set OneDrive to read-only: $_" -Type ERROR
                $script:failedSteps.Add('OneDrive read-only')
            }
        }

    } catch {
        Write-StatusMessage -Message "Error processing OneDrive configuration: $_" -Type ERROR
        $script:failedSteps.Add('OneDrive configuration')
    } finally {
        # Disconnect from SharePoint if we connected
        if (Get-PnPConnection -ErrorAction SilentlyContinue) {
            Write-StatusMessage -Message "Disconnecting from SharePoint Online..." -Type INFO
            Connect-ServiceEndpoints -SharePoint -Disconnect
        }
    }
}

function Get-ConnectWiseManageToken {
    param (
        [string]$CompanyId,
        [string]$PublicKey,
        [string]$PrivateKey,
        [string]$clientId
    )

    # Encode companyId+publicKey:privateKey in Base64
    $pair = "$CompanyId+$PublicKey`:$PrivateKey"
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($pair)
    $base64 = [Convert]::ToBase64String($bytes)

    # Create headers with Basic authentication
    $headers = @{
        "Authorization" = "Basic $base64"
        "Content-Type"  = "application/json"
        "ClientId"      = $clientId
    }

    return $headers
}

function Invoke-ConnectWiseManageAPI {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [string]$Method,

        [Parameter(Mandatory)]
        [string]$Endpoint,
        [string]$Conditions,
        [Parameter(Mandatory)]
        [hashtable]$Headers,

        [object]$Body,

        [string]$BaseUrl = (Get-ConfigValue 'ConnectWiseManage.BaseUrl' 'https://service.mycompass.cloud'),
        [string]$Version = "v4_6_release/apis/3.0",
        [string]$ContentType = 'application/json',

        [switch]$NoPagination,
        [int]$PageSize = 1000
    )

    try {
        $Endpoint = $Endpoint.Trim('/')
        if ($Conditions) {
            $encodedConditions = [Uri]::EscapeDataString($Conditions)
            $uri = "$BaseUrl/$Version/$Endpoint`?conditions=$encodedConditions"
        } else {
            $uri = "$BaseUrl/$Version/$Endpoint"
        }

        $bodyJson = $null
        if ($Body) {
            if ($Method -eq 'PATCH') { $Body = , $Body }
            $bodyJson = $Body | ConvertTo-Json -Depth 10 -Compress
        }

        if ($Method -eq 'GET' -and -not $NoPagination) {
            $allResults = @()
            $page = 1
            $hasMore = $true

            while ($hasMore) {
                $separator = if ($uri -match '\?') { '&' } else { '?' }
                $pageUri = "$uri${separator}page=$page&pageSize=$PageSize"
                Write-Verbose "Fetching page $($page): $pageUri"

                $response = Invoke-RestMethod -Method $Method -Uri $pageUri -Headers $Headers -ErrorAction Stop

                if ($response) { $allResults += $response }

                if ($response.Count -lt $PageSize) { $hasMore = $false } else { $page++ }
            }

            return @{
                Success = $true
                Content = $allResults
                JSON    = $allResults | ConvertTo-Json -Depth 10
            }
        } else {
            $response = Invoke-RestMethod -Method $Method -Uri $uri -Headers $Headers -ContentType $ContentType -Body $bodyJson -ErrorAction Stop
            return @{
                Success = $true
                Content = $response
                JSON    = if ($response) { $response | ConvertTo-Json -Depth 10 } else { $null }
            }
        }
    } catch {
        return @{
            Success = $false
            Error   = $_.Exception
        }
    }
}

function Disable-ConnectwisePSAMember {
    param (
        [Parameter(Mandatory)]
        [hashtable]$TermUser,
        [Parameter(Mandatory)]
        [hashtable]$headers
    )

    try {

        # 1. Get term member details
        $getTermMemberParameters = @{
            Method     = 'GET'
            Headers    = $Headers
            Endpoint   = "system/members"
            Conditions = "officeemail='$($TermUser.Mail)' AND inactiveFlag=false"
        }

        $getTermMember = Invoke-ConnectWiseManageAPI @getTermMemberParameters

        # A failed lookup is not the same as "not in PSA"
        if (-not $getTermMember.Success) {
            return @{
                Success = $false
                Reason  = 'LookupFailed'
                Error   = [System.Exception]::new("Member lookup failed, check PSA manually: $($getTermMember.Error.Message)")
            }
        }

        if ($getTermMember.Content.Count -gt 1) {
            return @{
                Success = $false
                Error   = [System.Exception]::new("API returned multiple active members. Please ensure the term user is valid.")
            }
        }

        if (-not $getTermMember.Content) {
            return @{
                Success = $false
                Reason  = 'NotFound'
                Error   = [System.Exception]::new("No active member found with email: $($TermUser.Mail)")
            }
        }

        # 2. Disable term member
        $termEndpoint = "system/members/$($getTermMember.content.id)/deactivate"
        $termResult = Invoke-ConnectWiseManageAPI -Method 'POST' -Headers $headers -Endpoint $termEndpoint

        # 3. Return result
        if ($termResult.Success) {
            return @{ Success = $true }
        } else {
            return @{
                Success = $false
                Error   = $termResult.Error
            }
        }

    } catch {
        return @{
            Success = $false
            Error   = $_.Exception
        }
    }
}

function Start-Finalize {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [hashtable]
        $User,

        [Parameter()]
        [string]$GrantUserFullControl,

        [Parameter()]
        [string]$SetUserMailFWD,

        [Parameter()]
        [string]$GrantUserOneDriveAccess,

        [Parameter()]
        [string]$BackupPath,

        [Parameter()]
        [array]
        $FallbackOwnerGroups,
        [Parameter()]
        [hashtable]$PSAMemberDisableResults,

        [bool]$HasADAccount,

        [bool]$SetOneDriveReadOnly,

        [bool]$SetAutoReply,

        # Names of the licenses kept because of "Keep license"
        [string[]]$KeptLicenses,

        # Vanta and Salesforce: $true if sent, $null if Salesforce was not needed. Ticket: the 8x8 ticket number.
        [hashtable]$Notifications = @{},

        # Log entries before this one were already shown on the review screen
        [int]$FirstLogEntry
    )

    # True when none of these steps failed. Names can contain wildcards.
    $worked = { param ([string[]]$Steps) foreach ($step in $Steps) { if (@($script:failedSteps) -like $step) { return $false } }; $true }

    # Everything that went wrong after the review screen. Retries are left out: a retry that fails is reported separately.
    $problems = @($script:RunLog | Select-Object -Skip $FirstLogEntry | ForEach-Object {
            if ($_ -match '^\[[^\]]+\] \[(?:WARN|ERROR)\] ([^\r\n]+)') { $Matches[1] }
        } | Where-Object { $_ -notmatch '^Stack Trace|will retry later$| on retry$' } | Select-Object -Unique)

    $sections = [ordered]@{
        'PERSON'                = @(
            "Name          $($User.displayName)"
            "Email         $($User.mail)"
            "Entra ID      $($User.Id)"
        )
        'ACCOUNT'               = @(
            if (& $worked 'Disable Entra account') { 'Entra         Disabled' } else { '! ENTRA ACCOUNT MAY STILL BE ENABLED' }
            if (-not $HasADAccount) { 'AD            No account' }
            elseif (& $worked 'Disable AD account') { 'AD            Disabled' }
            else { '! AD ACCOUNT MAY STILL BE ENABLED' }
            if (& $worked 'Session revocation', 'Session cleanup') { 'Sessions      Signed out everywhere' } else { '! They may still be signed in somewhere' }
            if (& $worked 'Entra group*', 'AD group*') { 'Groups        Removed' } else { '! Some groups were not removed' }
            if (& $worked 'Directory role*', 'Eligible*') { 'Admin roles   Removed, if there were any' } else { '! Some admin roles were not removed' }
            if (-not (& $worked 'Keeping license*')) { '! A license they should keep still depends on a group' }
            if (-not (& $worked 'License removal (skipped*')) { '! Licenses kept, to protect the mailbox' }
            elseif (-not (& $worked 'License removal (main*')) { '! Licenses all kept, main license not identified' }
            elseif ($KeptLicenses -and (& $worked 'License*')) { "Licenses      Kept $($KeptLicenses -join ', '). Others removed" }
            elseif (& $worked 'License*') { 'Licenses      Removed' }
            else { '! Some licenses were not removed' }
            if ($PSAMemberDisableResults.Success) { 'ConnectWise   Disabled' }
            elseif ($PSAMemberDisableResults.Reason -eq 'NotFound') { 'ConnectWise   No active member' }
            else { '! ConnectWise member was not disabled' }
        )
        'MAILBOX AND ONEDRIVE'  = @(
            if (& $worked 'Shared mailbox conversion', 'Exchange tasks') { 'Mailbox       Converted to shared' } else { '! Mailbox was not converted to shared' }
            if (-not $SetUserMailFWD) { 'Forward to    nobody' }
            elseif (& $worked 'Mail forwarding', 'Exchange tasks') { "Forward to    $SetUserMailFWD" }
            else { "! Mail is not forwarded to $SetUserMailFWD" }
            if (-not $GrantUserFullControl) { 'Full access   nobody' }
            elseif (& $worked 'Mailbox access', 'Exchange tasks') { "Full access   $GrantUserFullControl" }
            else { "! Mailbox access was not given to $GrantUserFullControl" }
            if (-not $SetAutoReply) { 'Auto-reply    None' }
            elseif (& $worked 'Out of Office message') { 'Auto-reply    On, for people outside the company' }
            else { '! The out of office reply was not set' }
            if (-not $GrantUserOneDriveAccess) { 'OneDrive      Access for nobody' }
            elseif ($script:OneDriveUrl) { "OneDrive      Access for $GrantUserOneDriveAccess"; "OneDrive URL  $script:OneDriveUrl" }
            else { "! OneDrive access was not given to $GrantUserOneDriveAccess" }
            if ($SetOneDriveReadOnly) { if ($script:OneDriveIsReadOnly) { 'Read-only     OneDrive is read-only' } else { '! OneDrive was not set to read-only' } }
        )
        'NOTIFICATIONS'         = @(
            if ($script:TestMode) { 'Skipped, as chosen on the form' } else {
                if ($Notifications.Vanta) { 'Vanta email   Sent' } else { '! The Vanta email was not sent' }
                if ($Notifications.Salesforce) { 'Salesforce    Email sent' } elseif ($null -ne $Notifications.Salesforce) { '! The Salesforce email was not sent' }
                if ($Notifications.Ticket) { "8x8           Ticket #$($Notifications.Ticket) created" } else { '! 8x8 ticket was not created' }
            }
        )
    }
    if ($FallbackOwnerGroups) {
        $sections['GROUPS GIVEN THE FALLBACK OWNER'] = @(Format-PlanColumns @($FallbackOwnerGroups | ForEach-Object { if ($_.DisplayName) { $_.DisplayName } else { "$_" } }))
    }
    $sections['PROBLEMS'] = @(if ($problems) { $problems | ForEach-Object { "! $_" } } else { 'none' })
    if ($script:failedSteps.Count -gt 0) {
        $sections['WHAT TO FINISH BY HAND'] = @($script:failedSteps | Select-Object -Unique | ForEach-Object { "! $_" })
    }
    $sections['BACKUP FILE'] = @(
        $BackupPath
        'To bring this person back, load it in the new user form with Load JSON.'
    )

    $outcome = if ($script:failedSteps.Count -gt 0) { 'NOT FINISHED, FOLLOW-UP NEEDED' } elseif ($problems) { 'DONE, WITH WARNINGS' } else { 'DONE' }
    Show-Plan -Title "$($outcome): termination of $($User.displayName)" -Sections $sections

    # Show duration
    $duration = (Get-Date) - $startTime
    Write-Host ""
    Write-StatusMessage "Script completed in $($duration.TotalMinutes.ToString('F2')) minutes" -Type INFO

    # Save the log before the pause, so closing the window here loses nothing
    Save-RunRecord -Outcome $(if ($script:failedSteps.Count -gt 0) { "Needs follow-up: $($script:failedSteps -join '; ')" } else { 'Success' })

    # Give user time to read/copy the summary
    Write-Host "`nPress Enter to exit..." -ForegroundColor Cyan
    Read-Host | Out-Null
}

Write-Host "`r  [✓] Functions loaded    " -ForegroundColor Green

#Region Main Execution

Write-Host "  [ ] Initializing progress tracking..." -NoNewline -ForegroundColor Yellow
$progressSteps = @(
    @{ Name = "User Input"; Description = "Gathering termination details" }
    @{ Name = "AD Tasks"; Description = "Disabling user in Active Directory" }
    @{ Name = "Disable Entra User"; Description = "Disabling user in Entra" }
    @{ Name = "Session Cleanup"; Description = "Removing user sessions and devices" }
    @{ Name = "Exchange Tasks"; Description = "Convert to SharedMailbox and setting forwarding/grant acces" }
    @{ Name = "Directory Roles"; Description = "Removing from directory roles" }
    @{ Name = "Group Removal"; Description = "Removing Entra/Exchange groups" }
    @{ Name = "Group Ownership"; Description = "Removing group ownership and assigning fallback owner if needed" }
    @{ Name = "License Removal"; Description = "Removing Entra licenses" }
    @{ Name = "Disable ConnectWise PSA Member"; Description = "Disabling ConnectWise PSA member" }
    @{ Name = "Notifications"; Description = "Sending email notifications" }
    @{ Name = "Disconnecting from Exchange and Graph"; Description = "Disconnecting from Exchange and Graph" }
    @{ Name = "OneDrive Setup"; Description = "Configuring OneDrive access" }
    @{ Name = "Summary"; Description = "Running AD sync and Summary" }
)
$script:totalSteps = $progressSteps.Count
$script:currentStep = 0
$script:failedSteps = [System.Collections.Generic.List[string]]::new()
Write-Host "`r  [✓] Progress tracking initialized    " -ForegroundColor Green

try {
    Write-Host "`n  Beginning User Termination..." -ForegroundColor Cyan

    # Load configuration
    $config = Get-ScriptConfig

    if (-not (Test-Path $config.Paths.TermExportPath)) {
        New-Item -Path $config.Paths.TermExportPath -ItemType Directory -Force | Out-Null
    }

    $script:TestEmailAddress = $config.TestMode.Email

    # PnP variables required by Connect-ServiceEndpoints -SharePoint
    $Organization = $config.ExchangeOnline.Organization
    $PnPAppId = $config.PnPSharePoint.AppId
    $PnPUrl = $config.PnPSharePoint.Url
    $PnPCertSubject = $config.PnPSharePoint.CertificateSubject

    # Connect
    $script:GraphHeaders = Get-GraphToken -TenantId $($config.Graph.TenantId) -ClientId $($config.Graph.AppId) -ClientCert (Get-ServiceCert $($Config.Graph.CertificateSubject))
    Connect-ExchangeOnline -AppId $($config.ExchangeOnline.AppId) -Organization $Organization -CertificateThumbprint (Get-ServiceCert $($Config.ExchangeOnline.CertificateSubject)).Thumbprint -ShowBanner:$false

    # Call the custom input window function

    $result = Get-UserTermination
    if (-not $result) {
        Exit-Script -Message "Operation cancelled by user" -ExitCode Cancelled
    }

    if ($result.TestModeEnabled) {
        $script:TestMode = $true
        if (-not $script:PreviewMode) { Write-StatusMessage -Message "Notifications will be skipped. Everything else is done for REAL." -Type WARN }
    }
    if ($script:PreviewMode) { Write-StatusMessage -Message "PREVIEW: nothing will be changed." -Type WARN }
    $script:RunSubject = $result.InputUser.Trim()

    $psaTokenParameters = @{
        CompanyId  = $config.ConnectWiseManage.CompanyId
        PublicKey  = Get-ConfigSecret -Name 'Compass-ConnectWisePublicKey' -Fallback $config.ConnectWiseManage.PublicKey
        PrivateKey = Get-ConfigSecret -Name 'Compass-ConnectWisePrivateKey' -Fallback $config.ConnectWiseManage.PrivateKey
        ClientId   = $config.ConnectWiseManage.ClientId
    }
    $psaHeaders = Get-ConnectWiseManageToken @psaTokenParameters
    $script:PsaHeaders = $psaHeaders

    # Check permissions and ConnectWise before the confirmation prompt
    $directoryWrite = 'Directory.ReadWrite.All'
    $neededPermissions = @{
        'disable users'               = @('User.ReadWrite.All', $directoryWrite)
        'remove licenses'             = @('LicenseAssignment.ReadWrite.All', 'User.ReadWrite.All', $directoryWrite)
        'remove from groups'          = @('GroupMember.ReadWrite.All', 'Group.ReadWrite.All', $directoryWrite)
        'remove sign-in methods'      = @('UserAuthenticationMethod.ReadWrite.All')
        'remove eligible admin roles' = @('RoleEligibilitySchedule.ReadWrite.Directory')
        'remove app assignments'      = @('AppRoleAssignment.ReadWrite.All')
        'remove app consents'         = @('DelegatedPermissionGrant.ReadWrite.All')
    }
    if ($result.DeviceAction -ne 'None') {
        $neededPermissions['list Intune devices'] = @('DeviceManagementManagedDevices.Read.All', 'DeviceManagementManagedDevices.ReadWrite.All')
        $neededPermissions['retire or wipe Intune devices'] = @('DeviceManagementManagedDevices.PrivilegedOperations.All')
    }
    $readinessProblems = @(Test-RunReadiness -Permissions $neededPermissions)
    foreach ($problem in $readinessProblems) { Write-StatusMessage -Message $problem -Type WARN }
    if ($readinessProblems.Count -eq 0) { Write-StatusMessage -Message "Permissions and ConnectWise access look good" -Type OK }

    # Optional fields - use $null for unset values
    $GrantUserFullControl = if ($result.InputUserFullControl) { $result.InputUserFullControl.Trim() } else { $null }
    $SetUserMailFWD = if ($result.InputUserFWD) { $result.InputUserFWD.Trim() } else { $null }
    $GrantUserOneDriveAccess = if ($result.InputUserOneDriveAccess) { $result.InputUserOneDriveAccess.Trim() } else { $null }
    $SetOneDriveReadOnly = $result.SetOneDriveReadOnly
    Write-StatusMessage -Message "Termination input collected successfully" -Type OK

    # Validate OneDrive access user if specified
    $oneDriveUser = $null
    if ($GrantUserOneDriveAccess) {
        # Will be $null if not provided
        try {
            Write-StatusMessage -Message "Validating OneDrive access user..." -Type 'INFO'
            $oneDriveUser = Get-Mailbox $GrantUserOneDriveAccess -ErrorAction Stop
            Write-StatusMessage -Message "OneDrive access user validated" -Type 'OK'
        } catch {
            Write-StatusMessage -Message "Invalid OneDrive access user specified: $_" -Type 'ERROR'
            Write-StatusMessage -Message "OneDrive access grant will be skipped. Please assign OneDrive access manually after the script completes." -Type 'WARN'
            $readinessProblems += "OneDrive access for '$GrantUserOneDriveAccess' will be skipped: no valid mailbox found"
            $GrantUserOneDriveAccess = $null
        }
    }

    # Step: User Input
    Write-ProgressStep -StepName 'User Input'
    $UserInfo = Get-TerminationPrerequisites -User $result.InputUser

    # Find Intune devices now, so a wipe is confirmed against the actual list
    $managedDevices = @()
    if ($result.DeviceAction -ne 'None') {
        try {
            $managedDevices = @(Get-UserManagedDevices -UserId $UserInfo.selectMgUser.Id)
            if ($managedDevices.Count -eq 0) { Write-StatusMessage -Message "No Intune devices found for this user" -Type INFO }
        } catch {
            Write-StatusMessage -Message "Could not list Intune devices, so none will be retired or wiped: $_" -Type ERROR
            $script:failedSteps.Add('Intune devices')
        }
    }

    # Preview and live runs show the same details
    if ($script:failedSteps.Count -gt 0) { $readinessProblems += "Intune devices could not be listed" }
    Write-StatusMessage -Message "Reading what will be changed..." -Type INFO
    Show-TerminationPlan -UserInfo $UserInfo -Request $result -Devices $managedDevices -ReadinessProblems $readinessProblems

    if ($script:PreviewMode) {
        Write-Host "`nPress Enter to exit..." -ForegroundColor Cyan
        Read-Host | Out-Null
        Exit-Script -Message "Preview finished. Nothing was changed." -ExitCode Success
    }

    Write-Host ""
    Write-StatusMessage -Message "Please review the details above carefully" -Type WARN
    if ((Read-Host "Do you want to terminate $($UserInfo.selectMgUser.DisplayName)? (Y/N)") -ne 'y') {
        Exit-Script -Message "User termination cancelled by user. Did not enter 'Y'" -ExitCode Cancelled
    }

    $devicesToWipe = @($managedDevices | Where-Object { (Get-DeviceCleanupAction -Device $_ -DeviceAction $result.DeviceAction) -eq 'wipe' })
    if ($devicesToWipe.Count -gt 0) {
        Write-StatusMessage -Message "These devices will be ERASED: $(@($devicesToWipe | ForEach-Object { "$($_.deviceName) ($($_.operatingSystem), serial $($_.serialNumber))" }) -join '; ')" -Type WARN
        if ((Read-Host "Type WIPE to confirm. Anything else stops the script before any changes") -cne 'WIPE') {
            Exit-Script -Message "Wipe was not confirmed. Nothing was changed." -ExitCode Cancelled
        }
    }

    # Filled in later and shown in the final summary
    $firstLogEntry = $script:RunLog.Count
    $vantaEmailSent = $false
    $salesforceEmailSent = $null
    $8x8TicketResults = $null

    $backupResult = Export-TerminationBackup -UserInfo $UserInfo -PsaHeaders $psaHeaders -Request $result -Folder $config.Paths.TermExportPath
    $UserInfo.EntraAttributesBackedUp = $backupResult.EntraSaved

    # Step: AD Tasks
    # Runs whenever an AD account was found, including one that is not linked to the Entra user
    if ($UserInfo.selectUserFromAD) {
        Write-ProgressStep -StepName 'AD Tasks'
        Invoke-TerminationStep -StepLabel 'Disable AD account' -StepAction {
            Disable-ADUser -UserFromAD $userInfo.selectUserFromAD -DestinationOU $userInfo.selectDestinationOU
        }
    }

    # Synced users are disabled here too, so they are not left enabled until the next AD sync
    Write-ProgressStep -StepName 'Disable Entra User'
    Invoke-TerminationStep -StepLabel 'Disable Entra account' -StepAction {
        if ($UserInfo.OnPremisesSyncEnabled -eq $true) {
            Disable-GraphUser -User $UserInfo.selectMgUser -AccountOnly
        } else {
            Disable-GraphUser -User $UserInfo.selectMgUser -KeepAttributes:(-not $UserInfo.EntraAttributesBackedUp)
        }
    }

    # Step: Azure/Entra Tasks
    Write-ProgressStep -StepName 'Session Cleanup'

    # Before session cleanup, which disables the user's devices in Entra
    if ($managedDevices.Count -gt 0) {
        Invoke-TerminationStep -StepLabel 'Intune devices' -StepAction {
            Invoke-DeviceCleanup -Devices $managedDevices -DeviceAction $result.DeviceAction
        }
    }

    Invoke-TerminationStep -StepLabel 'Session cleanup' -StepAction {
        Remove-UserSessions -User $UserInfo.selectMgUser
    }

    if ($UserInfo.selectUserFromAD) {
        Invoke-TerminationStep -StepLabel 'AD group removal' -StepAction {
            Remove-ADUserGroups -ADUser $userInfo.selectUserFromAD
        }
    }

    # Set Out of Office Message
    if ($result.setOOO) {
        Invoke-TerminationStep -StepLabel 'Out of Office message' -StepAction {
            # Exchange treats the message as HTML, so line breaks and characters like & must be converted
            $autoReplyHtml = [System.Net.WebUtility]::HtmlEncode($result.OutOfOfficeMessage) -replace '\r?\n', '<br>'
            Set-MailboxAutoReplyConfiguration `
                -Identity $UserInfo.selectMgUser.Id `
                -AutoReplyState Enabled `
                -ExternalMessage $autoReplyHtml `
                -InternalMessage $null `
                -ExternalAudience All
        }
    }

    # Step: Convert to SharedMailbox, Set forwarding/grant access
    Write-ProgressStep -StepName 'Exchange Tasks'

    Invoke-TerminationStep -StepLabel 'Inbox rule removal' -StepAction {
        Remove-UserInboxRules -MailboxId $UserInfo.selectMgUser.Id
    }

    # Cancellations are sent from the mailbox, so do this before it is converted
    if ($result.CancelMeetings) {
        Invoke-TerminationStep -StepLabel 'Meeting cancellation' -StepAction {
            Remove-CalendarEvents -Identity $UserInfo.selectMgUser.Id -CancelOrganizedMeetings -QueryWindowInDays ([int](Get-ConfigValue 'Offboarding.CancelMeetingDays' 365)) -Confirm:$false -ErrorAction Stop
            Write-StatusMessage -Message "Meetings they organized are being cancelled" -Type OK
        }
    }

    $mailboxParams = @{
        Mailbox = $userInfo.selectMailbox
    }

    # Only add these parameters if they exist and have values
    if ($SetUserMailFWD) {
        $mailboxParams['ForwardingAddress'] = $SetUserMailFWD
    }

    if ($GrantUserFullControl) {
        $mailboxParams['GrantAccessTo'] = $GrantUserFullControl
    }

    Invoke-TerminationStep -StepLabel 'Exchange tasks' -StepAction { Set-TerminatedMailbox @mailboxParams }

    # Use the details captured before the account was disabled: Department and OfficeLocation are cleared by now
    $MgUser = $UserInfo.selectMgUser

    # Check this before group removal, because groups can assign licenses too
    Write-StatusMessage -Message "Checking whether the mailbox still needs a license..." -Type INFO
    $licenseBlockers = @(Get-LicenseRemovalBlocker -UserId $MgUser.Id)
    $keepLicensedGroups = $licenseBlockers.Count -gt 0
    $licensePlan = $null
    if ($result.KeepMainLicense) {
        try {
            $licensePlan = Get-LicensePlan -UserId $MgUser.Id -MailboxNeedsLicense:($licenseBlockers.Count -gt 0)
            $keepLicensedGroups = -not $licensePlan.MainFound -or -not (Set-DirectLicense -UserId $MgUser.Id -Licenses $licensePlan.Keep)
        } catch {
            Write-StatusMessage -Message "Licenses could not be checked, so all of them are kept: $_" -Type ERROR
            $licensePlan = $null
            $keepLicensedGroups = $true
        }
    }

    # Step: Remove Full Access to managedservices@compassmsp.com
    # The new user script grants this on OfficeLocation; Department is checked as well for older accounts
    $managedServicesTeams = @('Professional Services', 'Deployment')
    if ($MgUser.OfficeLocation -in $managedServicesTeams -or $MgUser.Department -in $managedServicesTeams) {

        Write-StatusMessage -Message "Removing full access to the managedservices@compassmsp.com mailbox..." -Type INFO

        try {
            $mailboxPermissionParams = @{
                Identity        = 'managedservices@compassmsp.com'
                User            = $MgUser.mail
                AccessRights    = 'FullAccess'
                InheritanceType = 'All'
                Confirm         = $false
                ErrorAction     = 'Stop'
            }

            Remove-MailboxPermission @mailboxPermissionParams
            Write-StatusMessage -Message "Removed full access to the managedservices@compassmsp.com mailbox" -Type OK
        } catch {
            Write-StatusMessage -Message "Failed to remove mailbox permission: $_" -Type ERROR
            $script:failedSteps.Add('managedservices mailbox access removal')
        }
    }

    # Step: Remove Directory Roles
    Write-ProgressStep -StepName 'Directory Roles'
    Invoke-TerminationStep -StepLabel 'Directory role removal' -StepAction {
        Remove-UserFromEntraDirectoryRoles -User $userInfo.selectMgUser
    }
    Invoke-TerminationStep -StepLabel 'Eligible admin role removal' -StepAction {
        Remove-UserEligibleRoles -UserId $userInfo.selectMgUser.Id
    }
    Invoke-TerminationStep -StepLabel 'App access removal' -StepAction {
        Remove-UserAppAccess -UserId $userInfo.selectMgUser.Id
    }

    # Step: Remove Groups
    Write-ProgressStep -StepName 'Group Removal'
    Invoke-TerminationStep -StepLabel 'Entra group removal' -StepAction {
        Remove-UserFromEntraGroups -User $userInfo.selectMgUser -KeepLicensedGroups:$keepLicensedGroups
    }

    Write-ProgressStep -StepName 'Group Ownership'
    $ownershipResults = Invoke-TerminationStep -StepLabel 'Group ownership removal' -StepAction {
        Remove-UserGroupOwnership `
            -User $userInfo.selectMgUser `
            -UseFallbackOwner `
            -FallbackOwnerId $config.Offboarding.FallbackOwnerId
    }

    # Step: Remove Licenses
    Write-ProgressStep -StepName 'License Removal'
    if ($licensePlan.MainFound) {
        Invoke-TerminationStep -StepLabel 'License removal' -StepAction {
            Remove-UserLicenses -User $userInfo.selectMgUser -Keep $licensePlan.Keep
        }
    } elseif ($result.KeepMainLicense) {
        Write-StatusMessage -Message "No licenses were removed, because their main license could not be identified" -Type ERROR
        $script:failedSteps.Add('License removal (main license not identified)')
    } elseif ($licenseBlockers.Count -gt 0) {
        Write-StatusMessage -Message "Licenses were NOT removed, because doing so could lose mailbox data:" -Type ERROR
        foreach ($licenseBlocker in $licenseBlockers) {
            Write-StatusMessage -Message "- $licenseBlocker" -Type ERROR
        }
        $script:failedSteps.Add('License removal (skipped to protect the mailbox)')
    } else {
        Invoke-TerminationStep -StepLabel 'License removal' -StepAction {
            Remove-UserLicenses -User $userInfo.selectMgUser
        }
    }

    # Step: Connect to Disable Connectwise PSA member
    Write-ProgressStep -StepName 'Disable ConnectWise PSA Member'
    $PSAMemberDisableResults = Disable-ConnectwisePSAMember -Headers $psaHeaders -TermUser $MgUser

    if ($PSAMemberDisableResults.Success) {
        Write-StatusMessage -Message "Successfully disabled $($MgUser.DisplayName) in Connectwise Manage." -Type OK
    } elseif ($PSAMemberDisableResults.Reason -eq 'NotFound') {
        Write-StatusMessage -Message "$($MgUser.DisplayName) has no active ConnectWise member to disable" -Type INFO
    } else {
        Write-StatusMessage -Message "Failed to disable $($MgUser.DisplayName) in Connectwise Manage: $($PSAMemberDisableResults.Error)" -Type ERROR
        $script:failedSteps.Add('ConnectWise PSA member disable')
    }

    # Step: Send notifications
    Write-ProgressStep -StepName 'Notifications'

    if ($($script:TestMode) -eq $false) {

        # Email for Salesforce
        if ($MgUser.department -in @('Sales')) {
            $salesforceEmailSent = $false
            try {
                $emailSubject = "Salesforce – Remove User"
                $emailContent = @"
The following user need to be removed from Salesforce. <p> $($userInfo.selectMgUser.DisplayName) <br> $($userInfo.selectMgUser.Mail)
"@

                Send-GraphMailMessage -FromAddress $($config.Email.NotificationFrom) -ToAddress $($config.Email.NotificationForSalesForceRequests) -CcAddress $($config.Email.NotificationCcAddress) -Subject $emailSubject -Content $emailContent
                $salesforceEmailSent = $true
            } catch {
                Write-StatusMessage -Message "Failed to send Salesforce notification email: $($_.Exception.Message)" -Type ERROR
            }
        }

        # Email Compass West for 8x8
        try {

            $emailSubject = "8x8 – Remove User"
            $emailContent = @"
The following user need to be removed from 8x8.

$($userInfo.selectMgUser.DisplayName) - $($userInfo.selectMgUser.Mail)
"@

            $body = @{
                summary            = $emailSubject
                initialDescription = $emailContent
                company            = @{
                    identifier = 'CompassMSP'
                }
                board              = @{
                    name = Get-ConfigValue 'ConnectWiseManage.TelecomBoard' 'Telecom Managed Services'
                }
                status             = @{
                    name = "+New"
                }
            } | ConvertTo-Json -Depth 10

            $baseUrl = "$(Get-ConfigValue 'ConnectWiseManage.BaseUrl' 'https://service.mycompass.cloud')/v4_6_release/apis/3.0"

            $8x8TicketResults = Invoke-RestMethod `
                -Method Post `
                -Uri "$baseUrl/service/tickets" `
                -Headers $psaHeaders `
                -Body $body `
                -ContentType "application/json"

            if ($8x8TicketResults) {
                Write-StatusMessage -Message "Successfully created 8x8 removal ticket: $($8x8TicketResults.id)" -Type OK
            } else {
                Write-StatusMessage -Message "Failed to create 8x8 removal ticket: No response from API" -Type ERROR
            }

        } catch {
            Write-StatusMessage -Message "Failed to create 8x8 removal ticket: $($_.Exception.Message)" -Type ERROR
        }


        try {
            $emailSubject = "IT Terminations - $($userInfo.selectMgUser.DisplayName)"
            $emailContent = @"
The following user has been terminated. <p> $($userInfo.selectMgUser.DisplayName) <br> $($userInfo.selectMgUser.Mail) <br> $(Get-Date)
"@

            Send-GraphMailMessage -FromAddress $($config.Email.NotificationFrom) -ToAddress $($config.Email.NotificationForVanta) -Subject $emailSubject -Content $emailContent
            $vantaEmailSent = $true
        } catch {
            Write-StatusMessage -Message "Failed to send Vanta notification email: $($_.Exception.Message)" -Type ERROR
        }

    } else {
        Write-StatusMessage -Message "Skip notifications was ticked. No Salesforce or Vanta email was sent and no 8x8 ticket was created." -Type INFO
    }

    # Step : Disconnect from Exchange Online and Graph
    Write-ProgressStep -StepName 'Disconnecting from Exchange and Graph'
    Connect-ServiceEndpoints -Disconnect -ExchangeOnline -Graph

    # Step: Configure OneDrive
    Write-ProgressStep -StepName 'OneDrive Setup'

    # Only create and run OneDrive params if needed
    if ($SetOneDriveReadOnly -or $GrantUserOneDriveAccess) {

        $oneDriveParams = @{
            TermUser = $userInfo.selectMgUser.UserPrincipalName
        }

        if ($SetOneDriveReadOnly) {
            $oneDriveParams['SetReadOnly'] = $true
        }

        if ($GrantUserOneDriveAccess) {
            $oneDriveParams['OneDriveUser'] = $oneDriveUser.PrimarySmtpAddress
        }

        Set-TerminatedOneDrive @oneDriveParams

    }

    # Step: Final Sync and Summary
    Write-ProgressStep -StepName 'Summary'

    if ($UserInfo.OnPremisesSyncEnabled -eq $true) {
        if (Get-Command Start-ADSyncSyncCycle -ErrorAction SilentlyContinue) {
            Invoke-TerminationStep -StepLabel 'AD sync' -StepAction {
                $null = Start-ADSyncSyncCycle -PolicyType Delta -ErrorAction Stop
                Write-StatusMessage -Message "AD delta sync started" -Type OK
            }
        } else {
            Write-StatusMessage -Message "Entra Connect is not on this server. AD changes will reach Entra on the next scheduled sync." -Type WARN
        }
    }

    $finalizeParams = @{
        User                    = $userInfo.selectMgUser
        HasADAccount            = [bool]$UserInfo.selectUserFromAD
        GrantUserFullControl    = $GrantUserFullControl
        SetUserMailFWD          = $SetUserMailFWD
        GrantUserOneDriveAccess = "$($result.InputUserOneDriveAccess)".Trim()  # As entered, so a skipped one is reported
        SetOneDriveReadOnly     = [bool]$SetOneDriveReadOnly
        SetAutoReply            = $result.SetOOO
        KeptLicenses            = @($licensePlan.Keep.Name | Where-Object { $_ })
        BackupPath              = $backupResult.Path
        FallbackOwnerGroups     = $ownershipResults.FallbackOwnerGroups
        PSAMemberDisableResults = $PSAMemberDisableResults
        Notifications           = @{ Vanta = $vantaEmailSent; Salesforce = $salesforceEmailSent; Ticket = $8x8TicketResults.id }
        FirstLogEntry           = $firstLogEntry
    }
    Start-Finalize @finalizeParams

    # Clear the progress bar
    Write-Progress -Activity "User Termination" -Completed

    if ($script:failedSteps.Count -gt 0) {
        Exit-Script -Message "Termination of $($result.InputUser) finished, but needs manual follow-up: $($script:failedSteps -join '; ')" -ExitCode GeneralError
    }

    Exit-Script -Message "$($result.InputUser) has been successfully disabled." -ExitCode Success
} catch {
    Write-StatusMessage -Message "Script failed: $($_.Exception.Message)" -Type ERROR
    Write-StatusMessage -Message "At: $($_.InvocationInfo.PositionMessage)" -Type ERROR
    if ($_.Exception.InnerException) {
        Write-StatusMessage -Message "Inner exception: $($_.Exception.InnerException.Message)" -Type ERROR
    }
    Write-StatusMessage -Message "Stack Trace:`n$($_.ScriptStackTrace)" -Type ERROR

    # Clear the progress bar
    Write-Progress -Activity "User Termination" -Status "Failed" -PercentComplete 100

    Exit-Script -Message "Script failed during execution" -ExitCode GeneralError
}
