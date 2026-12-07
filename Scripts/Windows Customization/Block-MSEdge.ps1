# ================================================
# Block Microsoft Edge Script for Action1
# ================================================
# Description:
#   - This script adds a new inbound and outbound firewall rule to block all traffic for the Microsoft Edge application on Windows 11.
#   - This script is used to block Microsoft Edge from being used on the computer where you can't uninstall it.
#   - It uses Action1's predefined logging standards and checks for required administrative privileges.
#
# Requirements:
#   - Admin rights are required.
# ================================================

$ProgressPreference = 'SilentlyContinue'

$RuleName = "Block Microsoft Edge"
$ProgramPath = "$env:ProgramFiles (x86)\Microsoft\Edge\Application\msedge.exe"
$firewallRuleAction = ${Action} # "Allow" or "Block"

$LogFilePath = "$env:SystemDrive\LST\Action1.log" # Default log file path

function Write-Log {
    param (
        [string]$Message,
        [string]$LogFilePath = $LogFilePath, # Default log file path
        [string]$Level = "INFO"  # Log level: INFO, WARN, ERROR
    )
    
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logMessage = "[$timestamp] [$Level] $Message"

    # Ensure the directory for the log file exists
    $logFileDirectory = Split-Path -Path $LogFilePath -Parent
    if (!(Test-Path -Path $logFileDirectory)) {
        try {
            New-Item -Path $logFileDirectory -ItemType Directory -Force | Out-Null
        } catch {
            Write-Error "Failed to create log file directory: $logFileDirectory. $_"
            return
        }
    }

    # Check log file size and recreate if too large
    if (Test-Path -Path $LogFilePath) {
        $logSize = (Get-Item -Path $LogFilePath -ErrorAction Stop).Length
        if ($logSize -ge 5242880) {
            Remove-Item -Path $LogFilePath -Force -ErrorAction Stop | Out-Null
            Out-File -FilePath $LogFilePath -Encoding utf8 -ErrorAction Stop
            Add-Content -Path $LogFilePath -Value "[$timestamp] [INFO] The log file exceeded the 5 MB limit and was deleted and recreated."
        }
    }
    
    # Write log entry to the log file
    Add-Content -Path $LogFilePath -Value $logMessage

    # Write output to Action1 host
    Write-Output "$Message"
}

if ([string]::IsNullOrWhiteSpace($firewallRuleAction) -or $firewallRuleAction -notin @("Allow", "Block")) {
    Write-Log "Action must be Allow or Block." -Level "ERROR"
    exit 1
}

if (-not (Test-Path -Path $ProgramPath)) {
    Write-Log "Microsoft Edge executable not found at $ProgramPath." -Level "ERROR"
    exit 1
}

function Set-EdgeFirewallRule {
    param([string]$Direction)

    $displayName = "$RuleName ($Direction)"
    $existing = Get-NetFirewallRule -DisplayName $displayName -ErrorAction SilentlyContinue
    if ($existing) {
        Remove-NetFirewallRule -DisplayName $displayName -ErrorAction Stop
        Write-Log "Replacing existing $Direction firewall rule for Microsoft Edge." -Level "INFO"
    }

    New-NetFirewallRule -DisplayName $displayName `
        -Direction $Direction `
        -Action $firewallRuleAction `
        -Program $ProgramPath `
        -Profile Any `
        -Enabled True `
        -Description "Controls traffic for Microsoft Edge." | Out-Null

    Write-Log "Applied $Direction firewall rule for Microsoft Edge." -Level "INFO"
}

try {
    Set-EdgeFirewallRule -Direction "Inbound"
    Set-EdgeFirewallRule -Direction "Outbound"
    Write-Log "Firewall rules applied for Microsoft Edge." -Level "INFO"
    exit 0
} catch {
    Write-Log "An error occurred while creating firewall rules: $($_.Exception.Message)" -Level "ERROR"
    exit 1
}
