# ================================================
# Run a command as a local runner account for Action1
# ================================================
# Description:
#   - Creates or repairs a local admin that cannot sign in interactively.
#   - Optional Command is run as that user via Task Scheduler, because some
#     installers (winget --scope user) fail when Action1 runs as SYSTEM.
#   - Leave Command empty to only create or repair the account.
#   - Command is passed to cmd.exe. Use a cmd command, not PowerShell.
#
# Action1 parameters (single-quoted here-strings so spaces, quotes, and $ survive):
#   - User Name (required)
#   - Password (required)
#   - Command (optional)
# Do not put a line whose only characters are '@ in any parameter.
#
# Requirements:
#   - Run as SYSTEM or Administrator
# ================================================

$ProgressPreference = 'SilentlyContinue'
$LogFilePath = "$env:SystemDrive\LST\Action1.log"

# Here-strings on purpose. "${User Name}" breaks when the value contains a quote or $.
$UserName = (@'
${User Name}
'@ -replace '\r?\n\z', '')
$UserPassword = (@'
${Password}
'@ -replace '\r?\n\z', '')
$Command = (@'
${Command}
'@ -replace '\r?\n\z', '')

function Write-Log {
    param (
        [string]$Message,
        [string]$LogFilePath = $LogFilePath,
        [string]$Level = "INFO"
    )

    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logMessage = "[$timestamp] [$Level] $Message"
    $logFileDirectory = Split-Path -Path $LogFilePath -Parent
    if (!(Test-Path -Path $logFileDirectory)) {
        try {
            New-Item -Path $logFileDirectory -ItemType Directory -Force | Out-Null
        } catch {
            Write-Error "Failed to create log file directory: $logFileDirectory. $_"
            return
        }
    }

    if (Test-Path -Path $LogFilePath) {
        $logSize = (Get-Item -Path $LogFilePath -ErrorAction Stop).Length
        if ($logSize -ge 5242880) {
            Remove-Item -Path $LogFilePath -Force -ErrorAction Stop | Out-Null
            Out-File -FilePath $LogFilePath -Encoding utf8 -ErrorAction Stop
            Add-Content -Path $LogFilePath -Value "[$timestamp] [INFO] The log file exceeded the 5 MB limit and was deleted and recreated."
        }
    }

    Add-Content -Path $LogFilePath -Value $logMessage
    Write-Output "$Message"
}

function Test-LocalPassword {
    param([string]$Name, [string]$Plain)
    Add-Type -AssemblyName System.DirectoryServices.AccountManagement
    $ctx = New-Object System.DirectoryServices.AccountManagement.PrincipalContext('Machine')
    try { return [bool]$ctx.ValidateCredentials($Name, $Plain) }
    finally { $ctx.Dispose() }
}

function Set-AccountRights {
    param([string]$Sid, [string[]]$Rights)
    $base = Join-Path $env:TEMP ("runas-sec-" + [guid]::NewGuid().ToString('N'))
    $cfg = "$base.inf"
    $db = "$base.sdb"
    & secedit.exe /export /cfg $cfg /areas USER_RIGHTS | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "secedit export failed ($LASTEXITCODE)" }

    $lines = @(Get-Content -LiteralPath $cfg)
    $section = [array]::IndexOf($lines, '[Privilege Rights]')
    if ($section -lt 0) { throw "USER_RIGHTS export has no [Privilege Rights] section" }

    foreach ($right in $Rights) {
        $hit = -1
        for ($i = 0; $i -lt $lines.Count; $i++) {
            if ($lines[$i] -match "^$right\s*=") { $hit = $i; break }
        }
        if ($hit -ge 0) {
            if ($lines[$hit] -notlike "*$Sid*") {
                $lines[$hit] = $lines[$hit].TrimEnd() + ",*$Sid"
            }
        }
        else {
            $insert = @("$right = *$Sid")
            $lines = @($lines[0..$section]) + $insert + @($lines[($section + 1)..($lines.Count - 1)])
            $section++
        }
    }

    Set-Content -LiteralPath $cfg -Value $lines -Encoding Unicode
    & secedit.exe /configure /db $db /cfg $cfg /areas USER_RIGHTS | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "secedit configure failed ($LASTEXITCODE)" }
    Remove-Item -LiteralPath $cfg, $db, "$base.jfm" -Force -ErrorAction SilentlyContinue
}

function Hide-SignInAccount {
    param([string]$Name)
    $key = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon\SpecialAccounts\UserList'
    if (-not (Test-Path -LiteralPath $key)) {
        New-Item -Path $key -Force | Out-Null
    }
    New-ItemProperty -Path $key -Name $Name -Value 0 -PropertyType DWord -Force | Out-Null
}

if ($UserName -eq ('$' + '{User Name}') -or [string]::IsNullOrWhiteSpace($UserName)) {
    Write-Log "Set the User Name parameter in the Action1 script." -Level "ERROR"
    exit 1
}
if ($UserPassword -eq ('$' + '{Password}') -or [string]::IsNullOrWhiteSpace($UserPassword)) {
    Write-Log "Set the Password parameter in the Action1 script." -Level "ERROR"
    exit 1
}

$secure = ConvertTo-SecureString $UserPassword -AsPlainText -Force
$existing = Get-LocalUser -Name $UserName -ErrorAction SilentlyContinue
if (-not $existing) {
    New-LocalUser -Name $UserName -Password $secure -PasswordNeverExpires -AccountNeverExpires -UserMayNotChangePassword -Description 'Action1 run-as admin. Interactive logon is denied.' | Out-Null
    Write-Log "Created local user $UserName."
}
elseif (-not (Test-LocalPassword -Name $UserName -Plain $UserPassword)) {
    Set-LocalUser -Name $UserName -Password $secure
    Write-Log "Password did not match. Reset the password for $UserName. The profile was kept."
}
else {
    Write-Log "User $UserName already exists and the password matches."
}

Set-LocalUser -Name $UserName -PasswordNeverExpires $true -UserMayNotChangePassword $true -AccountNeverExpires

$adminGroup = (Get-LocalGroup -SID 'S-1-5-32-544').Name
try {
    Add-LocalGroupMember -Group $adminGroup -Member $UserName -ErrorAction Stop
    Write-Log "Added $UserName to $adminGroup."
}
catch {
    if ($_.Exception.Message -notmatch 'already a member') { throw }
    Write-Log "$UserName is already in $adminGroup."
}

$sid = (Get-LocalUser -Name $UserName).Sid.Value
Set-AccountRights -Sid $sid -Rights @(
    'SeDenyInteractiveLogonRight'
    'SeDenyRemoteInteractiveLogonRight'
    'SeBatchLogonRight'
)
Hide-SignInAccount -Name $UserName
Write-Log "Interactive logon denied for $UserName."

if ($Command -eq ('$' + '{Command}')) { $Command = '' }
if ([string]::IsNullOrWhiteSpace($Command)) {
    exit 0
}

$safeUser = ($UserName -replace '[^\w\-]', '_')
$StateDir = Join-Path $env:ProgramData "Action1\RunAs\$safeUser"
if (-not (Test-Path -LiteralPath $StateDir)) {
    New-Item -ItemType Directory -Path $StateDir -Force | Out-Null
}
$taskName = "RunAs-$safeUser-" + [guid]::NewGuid().ToString('N').Substring(0, 8)
$runner = Join-Path $StateDir 'run.ps1'
$exitFile = Join-Path $StateDir 'run.exit'
$logFile = Join-Path $StateDir 'run.log'
Remove-Item -LiteralPath $exitFile, $logFile -Force -ErrorAction SilentlyContinue

@"
`$ErrorActionPreference = 'Continue'
cmd.exe /d /c @'
$Command
'@ *> '$logFile'
if (`$null -eq `$LASTEXITCODE) { `$LASTEXITCODE = 0 }
Set-Content -LiteralPath '$exitFile' -Value `$LASTEXITCODE -Encoding ascii
"@ | Set-Content -LiteralPath $runner -Encoding utf8

try {
    $action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$runner`""
    Register-ScheduledTask -TaskName $taskName -TaskPath '\RunAs\' -Action $action -User $UserName -Password $UserPassword -RunLevel Highest -Force | Out-Null
    Start-ScheduledTask -TaskPath '\RunAs\' -TaskName $taskName

    $deadline = (Get-Date).AddHours(2)
    while (-not (Test-Path -LiteralPath $exitFile) -and (Get-Date) -lt $deadline) {
        Start-Sleep -Seconds 2
    }

    if (-not (Test-Path -LiteralPath $exitFile)) {
        $info = Get-ScheduledTaskInfo -TaskPath '\RunAs\' -TaskName $taskName
        Write-Log "Command did not finish. Task result $($info.LastTaskResult)." -Level "ERROR"
        exit 1
    }

    $code = [int](Get-Content -LiteralPath $exitFile -Raw).Trim()
    Write-Log "Command finished with exit code $code."
    if (Test-Path -LiteralPath $logFile) {
        Get-Content -LiteralPath $logFile | ForEach-Object { Write-Output $_ }
    }
    exit $code
}
finally {
    Unregister-ScheduledTask -TaskPath '\RunAs\' -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $runner -Force -ErrorAction SilentlyContinue
}
