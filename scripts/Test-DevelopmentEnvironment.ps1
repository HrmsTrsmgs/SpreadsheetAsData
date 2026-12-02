[CmdletBinding()]
param()

$ErrorActionPreference = "Stop"

$failed = $false

function Write-CheckResult {
    param(
        [string]$Name,
        [bool]$Succeeded,
        [string]$Message
    )

    if ($Succeeded) {
        Write-Host "[OK] $Name - $Message"
    }
    else {
        Write-Host "[NG] $Name - $Message"
        $script:failed = $true
    }
}

function Test-RequiredCommand {
    param(
        [string]$Name,
        [string]$Label,
        [string]$MissingMessage
    )

    $commandPath = (Get-Command $Name -ErrorAction SilentlyContinue).Source
    $available = $null -ne $commandPath
    $message = if ($available) {
        "${Name}: $commandPath"
    } else {
        $MissingMessage
    }

    Write-CheckResult $Label $available $message
    return $available
}

$null = Test-RequiredCommand "pwsh" "PowerShell 7" "pwsh が見つかりません。winget install --id Microsoft.PowerShell -e などでインストールしてください。"

Write-CheckResult `
    "Current shell" `
    ($PSVersionTable.PSVersion.Major -ge 7) `
    "current: $($PSVersionTable.PSVersion)。このリポジトリのPowerShellスクリプトは pwsh -NoProfile -File <script> で実行してください。"

if (Test-RequiredCommand "dotnet" ".NET SDK" "dotnet が見つかりません。.NET 11 SDKをインストールしてください。") {
    $dotnetSdks = dotnet --list-sdks
    $dotnet11Sdks = @(
        $dotnetSdks |
            Where-Object { $_ -match "^11\." }
    )

    Write-CheckResult `
        ".NET 11 SDK" `
        ($dotnet11Sdks.Count -gt 0) `
        ($(if ($dotnet11Sdks.Count -gt 0) {
            $dotnet11Sdks -join ", "
        }
        else {
            ".NET 11 SDKが見つかりません。"
        }))
}

$null = Test-RequiredCommand "git" "Git" "git が見つかりません。"

exit ([int]$failed)
