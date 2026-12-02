[CmdletBinding()]
param(
    [switch]$BuildOnly
)

$ErrorActionPreference = "Stop"

$repositoryRoot = Split-Path -Parent $PSScriptRoot

. (Join-Path $PSScriptRoot "Invoke-CSharpApiDocs.ps1")

Push-Location $repositoryRoot
try {
    Invoke-CSharpApiDocs -RepositoryRoot $repositoryRoot -Serve:(-not $BuildOnly)
}
finally {
    Pop-Location
}
