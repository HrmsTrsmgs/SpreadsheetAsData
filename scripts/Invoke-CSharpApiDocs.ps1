. (Join-Path $PSScriptRoot "Invoke-Dotnet.ps1")

function Invoke-CSharpApiDocs {
    param(
        [string]$RepositoryRoot,
        [switch]$Serve
    )

    $docfxConfig = [System.IO.Path]::Combine($RepositoryRoot, "docs", "api", "csharp", "docfx.json")
    $arguments = @("tool", "run", "docfx", $docfxConfig)

    Invoke-Dotnet tool restore

    if ($Serve) {
        Write-Host "Serving SpreadsheetAsData C# API docs. Press Ctrl+C to stop."
        $arguments += "--serve"
    }

    Invoke-Dotnet @arguments
}
