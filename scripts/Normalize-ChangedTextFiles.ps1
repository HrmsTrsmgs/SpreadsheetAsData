param(
    [switch]$Check,
    [switch]$IncludeUntracked,
    [string[]]$Path
)

$ErrorActionPreference = "Stop"

$repositoryRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$safeDirectory = $repositoryRoot.Replace("\", "/")

function Invoke-Git {
    param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Arguments)

    $output = & git -C $repositoryRoot -c "safe.directory=$safeDirectory" -c "core.quotePath=false" @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "git $($Arguments -join ' ') failed with exit code $LASTEXITCODE."
    }
    $output
}

function Get-ChangedPath {
    $paths = @(
        Invoke-Git "diff" "--name-only" "--diff-filter=ACMRT"
        Invoke-Git "diff" "--cached" "--name-only" "--diff-filter=ACMRT"
    )

    if ($IncludeUntracked) {
        $paths += Invoke-Git "ls-files" "--others" "--exclude-standard"
    }

    $paths |
        Where-Object { $_ } |
        Sort-Object -Unique
}

function Get-SelectedPath {
    foreach ($selectedPath in $Path) {
        $fullPath = [IO.Path]::GetFullPath($selectedPath, $repositoryRoot)
        $relativePath = [IO.Path]::GetRelativePath($repositoryRoot, $fullPath)
        $segments = $relativePath.Split([IO.Path]::DirectorySeparatorChar)
        if ([IO.Path]::IsPathRooted($relativePath) -or
            $segments[0] -in @(".", "..") -or
            ".git" -in $segments) {
            throw "Specify a file inside the worktree: $selectedPath"
        }

        $item = Get-Item -LiteralPath $fullPath -Force
        if ($item -isnot [IO.FileInfo]) {
            throw "Specify a file: $selectedPath"
        }

        while ($item.FullName -ne $repositoryRoot) {
            if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) {
                throw "Symbolic links and junctions cannot be normalized: $selectedPath"
            }
            $item = if ($item -is [IO.FileInfo]) { $item.Directory } else { $item.Parent }
        }

        $relativePath
    }
}

function Get-TextFilePolicy {
    param([string]$Path)

    if ($Path.Replace("\", "/") -eq "ruby/spec/work_book_Shift_JIS_spec.rb") {
        return @{
            PreserveCp932 = $true
        }
    }

    $fileName = [IO.Path]::GetFileName($Path)
    $extension = [IO.Path]::GetExtension($Path).ToLowerInvariant()

    if ($fileName -in @(
            ".editorconfig",
            ".gitattributes",
            ".gitignore"
        )) {
        return @{
            HasBom = $false
        }
    }

    if ($extension -eq ".cs") {
        return @{
            HasBom = $true
        }
    }

    if ($extension -in @(
            ".config",
            ".csproj",
            ".json",
            ".md",
            ".props",
            ".ps1",
            ".rb",
            ".sln",
            ".slnx",
            ".targets",
            ".txt",
            ".xml",
            ".yaml",
            ".yml"
        )) {
        return @{
            HasBom = $false
        }
    }

    return $null
}

function ConvertTo-NormalizedText {
    param([string]$Text)

    $lines = @(
        foreach ($line in ($Text -split "\r\n|\n|\r")) {
            $line.TrimEnd()
        }
    )

    while ($lines.Count -gt 0 -and $lines[$lines.Count - 1] -eq "") {
        if ($lines.Count -eq 1) {
            $lines = @()
        }
        else {
            $lines = $lines[0..($lines.Count - 2)]
        }
    }

    if ($lines.Count -eq 0) {
        return ""
    }

    return ($lines -join "`r`n") + "`r`n"
}

if (-not $Check -and -not $Path) {
    throw "Use -Path to specify the files to normalize."
}

$changedPaths = if ($Path) { Get-SelectedPath } else { Get-ChangedPath }
$failed = $false

foreach ($changedPath in $changedPaths) {
    $filePath = Join-Path $repositoryRoot $changedPath

    if (-not (Test-Path -LiteralPath $filePath -PathType Leaf)) {
        continue
    }

    $policy = Get-TextFilePolicy $changedPath

    if ($null -eq $policy) {
        continue
    }

    $currentBytes = [IO.File]::ReadAllBytes($filePath)
    if ($policy.PreserveCp932) {
        [Text.Encoding]::RegisterProvider([Text.CodePagesEncodingProvider]::Instance)
        $cp932 = [Text.Encoding]::GetEncoding(
            932, [Text.EncoderFallback]::ExceptionFallback, [Text.DecoderFallback]::ExceptionFallback)
        $null = $cp932.GetString($currentBytes)
        continue
    }

    $utf8 = [Text.UTF8Encoding]::new($false, $true)
    $text = $utf8.GetString($currentBytes)

    if ($text.StartsWith([char]0xFEFF)) {
        $text = $text.Substring(1)
    }

    $normalizedText = ConvertTo-NormalizedText $text
    $encoding = [Text.UTF8Encoding]::new([bool]$policy.HasBom)
    [byte[]]$normalizedBytes = $encoding.GetPreamble() + $encoding.GetBytes($normalizedText)

    if (-not [Linq.Enumerable]::SequenceEqual($currentBytes, $normalizedBytes)) {
        if ($Check) {
            Write-Host "Needs normalization: $changedPath"
            $failed = $true
        }
        else {
            [IO.File]::WriteAllBytes($filePath, $normalizedBytes)
            Write-Host "Normalized: $changedPath"
        }
    }
}

if ($failed) {
    exit 1
}
