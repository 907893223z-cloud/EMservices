[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Position = 0)]
    [string]$Prefix = 'WalkThrough-',

    [Parameter()]
    [string]$Root = (Get-Location).Path,

    [Parameter()]
    [switch]$IncludeRoot,

    [Parameter()]
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$rootItem = Get-Item -LiteralPath $Root

if ($IncludeRoot) {
    $fileEnumerator = Get-ChildItem -LiteralPath $rootItem.FullName -File -Recurse -Force
}
else {
    $topDirs = Get-ChildItem -LiteralPath $rootItem.FullName -Directory -Force
    $fileEnumerator = foreach ($dir in $topDirs) {
        Get-ChildItem -LiteralPath $dir.FullName -File -Recurse -Force
    }
}

foreach ($file in $fileEnumerator) {
    if (-not $Force -and $file.Name.StartsWith($Prefix, [System.StringComparison]::Ordinal)) {
        continue
    }

    $newName = $Prefix + $file.Name
    $targetPath = Join-Path -Path $file.DirectoryName -ChildPath $newName

    if (Test-Path -LiteralPath $targetPath) {
        Write-Warning "Skip (target exists): $($file.FullName) -> $targetPath"
        continue
    }

    if ($PSCmdlet.ShouldProcess($file.FullName, "Rename to $newName")) {
        Rename-Item -LiteralPath $file.FullName -NewName $newName
    }
}
