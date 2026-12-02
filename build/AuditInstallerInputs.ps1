param(
    [string]$VdprojPath = "",
    [switch]$IncludePlainFiles
)

$ErrorActionPreference = "Stop"

$repoRoot = Resolve-Path (Join-Path $PSScriptRoot "..")
if ([string]::IsNullOrWhiteSpace($VdprojPath)) {
    $VdprojPath = Join-Path $repoRoot "OfficeAgent\OfficeAgent.vdproj"
}

if (-not (Test-Path -LiteralPath $VdprojPath)) {
    throw "Installer project not found: $VdprojPath"
}

$installerDir = Split-Path -Parent (Resolve-Path $VdprojPath)
$content = Get-Content -LiteralPath $VdprojPath -Encoding Default
$missing = New-Object System.Collections.Generic.List[object]
$checked = 0

foreach ($line in $content) {
    if ($line -notmatch '^\s*"SourcePath"\s*=\s*"8:(.*)"') {
        continue
    }

    $sourcePath = $Matches[1]
    if ([string]::IsNullOrWhiteSpace($sourcePath)) {
        continue
    }

    if ($sourcePath.StartsWith("<")) {
        continue
    }

    $hasDirectoryPart = $sourcePath.Contains("\") -or $sourcePath.Contains("/")
    if (-not $hasDirectoryPart -and -not $IncludePlainFiles) {
        continue
    }

    if ([System.IO.Path]::IsPathRooted($sourcePath)) {
        $resolved = $sourcePath
    }
    else {
        $resolved = Join-Path $installerDir $sourcePath
    }

    $checked += 1
    if (-not (Test-Path -LiteralPath $resolved)) {
        $missing.Add([pscustomobject]@{
            SourcePath = $sourcePath
            ResolvedPath = $resolved
        })
    }
}

# 部署清单（.vsto）专项提示：注册表把加载项指向 [TARGETDIR]<宿主>\<宿主>.vsto，
# 源文件缺失时用户装完一打开 Office 就会报 DeploymentDownloadException，
# 而普通「文件缺失」列表看不出这个因果。单独点名，便于直接定位。
$vstoMissing = @($missing | Where-Object { $_.SourcePath -like '*.vsto' })
if ($vstoMissing.Count -gt 0) {
    Write-Host ""
    Write-Host "MISSING VSTO DEPLOYMENT MANIFEST (.vsto):"
    $vstoMissing | Sort-Object SourcePath | ForEach-Object {
        Write-Host ("  " + $_.SourcePath)
    }
    Write-Host ""
    Write-Host "The registry points the add-in at [TARGETDIR]<host>\<host>.vsto|vstolocal."
    Write-Host "Without that file Office cannot load the add-in at all."
    Write-Host "It is produced by the VSTO target VisualStudioForApplicationsBuild"
    Write-Host "(Microsoft.VisualStudio.Tools.Office.targets) - build the project with a"
    Write-Host "Visual Studio MSBuild that can import the OfficeTools targets."
}

if ($missing.Count -gt 0) {
    $uniqueMissing = @($missing | Sort-Object SourcePath -Unique)
    Write-Host "Installer input audit failed. Missing files: $($uniqueMissing.Count)"
    $uniqueMissing |
        Sort-Object SourcePath |
        Format-Table SourcePath, ResolvedPath -AutoSize |
        Out-String -Width 260 |
        Write-Host
    exit 1
}

Write-Host "Installer input audit passed. Checked $checked file references."
exit 0
