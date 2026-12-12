<#
.SYNOPSIS
  把项目打包成 tar.gz，用于上传到云服务器。
.DESCRIPTION
  排除虚拟环境、截图、浏览器缓存、数据库文件，保留源码、原始数据与部署脚本。
#>
[CmdletBinding()]
param(
    [string]$Root = '',
    [string]$Out  = ''
)

# $PSScriptRoot 在 param 默认值阶段可能为空，统一在函数体内解析
$here = $PSScriptRoot
if (-not $here) { $here = Split-Path -Parent $MyInvocation.MyCommand.Path }
if (-not $Root) { $Root = Join-Path $here '..' }
if (-not $Out)  { $Out  = Join-Path $here '..\..\student-spending.tar.gz' }

$Root = (Resolve-Path $Root).Path
$Out  = [System.IO.Path]::GetFullPath($Out)
$name = 'student-spending'

$exclude = @('.venv', '.edgeprof', '__pycache__', '.git', '.review', 'docs', 'data\processed')
$tmp = Join-Path $env:TEMP ("pkg-" + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $tmp -Force | Out-Null
$stage = Join-Path $tmp $name
New-Item -ItemType Directory -Path $stage -Force | Out-Null

Write-Host "staging from: $Root"
$count = 0
Get-ChildItem -LiteralPath $Root -Recurse -File | ForEach-Object {
    $rel = $_.FullName.Substring($Root.Length + 1)
    $skip = $false
    foreach ($ex in $exclude) {
        if ($rel -like "$ex*" -or $rel -like "*\$ex\*") { $skip = $true; break }
    }
    if ($_.Extension -eq '.db') { $skip = $true }
    if ($skip) { return }
    $dest = Join-Path $stage $rel
    $dir = Split-Path $dest -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    Copy-Item -LiteralPath $_.FullName -Destination $dest -Force
    $count++
}
Write-Host "files staged: $count"

if (Test-Path $Out) { Remove-Item $Out -Force }
& tar.exe -czf $Out -C $tmp $name
$code = $LASTEXITCODE
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue

if ($code -eq 0 -and (Test-Path $Out)) {
    $mb = [math]::Round((Get-Item $Out).Length / 1MB, 1)
    Write-Host ""
    Write-Host "OK  $Out  ($mb MB)" -ForegroundColor Green
    Write-Host ""
    Write-Host "上传到服务器：" -ForegroundColor Cyan
    Write-Host "  scp `"$Out`" root@<公网IP>:/root/"
} else {
    Write-Host "打包失败 (tar exit=$code)" -ForegroundColor Red
    exit 1
}
