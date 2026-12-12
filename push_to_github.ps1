# 一键推送源码到 GitHub
# 用法：右键「使用 PowerShell 运行」，或 powershell -ExecutionPolicy Bypass -File push_to_github.ps1

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$proj = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) ''
if (-not (Test-Path (Join-Path $proj 'app'))) {
    $proj = 'C:\Users\Lenovo\Desktop\云计算大作业\student-spending'
}

Write-Host ""
Write-Host "  GitHub 源码推送向导" -ForegroundColor Cyan
Write-Host "  项目目录: $proj" -ForegroundColor DarkGray
Write-Host ""

Set-Location $proj

$user = Read-Host "1) 你的 GitHub 用户名"
if ([string]::IsNullOrWhiteSpace($user)) { Write-Host "用户名不能为空，已退出" -ForegroundColor Red; exit 1 }
$user = $user.Trim()

$repo = Read-Host "2) 仓库名（直接回车 = student-spending）"
if ([string]::IsNullOrWhiteSpace($repo)) { $repo = 'student-spending' }
$repo = $repo.Trim()

Write-Host ""
Write-Host "────────────────────────────────────────────────" -ForegroundColor DarkGray
Write-Host "  接下来这一步需要你在浏览器里做：" -ForegroundColor Yellow
Write-Host ""
Write-Host "  1. 打开  https://github.com/new"
Write-Host "  2. Repository name 填:  $repo"
Write-Host "  3. 选 Public（必须公开，否则老师看不到）"
Write-Host "  4. 下面的 Add a README / .gitignore / license 全部不要勾"
Write-Host "  5. 点 Create repository"
Write-Host ""
Write-Host "  目标地址: https://github.com/$user/$repo" -ForegroundColor Cyan
Write-Host "────────────────────────────────────────────────" -ForegroundColor DarkGray
Write-Host ""

$confirm = Read-Host "仓库创建好了吗？输入 y 继续（输入其他任意键退出）"
if ($confirm -ne 'y') { Write-Host "已取消"; exit 0 }

Write-Host ""
Write-Host "[1/5] 初始化仓库..." -ForegroundColor Green
if (-not (Test-Path (Join-Path $proj '.git'))) {
    & git init 2>&1 | Out-Null
}
& git branch -M main 2>&1 | Out-Null

Write-Host "[2/5] 添加文件..." -ForegroundColor Green
& git add -A

$staged = (& git diff --cached --name-only) | Measure-Object
Write-Host "      共 $($staged.Count) 个文件待提交" -ForegroundColor DarkGray

Write-Host "[3/5] 提交..." -ForegroundColor Green
& git -c "user.name=$user" -c "user.email=$user@users.noreply.github.com" `
      commit -m "云计算与大数据课程大作业：基于云计算的学生消费数据分析与可视化" 2>&1 | Out-Null

Write-Host "[4/5] 设置远程地址..." -ForegroundColor Green
& git remote remove origin 2>$null
& git remote add origin "https://github.com/$user/$repo.git"

Write-Host "[5/5] 推送中（首次会弹出登录窗口，请用浏览器授权）..." -ForegroundColor Green
Write-Host ""
& git push -u origin main

Write-Host ""
if ($LASTEXITCODE -eq 0) {
    Write-Host "════════════════════════════════════════════════" -ForegroundColor Green
    Write-Host "  推送成功！" -ForegroundColor Green
    Write-Host ""
    Write-Host "  仓库地址: https://github.com/$user/$repo" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "  请把这个地址发给我，我填进报告附录 A 并勾选自查清单第 2 条。" -ForegroundColor Yellow
    Write-Host "════════════════════════════════════════════════" -ForegroundColor Green
} else {
    Write-Host "推送失败，退出码 $LASTEXITCODE" -ForegroundColor Red
    Write-Host "常见原因：" -ForegroundColor Yellow
    Write-Host "  - 仓库还没在网页上创建"
    Write-Host "  - 仓库名拼错"
    Write-Host "  - 登录授权被取消（重新运行本脚本即可）"
}
Write-Host ""
Read-Host "按回车关闭"
