# 安装 lab-report 技能到 WorkBuddy
# 用法（在仓库根目录）：powershell -ExecutionPolicy Bypass -File .\install.ps1
# 做三件事：复制到技能目录 → 检查依赖 → 提示字体怎么放。不装任何东西、不改系统设置。

$ErrorActionPreference = "Stop"

$src = Split-Path -Parent $MyInvocation.MyCommand.Path
$skillDir = Join-Path $env:USERPROFILE ".workbuddy\skills\lab-report"

Write-Host "源目录：$src"
Write-Host "目标目录：$skillDir"

if (-not (Test-Path (Join-Path $src "SKILL.md"))) {
    Write-Host "当前目录里没有 SKILL.md，请在仓库根目录运行这个脚本。" -ForegroundColor Red
    exit 1
}

if (-not (Test-Path $skillDir)) {
    New-Item -ItemType Directory -Path $skillDir -Force | Out-Null
}

# 用 robocopy 复制：字体、语料、自测产物、缓存一律不复制（字体由用户自备）
$xd = @("字体", "corpus", "_t", "_t2", "_tp", "__pycache__", ".git", ".venv")
$rcopy = 0
& robocopy $src $skillDir /E /XD $xd /XF "*.pyc" "*.zip" /NFL /NDL /NJH /NJS | Out-Null
$rcopy = $LASTEXITCODE
# robocopy: 0–7 都是成功（1=有文件复制，3=有增有改…），≥8 才是真错误
if ($rcopy -ge 8) {
    Write-Host "复制失败（robocopy 退出码 $rcopy）。请手动把整个目录复制到：$skillDir" -ForegroundColor Red
    exit 1
}
Write-Host "代码已复制（robocopy 退出码 $rcopy）。"

Write-Host ""
Write-Host "== 环境检查 ==" -ForegroundColor Cyan

$py = Get-Command python -ErrorAction SilentlyContinue
if (-not $py) {
    Write-Host "没找到 python。请先安装 Python 3.10+ 并加入 PATH。" -ForegroundColor Red
    exit 1
}

$rc = 1
Push-Location $skillDir
try {
    python scripts\doctor.py
    $rc = $LASTEXITCODE
} finally {
    Pop-Location
}

Write-Host ""
Write-Host "== 手写体字体（需要你自己放，仓库里不带）==" -ForegroundColor Cyan
$fontDir = Join-Path $skillDir "engine\字体"
if (-not (Test-Path $fontDir)) {
    New-Item -ItemType Directory -Path $fontDir -Force | Out-Null
}
Write-Host "把这两个文件放进：$fontDir"
Write-Host "  李国夫手写体.ttf    中文手写主字体"
Write-Host "  手写_拉丁.ttf       拉丁字母（F / V / mV；用中文字体会被画成「千」「√」）"
Write-Host '也可以放任意目录，然后执行：setx ZG_FONT_DIR "D:\fonts"'
Write-Host "缺字体只影响 --handwrite（手写体 PDF），印刷稿 PDF / DOCX 不受影响。"

Write-Host ""
if ($rc -eq 0) {
    Write-Host "安装完成。回到对话里发一个「作业」就能开始。" -ForegroundColor Green
} else {
    Write-Host "代码已就位，但环境还缺东西——照上面 doctor 给的命令装好再回来。" -ForegroundColor Yellow
}
