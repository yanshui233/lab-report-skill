# 安装 lab-report 技能到不同 agent 宿主（Windows）
# 用法（在仓库根目录）：
#   powershell -ExecutionPolicy Bypass -File .\install.ps1                     # 默认 WorkBuddy
#   powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target codex
#   powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target dsh -ProjectDir D:\my-project
#   powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target all
#   powershell -ExecutionPolicy Bypass -File .\install.ps1 -TargetDir D:\custom\lab-report
# 做三件事：复制到技能目录 → 检查依赖 → 提示字体怎么放。不装任何东西、不改系统设置。

param(
    [ValidateSet("workbuddy", "codex", "dsh", "agents", "all")]
    [string]$Target = "workbuddy",
    [string]$ProjectDir = "",
    [string]$TargetDir = ""
)

$ErrorActionPreference = "Stop"

$src = Split-Path -Parent $MyInvocation.MyCommand.Path

if (-not (Test-Path (Join-Path $src "SKILL.md"))) {
    Write-Host "当前目录里没有 SKILL.md，请在仓库根目录运行这个脚本。" -ForegroundColor Red
    exit 1
}

if ($ProjectDir -and -not (Test-Path $ProjectDir)) {
    Write-Host "项目目录不存在：$ProjectDir" -ForegroundColor Red
    exit 1
}

function Get-SkillDir([string]$t) {
    switch ($t) {
        "workbuddy" {
            return (Join-Path $env:USERPROFILE ".workbuddy\skills\lab-report")
        }
        "codex" {
            return (Join-Path $env:USERPROFILE ".codex\skills\lab-report")
        }
        "dsh" {
            if ($ProjectDir) {
                return (Join-Path $ProjectDir ".dsh\skills\lab-report")
            }
            return (Join-Path $env:USERPROFILE ".dsh\skills\lab-report")
        }
        "agents" {
            if ($ProjectDir) {
                return (Join-Path $ProjectDir ".agents\skills\lab-report")
            }
            return (Join-Path $env:USERPROFILE ".agents\skills\lab-report")
        }
    }
    return ""
}

function Copy-Skill([string]$from, [string]$dest) {
    $fromFull = [IO.Path]::GetFullPath($from).TrimEnd('\')
    $destFull = [IO.Path]::GetFullPath($dest).TrimEnd('\')
    if ($fromFull -ieq $destFull) {
        Write-Host "源目录与目标相同，跳过复制：$destFull"
        return $true
    }
    if (-not (Test-Path $destFull)) {
        New-Item -ItemType Directory -Path $destFull -Force | Out-Null
    }
    # 字体、语料、自测产物、缓存不复制（字体由用户自备）
    # 注意：/XD 的相对名字只匹配源根目录，engine\字体 必须写完整相对路径
    $relXd = @("字体", "engine\字体", "installer", "corpus", "_t", "_t2", "_tp",
               "_work", "_figures", "dist", "build", ".git", ".venv",
               "__pycache__", "engine\__pycache__", "engine\core\__pycache__",
               "scripts\__pycache__", "tests\__pycache__")
    $xd = @()
    foreach ($rel in $relXd) {
        $p = Join-Path $fromFull $rel
        if (Test-Path $p) { $xd += $p }
    }
    $rcArgs = @($fromFull, $destFull, "/E", "/XF", "*.pyc", "*.zip", "*.bak*",
                "/NFL", "/NDL", "/NJH", "/NJS")
    if ($xd.Count -gt 0) {
        $rcArgs += @("/XD") + $xd
    }
    # robocopy 某些版本对 /XD 仍会建出空目录；记录复制前不存在的排除目录，
    # 复制后只清掉这次新建的空壳，不碰目标里原有的字体/语料
    $fresh = @()
    foreach ($rel in $relXd) {
        $dst = Join-Path $destFull $rel
        if (-not (Test-Path $dst)) { $fresh += $rel }
    }
    & robocopy @rcArgs | Out-Null
    $rc = $LASTEXITCODE
    if ($rc -lt 8) {
        foreach ($rel in $fresh) {
            $dst = Join-Path $destFull $rel
            if (Test-Path $dst) {
                Remove-Item -LiteralPath $dst -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
        Get-ChildItem -LiteralPath $destFull -Directory -Recurse -Filter "__pycache__" -ErrorAction SilentlyContinue |
            Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
    }
    # robocopy: 0–7 都是成功（1=有文件复制，3=有增有改…），≥8 才是真错误
    if ($rc -ge 8) {
        Write-Host "复制失败（robocopy 退出码 $rc）。请手动把整个目录复制到：$destFull" -ForegroundColor Red
        return $false
    }
    Write-Host "已复制到：$destFull（robocopy 退出码 $rc）"
    return $true
}

$installed = @()
if ($TargetDir) {
    $installed += [PSCustomObject]@{ Name = "custom"; Dir = [IO.Path]::GetFullPath($TargetDir) }
} elseif ($Target -eq "all") {
    foreach ($t in @("workbuddy", "codex", "dsh", "agents")) {
        $installed += [PSCustomObject]@{ Name = $t; Dir = (Get-SkillDir $t) }
    }
} else {
    $installed += [PSCustomObject]@{ Name = $Target; Dir = (Get-SkillDir $Target) }
}

Write-Host "源目录：$src"
foreach ($item in $installed) {
    if (-not (Copy-Skill $src $item.Dir)) {
        exit 1
    }
}

$first = $installed[0]

Write-Host ""
Write-Host "== 环境检查 ==" -ForegroundColor Cyan

$py = Get-Command python -ErrorAction SilentlyContinue
if (-not $py) {
    Write-Host "没找到 python。请先安装 Python 3.10+ 并加入 PATH。" -ForegroundColor Red
    exit 1
}

$rc = 1
Push-Location $first.Dir
try {
    if ($first.Name -eq "custom") {
        & python scripts\doctor.py
    } else {
        & python scripts\doctor.py --host $first.Name
    }
    $rc = $LASTEXITCODE
} finally {
    Pop-Location
}

Write-Host ""
Write-Host "== 手写体字体（需要你自己放，仓库里不带）==" -ForegroundColor Cyan
$fontDir = Join-Path $first.Dir "engine\字体"
if (-not (Test-Path $fontDir)) {
    New-Item -ItemType Directory -Path $fontDir -Force | Out-Null
}
Write-Host "把这两个文件放进：$fontDir"
Write-Host "  李国夫手写体.ttf    中文手写主字体"
Write-Host "  手写_拉丁.ttf       拉丁字母（F / V / mV；用中文字体会被画成「千」「√」）"
Write-Host '也可以放任意目录，然后执行：setx ZG_FONT_DIR "D:\fonts"'
if ($installed.Count -gt 1) {
    Write-Host "其他宿主副本各自的字体目录（或者共用上面的 ZG_FONT_DIR）："
    foreach ($item in $installed) {
        Write-Host "  $($item.Name)：$(Join-Path $item.Dir 'engine\字体')"
    }
}
Write-Host "缺字体只影响 --handwrite（手写体 PDF），印刷稿 PDF / DOCX 不受影响。"

Write-Host ""
if ($rc -eq 0) {
    Write-Host "安装完成。在对应宿主里发一个「作业」就能开始。" -ForegroundColor Green
} else {
    Write-Host "代码已就位，但环境还缺东西——照上面 doctor 给的命令装好再回来。" -ForegroundColor Yellow
}
