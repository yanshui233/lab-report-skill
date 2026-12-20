# 跨 agent 宿主部署（Windows）

这个 skill 不依赖 WorkBuddy 的前端或私有接口：能力全在 `SKILL.md` + `scripts/` +
`engine/` 里，任何能读文件、执行本地命令、把 `SKILL.md` 当指令加载的 agent 都能用。
**只支持 Windows**（依赖 Word COM / PowerShell 导 PDF、更新目录域）。

---

## 1. 宿主 → 技能目录

| 宿主 | 用户级目录 | 项目级目录 | 说明 |
|---|---|---|---|
| WorkBuddy | `%USERPROFILE%\.workbuddy\skills\lab-report` | — | 默认目标 |
| Codex | `%USERPROFILE%\.codex\skills\lab-report` | — | 扫描 `SKILL.md` |
| dsh | `%USERPROFILE%\.dsh\skills\lab-report` | `<项目>\.dsh\skills\lab-report` | dsh 同时认 `.dsh/skills` 与 `.agents/skills`；同名时 `.dsh` 优先 |
| 通用 agents | `%USERPROFILE%\.agents\skills\lab-report` | `<项目>\.agents\skills\lab-report` | 任何扫描 `.agents/skills` 的宿主 |

> 目录约定来自各宿主实际的 skill 发现逻辑；换宿主版本后先跑
> `python scripts/doctor.py --host <名字>` 核对技能目录和引导文件是否存在。

## 2. 安装

**图形向导（推荐给普通用户）**：GitHub Releases 下载 `lab-report-setup.exe` 双击，
勾选宿主 → 自动复制 + 查环境；等价于 `install.ps1`。升级保留 `engine\字体` 与 `config.json`。

命令行 / 仓库方式：在仓库根目录执行（脚本只复制文件 + 跑 `doctor.py`，不装任何依赖）：

```powershell
# 单个宿主
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target workbuddy
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target codex
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target dsh
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target agents

# dsh / agents 装进某个项目（随项目目录走）
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target dsh -ProjectDir D:\my-project
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target agents -ProjectDir D:\my-project

# 一次装四个用户级目录
powershell -ExecutionPolicy Bypass -File .\install.ps1 -Target all

# 自定义位置（其它宿主 / 便携环境）
powershell -ExecutionPolicy Bypass -File .\install.ps1 -TargetDir D:\tools\lab-report
```

安装脚本会跳过 `字体/`、`corpus/`、`_t*/`、`_work/` 等目录——**字体不入库**，
每个宿主副本的字体目录是 `<技能目录>\engine\字体`；也可以只放一份，设一次环境变量共用：

```powershell
setx ZG_FONT_DIR "D:\fonts"
```

## 3. 装完怎么用

1. 在对应宿主里确认技能已被发现（或新开会话让它重扫技能目录）。
2. 发「作业」（或「帮我写实验报告」并附材料）。
3. Agent 按 `SKILL.md` 的三问收口 → 收料 → 跑脚本。

**调用路径规则**：`SKILL.md` 里的命令都写成 `python scripts/xxx.py`，默认当前目录是
**本 skill 根目录**（`SKILL.md` 所在目录）。宿主不会自动把 cwd 切过去时，agent 先：

```powershell
Set-Location "<技能目录>"     # 或 pushd "<技能目录>"
python scripts\doctor.py --host <宿主名>
```

或者用绝对路径 `python "<技能目录>\scripts\pipeline.py" ...`。除此之外不需要宿主提供
任何特殊 API / MCP / 插件。

## 4. 各宿主的差异与兜底

| 能力 | 需要的宿主能力 | 没有时怎么办 |
|---|---|---|
| 读 `SKILL.md` + 本地命令 | 所有目标宿主都有 | 无 |
| 读指导书/模板/Excel | 本地 Python 脚本 | 无 |
| 手写照片 OCR | 宿主的多模态识图能力（或 `engine/config.json` 配识图模型） | 让用户把照片数字录成 CSV；不要猜数、不要装 OCR |
| 公式/图表/排版/导 PDF | Windows + Python + Word/WPS（或 LibreOffice） | `doctor.py` 报缺什么；只给 docx 也能交 |
| 模拟手写 PDF | `reportlab` + 用户自备字体 | 不影响印刷稿；缺字体只跳过 `--handwrite` |

**不依赖的东西**：WorkBuddy 的 UI 面板、斜杠命令、会话存储、hook。关键词「作业」只是
写进 `SKILL.md` 的行为约定，任何 agent 读到都会照做。

## 5. 排障

```powershell
# 在某个宿主副本里
python scripts\doctor.py --host dsh
python scripts\doctor.py --host codex --json
python scripts\doctor.py --host dsh --project-dir D:\my-project
```

- 报「还没安装」：用 `install.ps1 -Target ...` 装到对应目录。
- 报缺依赖/缺字体：按 `doctor.py` 打出来的命令交给用户执行，**agent 不自己 pip install**。
- 装完另一个宿主没变化：确认那个宿主扫描的是上表目录；dsh 可改装到项目级
  `.dsh/skills` 并确认项目已打开。
