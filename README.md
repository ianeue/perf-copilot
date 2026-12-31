# perf-copilot

纯手动触发的跨平台（Windows / macOS）本地绩效与工作日志助手。不做任何定时任务、不做后台常驻——想写绩效或补日志时双击 `点我启动助手.bat`（Windows）或 `点我启动助手.command`（macOS），或运行命令行即可，自动结合 **公司小程序考核表/考勤打卡 + 本地多仓库 Git 提交记录 + 手动补充笔记（`notes.md`）**，通过本地 AI CLI（支持 **agy / Cursor CLI / Codex CLI** 自由切换）生成结构化绩效草稿与每日工作日志 Excel。

## 核心特性

- **四种生成模式**：
  - `[1]` **当月绩效自评草稿（`review`）**：拉取当月已有考核目标 + 扫描当月本地 Git 提交 + 读取 `notes.md` → 生成逐项完成情况、支撑依据与建议自评。
  - `[2]` **下月绩效目标草稿（`plan`）**：拉取当月/历史考核表作为格式模板 + 扫描近期 Git 进展 + 读取 `notes.md` → 生成权重严格合计 100%、符合 SMART 原则的下月目标草稿。
  - `[3]` **一次性生成「当月自评 + 下月目标」（`both`）**：先生成当月自评，再将当月总结与遗留项自动衔接给下月目标规划。
  - `[4]` **生成/补写每日工作日志（`worklog`）**：结合个人考勤打卡时间（支持抓包接入小程序月度考勤接口，自动按 `08:40 / 17:30 / 半点加班` 规整）+ 本地 Git 提交 + 当月绩效目标与 `notes.md`，按「天 + 项目」策略生成每日拆解任务，导出对齐公司「工作日志表」的 `.xlsx` 及 `.md` / `.tsv` 预览。
- **三重安全红线**：
  1. **只存草稿，绝不提交审批**：代码层不含任何提交/审批方法，且写请求发送前强制校验 URL 路径不含 `submit`、`approve`、`confirm`、`publish`、`audit` 等高危关键词。
  2. **先预览，再二次确认**：每次生成均先在 `output/<YYYY-MM>/` 落盘 JSON 与 `preview.md`，在终端展示摘要，**必须人工输入 `y`** 才调用保存草稿接口；支持 `--dry-run` 只生成本地文件不发写请求。
  3. **鉴权完全隔离**：Token / Cookie / 附加 Header 全部存放在 `.env`（已加入 `.gitignore`），严禁写入 `config.yaml` 或源码。
- **跨平台 UTF-8 友好**：同时支持 Windows 与 macOS（Apple Silicon / Intel），启动脚本、抓包系统代理与证书管理、终端路径拖入及子进程编码均做双平台适配。

---

## 目录结构

```text
perf-copilot/
├── 点我启动助手.bat          # Windows 一键双击启动入口（支持创建桌面快捷方式）
├── 点我启动助手.command      # macOS（苹果笔记本）一键双击启动入口
├── config.yaml              # 仓库路径、Git作者过滤、AI CLI 引擎、API端点配置
├── notes.md                 # 手动补充池（非代码工作、下月重点方向，自动带入）
├── .env.example             # 敏感鉴权配置模板（复制为 .env 使用）
├── mock/                    # 抓包前的本地测试样本 JSON
├── output/                  # 每次生成的草稿归档（按 YYYY-MM 保存 .json 与 .md 预览）
├── src/
│   ├── config.py            # 配置加载、校验与安全持久化
│   ├── setup_wizard.py      # 首次交互式配置与登录向导（零手改配置文件）
│   ├── live_capture.py      # 内置微信小程序抓包录制控制器（自动托管系统代理与证书）
│   ├── mitm_addon.py        # mitmproxy 实时过滤录制插件（过滤静态与微信噪声）
│   ├── capture_importer.py  # 抓包结果自动解析与登录态导入器（.jsonl / .har）
│   ├── git_collector.py     # 多仓库 Git 提交记录提取器（本地单仓/多子仓/远程）
│   ├── api_client.py        # 小程序后端 API 适配层（mock / real 切换 + 安全护栏）
│   ├── attendance.py        # 考勤打卡数据获取、解析与日志起止时间规整
│   ├── worklog.py           # 每日工作日志排期、AI 拆解任务生成与多格式导出
│   ├── task_progress.py     # 终端实时任务步骤清单（checklist + 勾选状态）交互组件
│   ├── xlsx_writer.py       # 零依赖纯标准库 OOXML (.xlsx) Excel 导出器
│   ├── ai_runner.py         # 多 AI CLI（agy / Cursor / Codex）调用、安装与登录引导
│   ├── agy_runner.py        # agy CLI 兼容导出层
│   ├── prompt_builder.py    # 当月自评 & 下月目标提示词模板与 Markdown 预览渲染
│   └── main.py              # 交互式菜单 + CLI 参数入口
├── tests/                   # 单元测试与端到端冒烟测试
└── README.md
```

---

## 快速上手

### 1. 环境准备（Python 3.10+）

首次双击 **`点我启动助手.bat`**（Windows）或 **`点我启动助手.command`**（macOS）时会自动检测本机 Python 3.10+、创建 `.venv` 虚拟环境并安装 `requirements.txt` 依赖（默认源失败时会自动切换清华镜像源重试），通常无需手动安装。

> **macOS（苹果笔记本）首次运行提示**：
> - 若双击 `点我启动助手.command` 提示「无法打开/权限不足」，可右键点击该文件选 **「打开」**，或在终端进入项目目录执行一次 `chmod +x 点我启动助手.command && ./点我启动助手.command`。
> - 若本机尚未安装 Python 3.10+，推荐运行 `brew install python@3.12` 或从官网安装。

如需手动初始化或在纯命令行使用：

```powershell
# Windows (PowerShell)
python -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
```

```bash
# macOS / Linux
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

确认本机 `git` 可用；AI CLI 支持以下任一即可（未安装时工具内支持一键下载安装与账号登录）：
- **agy CLI**：`agy`
- **Cursor CLI**：`cursor-agent` / `agent`（注意区别于桌面编辑器 `cursor` 命令；工具内支持一键安装：Windows 用 `irm 'https://cursor.com/install?win32=true' | iex`，macOS 用 `curl https://cursor.com/install -fsS | bash`）
- **Codex CLI**：`codex`（工具内支持一键执行 `npm install -g @openai/codex`，缺少 Node.js 时 Windows 支持 winget / macOS 支持 Homebrew 自动安装）

### 2. 直接双击启动（首次运行自动引导交互配置与登录，无需手改文件）

- **Windows**：直接双击项目根目录的 **`点我启动助手.bat`**（可右键发送到桌面建快捷方式）
- **macOS**：直接双击项目根目录的 **`点我启动助手.command`**（首次若被系统安全拦截，右键 → 打开即可）
- **第一次点击尚未配置时**：自动弹出「首次使用配置与登录向导」，按提示 4 步完成：
  1. 添加代码仓库（支持把本地文件夹直接拖入窗口，自动识别单仓/多子仓父目录；也支持添加 HTTPS/SSH 远程仓库并隐藏输入账号密码）。
  2. 自动探测仓库中的提交作者，按编号勾选属于你自己的作者身份（多人协作精准过滤）。
  3. 自动扫描本机已安装的 AI CLI（`agy` / `Cursor CLI` / `Codex CLI`）并推荐选择；若所选引擎未安装，支持确认后一键下载安装并引导账号登录。
  4. 选择小程序模式（先用 Mock 体验，或配置 Real 真实后端与 Token/Cookie 登录态）。
- **配置完成后自动落盘**：非敏感配置保存到 `config.yaml`（标记 `configured: true`），账号密码/Token/Cookie 全部隔离保存到 `.env`，**后续每次双击直接进入主菜单生成绩效，无需再配置**。
- 后续随时可在主菜单选 **`[4]`**（或运行 `python -m src.main --setup`）增删仓库、切换 AI 引擎、测试连通性或更新登录态。

交互式一二级菜单：
- `[1]` **绩效管理**：当月绩效自评草稿 / 下月绩效目标草稿 / 一键连跑 / 切换考核月份 / 切换 Dry-Run
- `[2]` **工作日志**：整月工作日志 / 自定义跨月日期补写（导出对齐公司格式的 `.xlsx`）/ 切换极简或精炼风格
- `[3]` **小程序登录与抓包**：一键内置抓包录制（刷新 Token / 接入绩效与考勤接口）/ 导入 `.har/.jsonl` / 手动配置 Token
- `[4]` **系统设置**：脱敏总览 / 代码仓库与项目映射 / Git 作者配置与核对 / Git HTTPS 凭据 / AI CLI 引擎管理 / 重新初始化向导

#### 方式 B：命令行参数模式

```powershell
# 使用 mock 本地样本 + 仅本地预览（最安全的首次体验）
.venv\Scripts\python.exe -m src.main --mode review --month 2026-12 --mock --dry-run

# 临时指定使用 Codex CLI 或 Cursor CLI 生成下月目标草稿
.venv\Scripts\python.exe -m src.main --mode plan --month 2026-12 --mock --dry-run --provider codex
.venv\Scripts\python.exe -m src.main --mode plan --month 2026-12 --mock --dry-run --provider cursor

# 一次性生成当月自评 + 下月目标（确认 y 后模拟保存草稿）
.venv\Scripts\python.exe -m src.main --mode both --month 2026-12 --mock

# 接入真实小程序后端后运行
.venv\Scripts\python.exe -m src.main --mode review --real

# 补写指定月份或自定义日期范围的每日工作日志（导出 Excel + 预览）
.venv\Scripts\python.exe -m src.main --mode worklog --month 2026-12 --real
.venv\Scripts\python.exe -m src.main --mode worklog --start-date 2026-10-01 --end-date 2026-12-31 --real
```

---

## 同事拉取后的快速接入说明

项目模板 [`config.example.yaml`](config.example.yaml) 已预置公司小程序的 `base_url`、核心接口路径（列表查询 / 详情查询 / 保存下月目标草稿）以及公共协议头（`token` 请求头与 `IsAchWx` / `xweb_xhr` / `Referer`），**无需重新手配接口路径**：

1. 首次双击 `点我启动助手.bat`（Windows）或 `点我启动助手.command`（macOS），会自动创建虚拟环境、安装依赖、把 `config.example.yaml` 复制为本地 `config.yaml` 并弹出配置向导。
2. 只需填写你自己的代码仓库路径、勾选你的 Git 作者，并在登录步骤填入**你自己的小程序 `PERF_API_TOKEN`**（或者直接选主菜单 `[6]` 录制一次自动提取自己的 Token 到 `.env`）。
3. 也可手动复制 `.env.example` 为 `.env`，把 `PERF_API_TOKEN` 替换为自己的 Token 后直接运行。
4. 先加 `--dry-run --real` 验证拉取和生成是否正常，确认 `output/<YYYY-MM>/preview.md` 无误后再去掉 `--dry-run`，输入 `y` 保存草稿。
5. 说明：`save_review_draft`（当月自评写回草稿接口）暂未抓包对接，生成自评后可直接从 `output/<YYYY-MM>/preview.md` 复制粘贴进小程序，或后续用 `[6]` 录制接入。

---

## 运行测试

```powershell
.venv\Scripts\python.exe -m pytest -v
```
