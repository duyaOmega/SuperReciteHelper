# SuperReciteHelper

一个面向日常复习、背诵记忆和考试准备的智能刷题助手（**PyQt6 桌面端 + Pyodide 网页端**）。支持多种文档格式自动识别题型、答案与解析，通过改进的错题加权与掌握度衰减算法优先强化薄弱点，并提供多题库工作区、导入前诊断修复与跨端本地隐私运行体验。

- **当前版本**：`v6.0.1`
- **桌面端下载（Windows）**：前往 [GitHub Releases](https://github.com/duyaOmega/SuperReciteHelper/releases) 下载最新 `SuperReciteHelper_v6.0.1.exe` 及 `.sha256` 校验文件（由 GitHub Actions 自动构建发布）
- **网页端在线使用**：https://duyaomega.github.io/SuperReciteHelper/ （纯浏览器本地运行，零内置题库，电脑 / 平板 / 手机浏览器均可直接使用）
- **课程项目资料**：仓库保留原程设大作业报告 [`16-作业报告.pdf`](16-作业报告.pdf) 与演示录屏 [`16组-SuperReciteHelper-录屏演示.mp4`](16组-SuperReciteHelper-录屏演示.mp4)

---

## 0. 项目定位

`SuperReciteHelper` 的目标是把分散在不同文档里的题目自动提取、校验并整理为可持续重复练习的题库，帮助学习者聚焦薄弱知识点、减少格式整理成本，将**多格式题库解析、导入前预览修复、多题库工作区、智能刷题与考频统计**整合到同一套轻量工具中。

适用场景：
- 背诵型课程（如政治、思政、文史类课程）期末复习
- 专业课与计算机类客观题 / 代码题 / 简答题刷题训练
- 职业资格考试题库训练与错题本导出回顾

---

## 1. 核心功能一览（v6.0.0）

### 1.1 桌面端（PyQt6 多题库工作区）

- **多题库工作区与侧边栏**：启动直接进入主界面并自动恢复上次活跃题库（平滑迁移 v5.x 的最近打开记录）；可折叠左侧题库栏支持多科目题库快速切换、新建、重命名、追加合并与删除；支持文件直接**拖放导入**及**跨目录多文件批量合并**。
- **六种格式解析与样式线索识别**：支持 `.txt`、`.docx`、`.doc`（仅 Windows 本机已安装 Word 时通过 COM 读取）、`.md`（Markdown）、`.pdf`（基于 `pypdf`）及 `.json`（标准题库 JSON）。
  - `.docx` 采用纯 Python 标准库（`zipfile` + `xml.etree.ElementTree`）按文档顺序解析段落与表格，支持自动编号（`w:numPr`）以及红字、下划线、加粗、高亮等样式线索回退识别，并内置解压体积保护（防 zip-bomb）。
  - 自动提取题目解析（`解析：` / `答案解析：` / `详解：`），保留代码块多行排版，并修复嵌套小题号、独立 `答案：` 行截断、句中误切分、简答题误判填空、页脚污染选项等历史解析问题。
- **导入前预览、健康诊断与可选轻量 LLM 修复**：
  - 后台线程异步解析不卡顿界面，支持切换解析候选策略与一键开关重复题自动去重。
  - 内置 7 类异常诊断标签（缺少答案、缺少选项、仅 1 个选项、答案超出选项范围、题干过短、重复题、填空未挖空），可在预览表格中直接修题或删题并实时复检。
  - 可选配置任意 **OpenAI 兼容接口**（默认 DeepSeek `deepseek-chat`，基于 Python 标准库 `urllib` 实现，**无需安装 `openai` 等重型 SDK**），支持“一键 LLM 修复异常题”与整份复杂文档语义解析。
- **智能抽题引擎与多维练习模式**：
  - 支持单选、多选、判断、填空、简答五类题型，客观题支持 `A–Z` 最多 26 个选项；提交后自动锁定选项并展示解析。
  - 升级版 `PracticeSession` 加权抽题：综合错误率、未做题动态提权、**连对掌握度衰减**（修复旧版高错题永久锁死问题）以及单题与重复题组**防连抽冷却**。
  - 支持按练习范围（**全部 / 错题 / 未做**）、题型筛选，以及**加权随机 / 顺序浏览**模式切换。
  - 快捷键安全防误触：字母 `A–Z` 选选项、`Enter` 提交/下一题、`t`/`f` 主观题自评、`E` / `Ctrl+E` 编辑题目，严格忽略 `Ctrl`/`Alt`/`Meta` 组合键（不再劫持复制、查找等系统快捷键）。
- **现代化双主题与可调字号**：浅色 / 深色双主题一键切换并记住偏好（首次运行跟随系统，兼容 PyQt6 6.5–6.12+）；设置中心支持 `85%–150%` 字号实时预览缩放，刷题页支持 `Ctrl++` / `Ctrl+-` / `Ctrl+0` 快捷缩放与 1.65× 舒适行距。
- **升级版题库管理与考频统计**：总览指标卡、覆盖率/正确率进度条、分题型掌握度可视化条；支持全文检索、题型/状态筛选、多维排序、可滚动完整题面查看、跳转练习、**单题库级重置记录**（不影响其他科目），以及将错题集或筛选结果导出为 `.md` / `.txt` / `.json`。
- **应用内自动更新**：支持启动静默检查与设置页手动检查 GitHub Releases；Windows 打包版支持流式下载（实时进度、速度与取消）、SHA-256 完整性校验及退出后自动备份替换重启；支持配置自定义 GitHub 镜像前缀（如 `https://ghproxy.net/`）加速下载。

### 1.2 网页端（Pyodide · 纯浏览器本地运行）

- **零内置题库，纯本地隐私运行**：网页版不再内置任何个人默认题库；上传的 `.docx` / `.txt` / `.md` / `.json` 文件与粘贴文本均在浏览器本地通过 Pyodide 调用与桌面端同源的核心代码解析，**不向任何服务器上传题库数据**。
- **开箱体验示例**：欢迎页内置可随时载入的 **5 题全题型示例题库**（涵盖单选、多选、判断、填空、简答），方便零成本试用全部功能。
- **多题库持久化管理**：使用浏览器 `IndexedDB` 本地保存多个题库（支持切换、多文件追加合并、重命名、导出 JSON、删除）并自动恢复上次题库；作答记录与手动修改保存于浏览器本地，单题库重置互不干扰。
- **完整刷题与移动端优化**：内置导入预览与健康诊断、浏览器内编题/删题、筛选与顺序模式、统计与错题导出（`.md`/`.txt`/`.json`）、字号切换（`小 / 中 / 大`）、首屏无闪烁深浅主题、移动端响应式布局及无障碍（ARIA）键盘支持。

### 1.3 使用流程

#### 客观题作答流程

```text
下一题 → 显示题目与选项 → 点击或按键选择（A–Z） → 提交答案（Enter）
  │                                                      │
  │                                                      ├─ 自动判分并锁定选项
  │                                                      ├─ 高亮正确 / 错误项并显示解析
  │                                                      └─ 更新当前题库记录与掌握度
  └─ 下一题（Enter 或点击按钮）
```

#### 主观题作答流程

```text
下一题 → 显示题目（填空自动挖空） → 自行作答 → 显示参考答案与解析
  │                                                  │
  │                                                  └─ 用户自评（t 答对 / f 答错）
  │                                                          │
  │                                                          └─ 更新记录与进度
  └─ 下一题
```

### 1.4 题库格式建议

虽然 v6.0.0 已大幅增强对 Word 样式、表格与复杂排版的兼容能力，但为了获得最稳定的离线正则解析效果，仍建议：
- 题号清晰（如 `1.`、`1、`、`（1）`），客观题选项使用规范字母前缀（如 `A.`、`B.`、`C.`、`D.`）。
- 答案行使用 `答案：` / `参考答案：` / `正确答案：` 标识；如需附带解析可使用 `解析：` / `答案解析：` / `详解：`。
- 填空题保留明确挖空标识（如下划线 `____`、括号 `（ ）`）或使用 Word 下划线/红字样式标注答案。
- 遇到结构非常凌乱的文档时，可在导入预览窗口中利用诊断筛选定位异常题，手动微调或启用**可选 LLM 修复**快速整理。

---

## 2. 安装与运行方式

### 方式一：下载 Windows 打包版（推荐普通用户）

> 注：自 v6.0.0 起，仓库不再直接提交大型 `.exe` 二进制文件，所有正式安装包均通过 GitHub Actions 在干净的 `windows-latest` 环境中自动构建并发布。

1. 打开 [GitHub Releases](https://github.com/duyaOmega/SuperReciteHelper/releases) 页面。
2. 下载最新版本的 `SuperReciteHelper_v<版本号>.exe`（可对照同目录 `.sha256` 校验文件完整性）。
3. 双击运行即可使用，后续版本可直接在软件「设置 → 自动更新」中一键检测并升级。

macOS / Linux / 手机 / 平板用户可直接使用「方式三：网页版」，或在桌面系统通过「方式二：Python 源码」运行。

### 方式二：运行 Python 源码（推荐开发者 / 跨平台桌面用户）

1. 准备 **Python 3.10+** 环境。
2. 安装跨平台依赖（`pywin32` 仅在 Windows 下自动安装，Linux / macOS 自动跳过；无需 `python-docx` 或 `openai`）：

```bash
pip install -r requirements.txt
```

依赖说明：
- `PyQt6>=6.5`：桌面端图形界面依赖
- `pypdf>=4.0`：`.pdf` 文本提取依赖
- `pywin32`（仅 `win32`）：通过本机 Microsoft Word COM 读取旧版 `.doc` 文件（可选）

3. 启动桌面应用：

```bash
python main.py
# 也可直接传入题库文件路径导入：
# python main.py example/15期中选择.docx
```

### 方式三：网页版（免安装，全平台浏览器直接使用）

浏览器访问：https://duyaomega.github.io/SuperReciteHelper/

- 首次打开会从 CDN 加载约 10MB 的 Pyodide Python 运行时（带多 CDN 自动回退与浏览器缓存）。
- 拖放本地 `.docx` / `.txt` / `.md` / `.json` 文件（或点击“载入示例题库”）即可开始刷题，所有数据均保留在浏览器本地。

---

## 3. 开发者指南与 CI/CD 流水线

### 3.1 运行自动化测试

安装开发依赖（`pytest`、`pyinstaller`）：

```bash
pip install -e ".[dev]"
# 或：pip install pytest pyinstaller
```

运行完整测试套件（包含解析器、LLM 客户端、题库存储、抽题会话、自动更新、主题与打包、PyQt6 无头桌面 UI 及网页胶合层共 95 项测试）：

```bash
# Linux / macOS 无头环境（或 CI）：
QT_QPA_PLATFORM=offscreen python -m pytest -v

# Windows：
python -m pytest -v
```

### 3.2 同步网页端静态资源

网页端直接复用 `src/core/` 与 `src/ui/theme_tokens.py`（纯标准库、零 PyQt6 依赖）。修改核心模块或主题 token 后，运行以下命令重新生成 `web/pycore/*.py` 与 `web/theme.css`：

```bash
# 生成 / 同步 web/theme.css 与 web/pycore/*.py
python web/tools/build_assets.py

# CI 漂移校验（不同步时返回非零退出码）
python web/tools/build_assets.py --check
```

### 3.3 本地构建 Windows 单文件可执行程序

在 Windows 环境下安装 `requirements.txt` 与 `pyinstaller>=6.0` 后，执行：

```bash
python packaging/build_windows.py
```

脚本会读取 `src/version.py` 中的 `APP_VERSION` 并调用 `packaging/SuperReciteHelper.spec`（单文件无控制台窗口、嵌入 `assets/icon.ico`、裁剪未使用的 `QtWebEngine`/`Qt3D`/`QtMultimedia`/`QtSql`/`QtQml`/`QtQuick` 等重型模块），在 `dist/` 下产出：
- `SuperReciteHelper_v<APP_VERSION>.exe`
- `SuperReciteHelper_v<APP_VERSION>.exe.sha256`
- `update-manifest.json`

### 3.4 GitHub Actions 工作流

| 工作流文件 | 触发条件 | 核心职责 |
|---|---|---|
| `.github/workflows/ci.yml` | 任意分支 `push`；针对 `main` 的 `pull_request` | 在 Ubuntu 上安装 Python 3.12 与无头 Qt 依赖，校验 `web/tools/build_assets.py --check` 并运行完整 `pytest -v` 测试套件 |
| `.github/workflows/pages.yml` | `main` 分支修改 `web/**`、`src/core/**`、`src/ui/theme_tokens.py` 或工作流本身；支持手动 `workflow_dispatch` | 使用 Python 3.12 自动执行 `web/tools/build_assets.py` 同步静态资源，随后打包 `web/` 部署至 GitHub Pages |
| `.github/workflows/release.yml` | 推送 `v*` 标签；支持手动 `workflow_dispatch`（可选填 `tag`） | 三阶段流水线：① Ubuntu 测试与同步门禁 → ② `windows-latest` 运行 `packaging/build_windows.py` 产出 `.exe`/`.sha256`/`update-manifest.json` → ③ 校验 SHA-256 并自动创建/更新 GitHub Release |

---

## 4. 项目架构与数据存储

### 4.1 目录结构

```text
SuperReciteHelper/
├── main.py                         # PyQt6 桌面端启动入口（PyInstaller _MEIPASS 资源与图标加载）
├── assets/icon.ico                 # 应用图标
├── src/
│   ├── version.py                  # 版本号与仓库元数据单一真源（APP_VERSION = "6.0.1"）
│   ├── core/
│   │   ├── parser.py               # 纯标准库多格式解析引擎（.txt/.docx/.doc/.md/.pdf/.json）、诊断、去重与导出
│   │   ├── llm_parser.py           # 零外部 SDK 的 OpenAI 兼容 LLM 客户端（异常题修复 / 分块解析）
│   │   ├── question.py             # 题目数据结构标准化、选项与答案校验解析（支持 A–Z）
│   │   ├── question_bank.py        # 持久化存储抽象、原子读写、多题库工作区与便携备份包
│   │   ├── session.py              # PracticeSession 刷题状态机、衰减加权算法与冷却控制
│   │   └── updater.py              # GitHub Releases 更新检查、镜像前缀、SHA-256 校验与 Windows 自替换
│   ├── ui/
│   │   ├── theme_tokens.py         # 浅色/深色颜色 token、字号与间距定义（零 PyQt6 依赖，桌面/网页共用）
│   │   ├── theme.py                # PyQt6 主题应用、QSS 生成与字号缩放（兼容 Qt 6.5–6.12+）
│   │   ├── ui_pyqt.py              # 主窗口 QuizWindow（多题库侧边栏、欢迎页、刷题区、快捷键）
│   │   ├── ui_import_dialog.py     # 导入前预览、异常诊断与一键 LLM 修复弹窗
│   │   ├── ui_pyqt_dialogs.py      # 题库管理与考频统计、题目编辑、详情查看与手动修改管理弹窗
│   │   ├── ui_settings_dialog.py   # 外观/字号、自动更新与可选 LLM 设置弹窗
│   │   └── ui_update_dialog.py     # 发现新版本提示与流式下载更新弹窗
│   └── utils/common.py             # 懒加载用户数据/缓存目录辅助函数
├── web/
│   ├── index.html / app.js / app.css  # 网页端 UI、IndexedDB 多题库管理与交互逻辑
│   ├── py/web_glue.py              # Pyodide 胶合层（CallbackStorageBackend + PracticeSession JSON API）
│   ├── pycore/*.py & theme.css     # 由 web/tools/build_assets.py 自动同步生成的静态资源
│   └── tools/build_assets.py       # 网页静态资源同步与 --check 校验脚本
├── packaging/
│   ├── SuperReciteHelper.spec      # PyInstaller Windows 单文件打包配置
│   └── build_windows.py            # Windows 打包、SHA-256 与 update-manifest.json 生成脚本
├── tests/                          # pytest 自动化测试套件（95 项测试）
├── example/                        # 示例题库测试文件
└── .github/workflows/              # ci.yml / pages.yml / release.yml
```

### 4.2 数据存储说明

- **桌面端**：保存于系统用户应用数据目录（Windows 为 `%APPDATA%/SuperReciteHelper/`，Linux / macOS 为 `~/.local/share/SuperReciteHelper/`），采用原子写入并在 JSON 损坏时自动备份 `.corrupt`，完全兼容 v5.x 历史文件：
  - `error_record.json`：题目作答历史、错误次数、连对次数与最近作答时间
  - `question_edits.json`：手动编辑过的题目与答案覆盖记录
  - `app_state.json`：主题、字号缩放、最近活跃题库、自动更新与可选 LLM 配置
  - `workspaces.json` 与 `banks/<bank_id>.json`：多题库工作区元数据与题库内容
- **网页端**：题库数据持久化保存在浏览器 `IndexedDB` 中，作答记录、手动修改及主题/字号偏好保存在浏览器 `localStorage`（`srh_web_*`），与桌面端相互独立；可通过导出/导入 `.json` 题库在两端间迁移题库内容。

---

## 5. 界面预览与课程项目说明

以下为桌面端主要功能界面参考截图（历史版本截图保留，v6.0.0 在此基础上新增多题库侧边栏、导入预览诊断、设置中心与自动更新界面）：

![开始界面](figs/welcome.png)

![刷题界面](figs/exercise.png)

![数据统计界面](figs/stats.png)

![题面编辑界面](figs/edit.png)

> 本项目原为北京大学程设课程第 16 组大作业，仓库内完整保留 [`16-作业报告.pdf`](16-作业报告.pdf) 与 [`16组-SuperReciteHelper-录屏演示.mp4`](16组-SuperReciteHelper-录屏演示.mp4) 作为课程成果存档。

---

## 6. 开发历程

第一份代码由 @RavenX2007 和 ChatGPT 共同编写，最初面向个人政治课背诵场景；随后拓展为小组程设大作业，代码框架由 @RavenX2007 完成，UI 重构由 @jih484287-wq 完成，后续架构整理与维护拓展由 @GeorgeZhou 完成。

- **6.0.1（当前版本）**：
  - **界面流畅度大幅优化**：修复设置页拖动字号滑块时逐像素重建主窗口导致的卡顿（拖动期仅实时更新预览卡片，松手后一次性应用）；提交作答改为原地更新侧边栏进度（不再每次读盘重建侧边栏）；缓存组件与全局 QSS 模板并合并单帧重绘；消除每次作答同步 `os.fsync()` 导致的 Windows UI 停顿。
  - **字号缩放与阅读排版升级**：调优基础阅读字号并扩展缩放上限至 `85%–150%`，新增 `Ctrl++` / `Ctrl+-` / `Ctrl+0` 快捷缩放；为多行题干、参考答案与解析提供 1.65× 舒适行距；修复高缩放比例下侧边栏、顶栏长标题、输入框与表格行高截断问题，清除无效 QSS `opacity` 警告，并同步修复网页端解析区字号跟随缩放。
- **6.0.0**：
  - **架构与解析引擎全面升级**：修复 10 项正则/XML 解析缺陷；采用纯标准库 `.docx` 解析段落、表格、自动编号与样式线索，新增 `.md` / `.pdf` / `.json` 支持与 7 类导入健康诊断；重写零外部 SDK 依赖的 OpenAI 兼容 LLM 修复客户端（默认 DeepSeek）。
  - **桌面端多题库工作区与自动更新**：新增侧边栏多题库管理、拖放与多文件合并、异步导入预览诊断弹窗、升级版考频统计与错题导出、可调字号缩放、单题库级重置、应用内 GitHub Releases 自动检测/SHA-256 校验/Windows 自替换更新；移除已废弃的 Tkinter `src/ui/ui_main.py`。
  - **网页端重塑为纯本地隐私工具**：移除内置个人题库 `web/data/bank.json`，新增浏览器本地多格式导入、IndexedDB 多题库管理、5 题全题型演示题库、浏览器内编题与统计导出，修复 XSS/快捷键/FOUC/移动端适配与无障碍缺陷。
  - **工程化与自动化发布**：移除仓库中提交的旧 `.exe` 二进制文件，新增 `pyproject.toml`、PyInstaller 打包脚本、95 项 `pytest` 自动化测试及 GitHub Actions `CI / Pages / Release` 全流程。
- **5.3（2026-10-07）**：新增深色/浅色模式切换与记忆；上线初代基于 Pyodide 的 GitHub Pages 网页版。
- **5.2**：由 @GeorgeZhou 主导重组项目目录结构，探索 LLM 解析接口。
- **5.1**：由 @RavenX2007 进行解析修复与细节优化。
- **5.0.x**：由 @jih484287-wq 主导将桌面端 UI 从 Tkinter 重构为 PyQt6。
- **4.1.x**：优化抽题算法，动态提升未做新题抽取权重。
- **4.0.0**：将单文件脚本拆分为模块化多文件结构。
- **3.x**：支持多题型、表格参考答案、考频统计详情、手动修题、hash 错题记录与多文件导入。
- **1.x – 2.x**：初始版本，支持 `.txt` 简答、选择与判断题练习。
