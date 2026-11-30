---
name: imtask-data-sync
description: 为任意业务系统搭建确定性定时取数、表格清洗映射并上传至 IMTask 统一数据接入工作区（/api/data-inbox/{source_key}/upload），并注册 Windows 计划任务。
---

# IMTask 跨机自动取数与数据接入 Skill

## 核心原则
1. **AI 负责搭建与修复，确定性脚本负责每天准点跑**：不要让大模型每天定时去盲点网页；本 Skill 引导你为每个数据源生成一个可独立运行的确定性 Python 任务脚本，并交给 Windows 任务计划程序定时执行。
2. **绝不明文硬编码密码或上传令牌**：IMTask 上传令牌使用用户目录中的独立令牌文件或环境变量 `IMT_DATA_INBOX_TOKEN`。需要登录的网页系统优先复用独立浏览器 Profile，不将员工账号密码写死在代码里。
3. **强制清洗校验后再上传**：所有原始导表必须经过 `scripts/normalize_table.py` 清洗表头、手机号与空行/合计行，再调用 `scripts/upload_to_imtask.py` 原子上传。

## 标准执行步骤（SOP）

### 第 1 步：向用户确认 4 项输入
1. **目标系统与取数方式**（按稳定性优先顺序询问）：
   - 方式 A：定时邮件附件（系统能定期发报表附件时优先）
   - 方式 B：固定导出 URL / 登录态接口直下（系统有稳定导出入口时使用）
   - 方式 C：Playwright 浏览器自动化（网页可稳定点击导出时使用，优先复用本机 Edge `channel="msedge"` 和独立持久化 `user_data_dir`）
   - 方式 D（万能保底）：本地文件夹 / 内网共享盘定时读取（桌面客户端、强验证码系统或人工整理的报表，先保存到约定目录，再调用 `scripts/fetch_from_folder.py`）
2. **IMTask 接入信息与令牌自动检查、首次免命令写入**：确认服务地址（如 `http://<业务主机>:9020`）和数据源键 `source_key`。
   - 先检查 `%LOCALAPPDATA%\IMTaskDataInbox\my.token`（非 Windows 为 `~/.imtask_data_inbox/my.token`）。已有个人令牌时直接复用，名下新绑定的数据源无需配置新令牌。若只有旧的 `<source_key>.token`，该数据源仍可直接复用旧令牌。
   - 首次配置时，请用户在 IMTask 管理后台「我的个人上传令牌」生成令牌，随后双击 Skill 根目录的 `双击配置令牌.bat`。数据源键直接按回车，粘贴令牌后再按回车。令牌输入不回显，只需配置一次。
   - 若用户已在对话粘贴个人令牌，用 `python scripts/save_token.py --personal --token-stdin` 通过受保护的标准输入保存。已有单源独立令牌改用 `python scripts/save_token.py --source-key <key> --token-stdin`。命令文本和参数中禁止包含令牌，反馈只报告脱敏前缀、长度和保存路径。
   - 严禁将明文令牌写入 Skill 目录内文件、生成的采集脚本或日志。分发 Skill 时只带配置流程和工具，令牌文件保留在各自的用户目录。
3. **字段映射关系**：IMTask 变量模板需要的目标列名（如 `手机号`、`姓名`、`测试值`）分别对应原表的哪一列。
4. **定时节奏**：建议比 IMTask 模板推送时间提前 **10–15 分钟**。

### 第 2 步：生成字段映射与确定性采集脚本
1. 参考 `examples/mock_portal_mapping.json` 生成该数据源专属的 `mapping_<source_key>.json`。
2. 生成确定性执行脚本 `run_<source_key>.py`，按顺序执行三步并写日志到 `logs/<source_key>.log`。方式 C 由下方模板管理临时表格，其余方式可按下列命名处理：
   - **抓取原始报表**到 `work/<source_key>_raw.csv`（或 `.xlsx`）；
   - 调用 `python scripts/normalize_table.py --input work/<source_key>_raw.csv --mapping mapping_<source_key>.json --output work/<source_key>_clean.csv` 清洗映射；
   - 调用 `python scripts/upload_to_imtask.py --base-url ... --source-key ... --file work/<source_key>_clean.csv` 完成上传。脚本依次使用数据源独立文件 `<source_key>.token`、个人令牌文件 `my.token`、环境变量 `IMT_DATA_INBOX_TOKEN`。已有独立文件时优先沿用；需要指定其他文件时可显式传入 `--token-file`。

#### 方式 C 网页导出

搭建时使用 Playwright MCP 探路，核对报表页、登录重定向或登录表单、下载动作。优先用按钮或链接的角色与可访问名称定位。将已验证的步骤固化为确定性 Python 脚本，日常计划任务只执行脚本，禁止调用大模型或 MCP。

用同一个 Python 安装 `playwright`（`pip install playwright`）。模板使用本机已安装的 Microsoft Edge（`channel="msedge"`），无需下载 Chromium 内核。清洗 XLSX 时还需要 `openpyxl`。

```powershell
python examples/playwright_export_template.py --source-key demo_reports --report-url 'https://reports.example.com/daily' --login-only
python examples/playwright_export_template.py --source-key demo_reports --report-url 'https://reports.example.com/daily' --export-name '导出报表' --mapping 'examples/mock_portal_mapping.json' --base-url 'https://imtask.example.com'
```

- 首次运行或登录过期时加 `--login-only`，在有头 Edge 窗口人工登录，回到终端按回车留态。登录目录为 `%LOCALAPPDATA%\IMTaskBrowserProfile\<source_key>`，每个数据源单独使用。可用 `--login-url` 指定登录入口、`--login-url-pattern` 匹配站点的登录重定向，或用 `--login-selector` 识别登录表单。
- 默认无头后台运行，取得下载后先清洗再上传。导出按钮用 `--export-name`；链接等控件可配合 `--export-role`；没有稳定语义定位时才用 `--export-selector`。将实测参数固定在 `run_<source_key>.py` 中，由计划任务运行。
- 登录目录为独占。同一个数据源续登前，先确保上一轮已结束，并关闭占用该目录的 Edge 窗口。页面改版时按失败环节核对，使用 MCP 重新探明页面与下载动作，更新定位参数或确定性脚本，手动联调通过后再恢复定时运行。

#### 方式 D 取数

在 `run_<source_key>.py` 的抓取步骤调用：

```powershell
python scripts/fetch_from_folder.py --watch-dir '\\server\share\每日报表' --pattern '*.xlsx' --output 'work/报表_raw.xlsx' --state-file 'work/报表_pending.json'
```

脚本只扫描目录当前这一层，挑选最新且静默 1.5 秒的 CSV 或 XLSX。根据报表格式成对设置 `--pattern` 和 `--output` 的后缀，便于清洗脚本正确识别格式。收到 `ok: true, skipped: true` 时记录原因并正常退出，跳过清洗和上传。若使用 Windows 计划任务，其运行账号须能访问共享盘的 UNC 路径。

`--state-file` 在抓取成功时写入哈希。生成采集脚本时，每轮用上一轮上传成功的状态初始化待确认状态文件，再把它传给抓取脚本。只有上传接口返回 `ok: true` 时，才把待确认状态替换为正式状态，上传失败时保留上一轮状态以便重试。独立抓取可通过 `--archive-dir` 在复制成功后归档原表。若归档要等上传成功，先保留原表，再在上传确认后根据抓取结果中的 `source` 归档。

### 第 3 步：本地联调验证
1. 手动执行一次 `python run_<source_key>.py`，确认终端返回 `{"ok": true, "rows": N, "sha256": "..."}`。
2. 提示用户在 IMTask 后台查看「最近接入记录」或在测试时间验收单聊推送。

### 第 4 步：注册本机定时任务
用 `scripts/register_windows_task.ps1 -TaskName <任务名> -ScriptPath <采集脚本路径> -Time <HH:mm> -PythonExe <python.exe绝对路径>` 注册计划任务。`-PythonExe` 可省略，注册时会将当前可用的 `python` 解析为绝对路径。任务以采集脚本所在目录为工作目录，启用 `StartWhenAvailable`，同一任务已有实例在跑时跳过重叠触发。

### 分发

分发包只包含 `SKILL.md`、`双击配置令牌.bat`、`scripts/` 与 `examples/` 中的通用脚本和示例。现场生成的 `run_*.py`、`config_*.json`、`mapping_*.json`、`work/`、`logs/`、`__pycache__/`、令牌文件与浏览器登录目录均留在各自环境。
