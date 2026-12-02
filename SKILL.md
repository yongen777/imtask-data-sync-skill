---
name: imtask-data-sync
description: 为任意业务系统搭建定时取数、Excel 模板刷新、字段清洗映射，以及向 IMTask 数据源上传表格或动态图文，并注册 Windows 计划任务。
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

### 已有 Excel 模板时刷新工作簿

用 [通用配方示例](examples/excel_template_recipe.example.json) 配置现场工作簿。安装依赖用运行任务的同一个 Python。Windows 优先使用本机 Excel 和 pywin32，其他环境使用 LibreOffice Calc。可用 SOFFICE 环境变量指定 LibreOffice 可执行文件。

~~~powershell
python -m pip install "openpyxl>=3.1" pypdfium2 Pillow
python -m pip install pywin32
python scripts/refresh_excel_template.py --recipe 'C:\work\recipe.json' --raw 'C:\work\export_20270101_0900.xlsx' --template 'C:\work\template.xlsx' --output 'C:\work\refreshed.xlsx' --output-dir 'C:\work\exports'
~~~

- inject 指定原始工作表、目标工作表和表头起始单元格。expected_headers 省略时按目标表的现有表头校验。formula_columns 支持 A:P 或 A:C,F，种子公式取目标表头的下一行。脚本按新数据行数补公式和清理尾行。
- timestamp_cell 的 pattern 使用 Python 正则，从源文件名提取名为 timestamp 的捕获组。也可用 group 显式选组。input_format 和 output_format 使用 strptime 和 strftime 格式。
- rollover_sheet 可选。脚本把最近一次日期和公式种子保存在隐藏状态页，源文件日期推进时才滚存旧数据及计算结果。首次执行如已有数据，旧时间戳须能按 output_format 解析出含年份的日期，或在 inject 指定 rollover_initial_date。省略 --output 时，成功后替换 --template。另存时把上次产出的工作簿作为下一次的 --template。
- recalc.engine 默认 auto。可在配方里指定 excel 或 libreoffice，也可用 --engine 临时覆盖。没有可用引擎时退出。
- image_exports 逐项填写工作表、矩形范围和范围外的导语单元格。导语取重算结果，caption_format 可用 {timestamp} 和 {caption}。图片默认 240 DPI，配方或单张图可用 dpi 覆盖。manifest.json 的 images 数组为每张图提供 name、caption 和 image_path。
- clean_xlsx 可选，填写 sheets 和 output_xlsx，生成仅含所选页的纯值副本。imtask_csv 可选，填写 sheet、可选 range 或 header_row、columns 和 output_csv。columns 须提供手机号和姓名，可指向当前页表头，或用 {"mapping":"外部表头"} 指向外部 CSV/XLSX。mapping 填 path、key 和 source_key，XLSX 可加 sheet 和 header_row。映射缺失、键重复或手机号无效时终止。三个出口也可合并放在 exports 对象内。
- 输出图片、纯值表、CSV 及清单均写入 --output-dir。重算或导出失败时退出码为非零。自定义配方、真实报表和导出文件留在现场工作目录。

### 第 3 步：本地联调验证
1. 手动执行一次 `python run_<source_key>.py`，确认终端返回 `{"ok": true, "rows": N, "sha256": "..."}`。
2. 提示用户在 IMTask 后台查看「最近接入记录」或在测试时间验收单聊推送。

### 第 4 步：注册本机定时任务
用 `scripts/register_windows_task.ps1 -TaskName <任务名> -ScriptPath <采集脚本路径> -Time <HH:mm> -PythonExe <python.exe绝对路径>` 注册计划任务。`-PythonExe` 可省略，注册时会将当前可用的 `python` 解析为绝对路径。任务以采集脚本所在目录为工作目录，启用 `StartWhenAvailable`，同一任务已有实例在跑时跳过重叠触发。

### 分发

分发包只包含 `SKILL.md`、`双击配置令牌.bat`、`scripts/` 与 `examples/` 中的通用脚本和示例。现场生成的 `run_*.py`、`config_*.json`、`mapping_*.json`、`work/`、`logs/`、`__pycache__/`、令牌文件与浏览器登录目录均留在各自环境。
### 暂存动态媒体包

在 IMTask 普通通知模板中配置接收角色和发送时间，展开「自动数据源接入（动态媒体）」保存数据源键及媒体包有效时长。以下命令把清单和附件提交到 `/api/data-inbox/{source_key}/stage-media`。默认由定时任务或管理员点击「推送」触发投递。支持等待窗口的版本在到点没有可发送的新包时会等待，默认 15 分钟，可配置为 1–60 分钟。模板开启「新媒体包入库后自动推送」时，入库也可触发投递。

```powershell
python scripts/upload_to_imtask.py --base-url https://<业务主机> --source-key demo_notice --manifest "C:\路径\manifest.json"
```

Excel 引擎生成的 images 清单可以直接上传。混合媒体用 items 数组，每项包含 name、file_path，以及可选的 caption 和 kind。kind 默认 image，也支持 file 和 video。没有导语的附件可省略 caption。文件路径可以是绝对路径，也可以相对清单所在目录。

命令复用现有令牌查找顺序，即单源令牌、my.token、环境变量。后端使用模板所属分级管理员的个人令牌，或该数据源的独立令牌。图片上限为 9 MB、文件和视频单项上限为 10 MB，multipart 请求总大小上限为 20 MB。入库回执包含批次号、入库时间和内容摘要，可在模板配置里查看附件和投递状态。超期包会被拦截。同一模板的定时投递和入库自动投递共用内容指纹防重，管理员仍可在后台手动补发。含真实数据的配方和产物保存在本地工作目录。
