---
name: outlook-application-mailer
description: 用本机 Outlook(COM) 从用户邮箱里按关键词定位原始资源申请邮件，把「原邮件发件人」识别为申请人，再按申请类别模板生成中转申请邮件。普通类别按既定规则保留/裁切原正文和附件；PUSH申请+物料同步则按最新已发送成品重建六列表格，并从原邮件 ZIP 中提取 PUSH 大图和 icon，不带原 ZIP、签名图或历史图片。默认只预览或落成 Outlook 草稿，由用户自己点发送；并能基于用户自己的已发送/草稿/收件箱判断某封申请「已处理 / 未处理」。覆盖搜索优化申请、搜索banner申请、特殊资源申请、移动端noti申请、物料同步、PUSH申请+物料同步、月度代金券预算统计、月度退款核减邮件；搜索优化（含日常、季度批量）、PUSH申请+物料同步、月度代金券预算统计与月度退款核减邮件已定稿。当用户说出上述申请类型关键词，并要求"去我邮箱找到那封邮件、编辑成申请邮件/草稿"时使用。
---

# Outlook 申请邮件中转助手

把「游戏运营发来的原始申请邮件」转成「发给配置方、抄送管理层与申请人」的中转申请邮件。
全部数据取自用户自己的 Outlook 邮箱，不依赖任何外部 CLI。

## 前置条件

1. **本机 Outlook 必须处于运行状态**（不能只装不用）。脚本用 `GetActiveObject` 附着到已有实例；若 Outlook 未运行，脚本会新起一个实例，进程退出后 COM 连接会失效，后续调用报 `RPC 服务器无法使用 (-2147023174)`。遇到该报错先让用户打开 Outlook 再重试。
2. Python + pywin32 已安装：`%USERPROFILE%\AppData\Local\Programs\Python\Python312\python.exe`。
3. 邮箱账号 `self@example.com`（Exchange）已登录。

脚本路径：

```
%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\outlook_app_mail.py
```

调用方式（PowerShell）：

```powershell
& "%USERPROFILE%\AppData\Local\Programs\Python\Python312\python.exe" `
  "%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\outlook_app_mail.py" <子命令> ...
```

## 铁律

- **默认只落草稿，绝不替用户点发送。** 标准交付物是 Outlook 草稿箱里的一封待发邮件，用户自己确认后手动点发送。`--mode send` 虽存在，但只应在用户当次明确说"直接发"时才用。
- **先预览再落草稿。** 先用 `--mode preview` 把完整内容给用户看，确认无误后再 `--mode draft`。
- **申请人地址必须展示、且不靠猜。** 预览里要写明申请人姓名和邮箱。脚本**不会**自动采用启发式推断的地址；解析不到时**直接问用户要**（常见原因：该同事已离职，如 `user-11`）。
- **`warnings` 非空不得发送。** `send` 模式会自动拦截；出现 warning 时应停下来问用户，而不是硬发。
- 不确定用户指的是哪封原邮件时，把 `find` 的候选列表列给用户挑，不要自己猜。
- **草稿/删除操作会影响用户真实邮箱。调试或清理时只按精确主题匹配删除，绝不用索引遍历删除**（曾因索引遍历误删用户真实草稿）。

## 已处理 / 未处理 判定

邮箱里有历史邮件，同类型申请会反复出现。判断"这封申请到底发了没发"，**完全依据用户自己邮箱的现状**，不依赖脚本内部状态：

| status | 判定依据 | 含义 |
|---|---|---|
| `已转发` | 已发送文件夹里有同主题、非回复邮件，且脚本来源标识精确匹配，或活动时间**晚于本封原邮件收到时间** | 已经转给配置方了，别再发 |
| `草稿待发` | 草稿箱里有同主题、非回复邮件，且来源标识精确匹配，或最后修改时间晚于本封原邮件收到时间 | 之前生成了草稿但还没发 |
| `已有回复` | 收件箱里有本封核心主题的 `回复:/Re:` 邮件，且收到时间晚于本封原邮件 | 已经转发过并收到对方回复 |
| `未处理` | 以上都没有 | 还没流转，可以生成 |

优先级：`已转发` > `已有回复` > `草稿待发` > `未处理`。

草稿创建时会写入 `CodexSourceKey / CodexSourceReceived / CodexSourceCategory` 自定义属性，后续优先按来源标识去重。旧草稿没有标识时，必须同时满足“主题核心一致 + 时间晚于原申请收到时间”，因此同名历史申请不会被误认为本封已处理。

`find` / `who` / `show` 都会带 `status`；`status_detail` 里给出命中的具体邮件（主题/时间/收件人）。核心主题越具体越准；泛主题仍需人工看 `status_detail`。

## 日常搜索优化巡查

适用于日常“搜索词/联想词优化”申请（不是搜索 banner、季度批量或异常申请）。支持两种入口：

1. **用户下指令**：说出「巡查搜索优化 / 日常搜索优化申请」时，运行下面的 `patrol`。
2. **每日自动**：每天自动巡查最新一封；有新申请时只生成草稿并通知用户检查。无新申请、已有草稿或已发送时保持安静。

```powershell
$py = "%USERPROFILE%\AppData\Local\Programs\Python\Python312\python.exe"
$s  = "%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\outlook_app_mail.py"

# 只看最新候选及处理状态
& $py $s patrol --mode status --lookback-days 30

# 只预览，不创建邮件
& $py $s patrol --mode preview --lookback-days 30

# 预检无告警后保存草稿；绝不发送
& $py $s patrol --mode draft --lookback-days 30
```

巡查规则：

- 递归搜索收件箱子文件夹，按收到时间取最新一封；排除 `banner / 季度 / 年度 / 异常 / 汇总 / 回复 / 转发` 主题。
- 申请人取原邮件发件人；解析不出时停止落草稿并通知用户补地址，不能用疑似离职地址猜测。
- 草稿前先跑只读预检。申请人地址、收件人解析、正文裁切等任一 `warnings` 非空时不保存草稿，状态为 `needs_attention`。
- 正文只保留搜索词/联想词优化章节，删除原称呼后加「Contact-03好，」，再加固定开头、HTML 表格和用户签名。
- 合并邮件里的 banner 图片（`.png/.jpg/.jpeg/.gif/.bmp/.webp`）不随日常搜索优化草稿携带；非图片附件仍按原附件策略携带。
- **自动附上本次申请的导入模板**：从正文里 `词/设备类型/应用类型/应用包名/应用名称/内容顺序/开始时间/结束时间` 表格生成 `搜索词和联想词导入模板-移动端.xls`（sheet：`导入模板`/`导入字段类型说明`/`Sheet3`），随草稿一并挂上；原邮件里若已有同名附件则不重复携带。
- 表内日期异常（如结束时间早于开始时间）只记入 `attachment_notes` 提醒人工核对，**不阻断草稿**；表格缺失/无法解析才作为 `warnings` 停止落草稿。
- 同一来源已有草稿时返回 `draft_pending`，已发送时返回 `already_sent`，均不重复创建。
- **只创建草稿，不调用发送。**

## 标准流程

### 第 1 步：定位原邮件

用户给的关键词通常是游戏名（如 `Game-B`）或申请类型。先用**收件箱**搜：

```powershell
... outlook_app_mail.py find -k "移动端搜索优化申请"
```

- 默认只搜 `收件箱`（最省时）。找不到再用 `--scope all`（收件箱+已发送+草稿）。
- 关键词越具体越好。优先用**主题里的特征串**，例如 `移动端搜索优化申请`；只用游戏名单独搜会命中大量正文，噪声很大。
- 返回的 JSON 每项有 `ref`、`received`、`sender`、`subject`、`is_reply`、`status`、`attachments`。结果写入缓存文件，后续 `--ref N` 引用。
- **命中多封时**：挑出 `is_reply=false`、`sender` 是游戏运营（申请提出人）、主题像原始申请、且带附件的那些，列给用户确认。`status` 已经标好，可直接告诉用户哪些处理过。
- 状态判定默认只对前 8 条做（提速）；需要全部判定用 `--status-max 0`，不需要判定用 `--no-status`。

### 第 2 步：核对申请人

```powershell
... outlook_app_mail.py who --ref 2
```

返回 `{applicant:{name,email,source,confidence,hints,alternates}, status}`。

`source` 含义：

| source | 含义 | confidence |
|---|---|---|
| `sender-smtp` | 直接从邮件发件人属性取到 SMTP | high |
| `applicants.json` | 命中本地申请人地址表 | high |
| （空 + `hints`） | 解析不到；`hints` 只是从正文里捞到的**线索**，供参考 | none |

**背景**：本组织（Company）邮箱命名规律是 `姓 + 名2`，例如 `Contact-11` → `user-11@example.com`、`Contact-03` → `user-03@example.com`。跨租户/外部发件人在邮件属性里只留 Exchange DN（拿不到 SMTP），脚本只能扫该发件人近期邮件正文里的 `@example.com` 地址作为**线索**。

处理方式：

- `confidence: high` → 直接用。
- **解析不到（`email` 为空）→ 停下来直接问用户要地址。** 把 `hints` 作为"我猜可能是这些"一并给用户看，**但绝不自动采用**。典型情况是该同事已离职（如 `user-11`），此时线索大概率是错的。
- 用户给了地址后，用 `--sender-email <地址> --save-applicant` 落库，下次就是 high 置信。

### 第 3 步：预览

```powershell
... outlook_app_mail.py relay -c search-optimization --ref 2 --mode preview
```

- `-c/--category`：类别 key，见 [references/categories.md](references/categories.md)。
- **称呼默认就是「Contact-03好，」**（该类别的 `default_greeting`），不用每次加参数；要换人或关掉用 `--greeting <名字>` / `--no-greeting`。
- `--body-format auto`（默认）：原邮件带表格就保留 HTML 表格，否则用纯文本。**这类申请邮件基本都带表格，保持 HTML 保真。**
- 附件默认原样携带并跳过 `image.png` / `Outlook-*.png` 这类签名内嵌图；搜索优化合并邮件的 banner 图片也会按类别规则排除，非图片附件仍携带。确需保留内嵌图用 `--keep-inline`。
- 脚本用 `%TEMP%` 下的临时目录把原附件导出再挂到新邮件上，不改动原邮件。

把预览里的这几项完整呈现给用户：**主题、收件人、抄送、附件（含被跳过的）、正文（或正文摘要）、申请人及置信度、warnings**。

### 第 4 步：落草稿，用户自己发送

用户确认预览无误后，生成草稿：

```powershell
... outlook_app_mail.py relay -c search-optimization --ref 2 --mode draft
```

草稿出现在 Outlook 草稿箱，**由用户自己打开检查并点发送**。不要用 `--mode send`，除非用户当次明确说"直接发我"。

## 搜索优化季度批量申请

搜索优化除了单封邮件中转，还有独立的季度批量工作流。脚本：

```text
%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\quarterly_search_opt.py
```

### 触发与统一周期

- 数据源 1：飞书 Wiki `{FEISHU_WIKI_NODE_TOKEN_B}` 的 `{FEISHU_SHEET_ID_B}`「申请记录」。
- 数据源 2：同一 Spreadsheet 的 `{FEISHU_SHEET_ID_A}`「关键字需求」/需求总表。
- 读取 `{FEISHU_SHEET_ID_B}` 中最新的有效申请日期，按“最后申请日 +3 个自然月”计算到期日。
- 到期后，统一周期 = `到期日 ～ 到期日 +3 个自然月`。**所有需求行共用这一组开始/结束时间**，不沿用需求表里的旧日期。
- 例：最后申请日 `2026/10/27` → 到期日 `2027/1/27`，本次统一周期 `2027/1/27 ～ 2027/4/27`。
- `generate --mode status` 只读申请记录并判断是否到期，不读需求表、不创建 Outlook 邮件。
- 已配置 Codex heartbeat `automation-2`：每月 1 日、15 日 09:00 静默检查；未到期不通知，到期后自动预览并只创建 Outlook 草稿，绝不发送。

### 命令

```powershell
$py = "%USERPROFILE%\AppData\Local\Programs\Python\Python312\python.exe"
$s  = "%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\quarterly_search_opt.py"

# 1. 检查是否到期
& $py $s generate --mode status

# 2. 到期后预览；未到期时加 --force 仅用于演练
& $py $s generate --mode preview
& $py $s generate --mode preview --force

# 3. 用户确认预览后，只落 Outlook 草稿
& $py $s generate --mode draft

# 4. 用户实际发送后，登记到 {FEISHU_SHEET_ID_B}，避免下一轮重复触发
& $py $s record-applied --date 2027-01-27

# 可选：先验证写入参数，不实际写飞书
& $py $s record-applied --date 2027-01-27 --dry-run
```

默认输出目录在 `%TEMP%\outlook_app_mail_quarterly\<时间戳>`；也可用 `--output-dir` 指定。每次会生成：

- `搜索词和联想词导入模板-移动端.xls`
- `邮件正文预览.html`
- `纳入需求行.json`

### 邮件规则

- **收件人**：`Contact-03 <user-03@example.com>`
- **抄送**：固定 `Contact-19`、`Contact-16`、`user-13@example.com`、`user-15@example.com`、`user-09@example.com`。季度批量没有单一申请人，所以默认不自动抄送申请人；需要时用可重复的 `--cc` 追加。
- **主题**：`移动搜索词优化申请`
- **正文**：`Contact-03好，` + `申请搜索词和联想词搜索优化，辛苦支持，详细见附件。` + 完整 HTML 需求表 + 用户 Outlook 签名。
- **附件**：固定格式 `.xls`，不走单封模式的原附件策略。
- **安全规则**：`preview` 不创建邮件；`draft` 只保存草稿，绝不自动发送；同主题草稿已存在时默认停止，确认要另建才加 `--allow-duplicate`。

### 需求清洗规则

- 读取 `{FEISHU_SHEET_ID_A}!A69:J300`，从第 69 行开始；通过飞书 `--skip-hidden` 只读取可见行，忽略折叠/隐藏行、表头和空行。
- 必填：`关键词 + 应用包名 + 应用名称`；缺任一项则跳过，并在 `warnings/skipped` 中列出，不能静默丢失。
- `设备类型` 空默认 `0`（通用）；`应用类型` 空默认 `2`（安卓）；`内容顺序` 空默认 `1`。
- 设备类型只允许 `0/1/2`，应用类型只允许 `2/4`；非法值跳过并告警。
- 应用包名开头的 `/` 自动去掉。
- 去重键：`关键词 + 设备类型 + 应用类型 + 包名 + 应用名称 + 内容顺序`；重复时保留需求表里靠后的最新一行。
- 预览时必须把 `included_unique_rows / duplicates_removed / skipped / warnings` 一并告诉用户。

### 固定附件格式

文件名：`搜索词和联想词导入模板-移动端.xls`

3 个 sheet：`导入模板`、`导入字段类型说明`、`Sheet3`。

`导入模板` 固定 8 列：

```text
词 | 设备类型 | 应用类型 | 应用包名 | 应用名称 | 内容顺序 | 开始时间 | 结束时间
```

开始/结束时间写真实 Excel 日期，且全部行使用统一的季度区间。该格式已按用户邮箱最新一封「移动搜索词优化申请」的附件核对。

## 月度代金券预算统计

月度代金券预算不转发申请邮件，而是读取飞书预算表后重建统计邮件。使用独立脚本：

```text
%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\monthly_coupon_budget.py
```

### 触发与数据源

- **触发**：每月**第 1 个中国法定工作日**执行；用 `chinesecalendar` 判断。其他日期返回 `not_due`，不读邮箱和飞书。已配置 Codex heartbeat `automation-5`：每日 09:00 检查，脚本只在每月第 1 个中国法定工作日执行，节假日自动顺延。
- **统计期间**：上一个自然月。例如 2026-11-02 执行时统计 `2026-10月预算` 与 `2026-10月消耗`。
- **飞书数据源**：Wiki `https://feishu.example.com/wiki/{FEISHU_WIKI_NODE_TOKEN_A}`，Spreadsheet token `{FEISHU_SPREADSHEET_TOKEN_A}`，sheet「代金券预算」，只读 `A1:M100`。
- **读取方式**：使用本机 `lark-cli 1.0.69`、`--as user` 只读身份。必须校验顶层 `has_more=false`、`ranges` 仅一个、`col_indices` 精确为 `A:M`；用 `row_indices` 定位真实行号。不得升级或改写飞书。
- **字段固定为**：A 月份、B 平台返利、C VIP返利、D VIP代金券、E 机型营销（可空）、F 赠送类活动、G 商人代金券-商人消耗、H 子渠道赠送、I 数优、J 自营活动（可空）、K 页游、L 合计（`SUM(B:K)`）、M 自营汇总（`SUM(B:F)`）。
- **必需字段**：本期及历史预算/消耗的 B/C/D/F/G/H/I/K/L/M 必须存在。例外：**下月预算**的 F「赠送类活动」允许暂时为空（未来活动未定），合计校验按 0 计算，但邮件表格必须显示空白，**不得补 0**。其他缺失或合计不一致时返回 `needs_attention`。
- **汇总口径**：整体=L；自有业务=M；商人业务=G；子渠道=H+I+J+K。

### 邮件规则

- **模板**：从用户 Outlook「已发送」递归读取最近一封非本期的 `N月代金券预算统计`，复用其称呼、To、CC、表格版式和用户签名。当前已按正式邮件 `9月代金券预算统计` 回归。
- **主题**：`{M}月代金券预算统计`，例如 `10月代金券预算统计`。
- **正文**：沿用模板称呼（当前为 `Colleague-E好：`）；分别列示上月执行数据与下月预算，附飞书链接、13 列 HTML 数据表和用户 Outlook 签名。不得带入历史转发链、旧月份叙述或Contact-11签名。
- **表格行（固定 5 行）**：`下月预算` → `本月消耗` → `本月预算` → `上月消耗` → `上月预算`。例如 2026-11-02 生成 10 月统计时必须是 `2026-11月预算 / 2026-10月消耗 / 2026-10月预算 / 2026-9月消耗 / 2026-9月预算`，不得按“最近 3 条记录”自由拼接或漏掉 11 月预算。
- **结论口径**：脚本只展示飞书当前数值，不自动写“结余”“均未超支”“超支”等业务结论；若用户提出与数据不一致的结论，必须指出具体来源或请用户确认口径，不能机械相减后硬下结论。
- **收件人/抄送**：新建草稿时从模板重新解析并 `ResolveAll()`。已核验模板 To 为 `Contact-19 <user-19@example.com>`；CC 为 `Contact-17 <user-17@example.com>`、`Contact-02 <user-02@example.com>`。原地更新已有草稿时只改主题/正文，**保留用户已在草稿中维护的 To/CC/BCC**。任一地址无法解析即停止。
- **附件**：不生成 Excel、不携带附件；真实 9 月模板同样只在正文中展示 HTML 表。
- **去重**：草稿写入 `CodexSourceCategory=monthly-budget`、`CodexSourceKey=sha256("monthly-budget|YYYY-MM")`、`CodexSourceReceived=YYYY-MM`。同期间已有草稿或已发送时返回 `draft_pending / already_sent`，静默跳过。

### 命令

```powershell
$py = "%USERPROFILE%\AppData\Local\Programs\Python\Python312\python.exe"
$s  = "%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\monthly_coupon_budget.py"

# 1. 检查工作日、模板、收件人与飞书数据
& $py $s generate --mode status

# 2. 只读预览，写出临时 HTML，不创建或修改 Outlook 草稿
& $py $s generate --mode preview

# 3. 预检通过后只落 Outlook 草稿
& $py $s generate --mode draft
```

历史月份回归可加 `--year 2026 --month 9 --force`；`--force` 只绕过工作日限制。已发送后如需人工复核版草稿，可加 `--allow-existing`，它只跳过“已发送”判断，仍阻止重复草稿。

若用户指出同一封草稿数据错误，必须用 `--update-existing --entry-id <EntryID>` 原地改稿：脚本会校验邮件 Class=43、位于草稿箱、主题与 `CodexSourceKey/CodexSourceCategory` 均匹配；不新建、不删除、不发送，并保留现有 To/CC/BCC。`--update-existing` 只能与 `--mode draft` 使用；`preview` 永远只读，即使已有草稿也可生成预览。

### 状态与安全

- `not_due`、`draft_pending`、`already_sent`：保持安静，不重复生成。
- `draft_created`：只通知已生成草稿、期间、主题、收件人和“未发送”。
- `needs_attention`：飞书缺字段/合计不一致、模板缺失、收件人未解析、签名缺失时停止并说明具体原因。
- **脚本仅支持 `status / preview / draft`，没有 `send` 子命令；任何情况下都不得发送、删除邮件或草稿，也不得写飞书。**

## 月度退款核减邮件

月度退款核减不转发原退款邮件，而是读取原邮件 Excel 附件后，按 `26年9月份退款核减金额` 模板重建邮件正文和表格。使用独立脚本：

```text
%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\monthly_refund.py
```

### 触发与来源

- 每月**第 1、第 2 个中国法定工作日**巡查；工作日按 Python 包 `chinesecalendar` 判断，不按自然日。
- 退款期间固定为“上一个月”；来源主题必须为 `{YYYY}年{M}月退款`（例如 `2026年9月退款`），发件人必须是 `user-08@example.com`。
- 递归搜索收件箱及其子文件夹；找到同一期间多封时取最新一封带 `.xlsx/.xlsm` 附件的邮件。
- 第 1 个工作日尚未收到时返回 `waiting` 并保持安静；到第 2 个工作日仍找不到时才提醒用户检查发件人或归档位置。
- 非第 1/第 2 个工作日返回 `not_due`，不读邮件、不创建草稿。

### 邮件规则

- **模板**：从用户邮箱读取主题 `26年9月份退款核减金额`；模板用于收件人、抄送、HTML 样式、公司主体映射和正文结构。
- **主题**：`{YY}年{M}月份退款核减金额`，例如 `26年10月份退款核减金额`。
- **正文**：`Contact-10，` + `以下为移动端{YY}年{M}月份退款情况，CP退款金额累计...元，CP核减金额...元，具体如下还请查收。` + 按模板生成的 HTML 退款表 + 用户 Outlook 签名。不得带入历史转发链。
- **取数**：只取源 Excel 的 `CP退款金额`、`CP核减金额`；不要取“用户退款金额”。
- **范围**：只纳入手游部分；排除游戏名含 `会员` 或 `畅玩卡` 的行（如会员卡、畅玩卡）。明细合计必须能与源表“手游总计”对上，不一致则停止并报 `needs_attention`。
- **公司主体**：先按 9 月模板里的游戏名→公司主体映射；模板没有的新游戏，用 `ai-data` 查询经营表 `{COOP_TABLE_NAME}`，按 `mane` 精确匹配游戏名、取 `eventdate` 最新快照的唯一 `partner`。无记录、主体为空或最新主体不唯一时必须停止要用户确认，不能猜。
- **收件人/抄送**：直接沿用 9 月模板。已回归的 To 为 `Contact-10 <user-10@example.com>`；抄送包含 Contact-19、Contact-15、Contact-05、Colleague-A、Colleague-B、Contact-09、Contact-18、Contact-13、Colleague-C、Contact-07。脚本会重新解析全部地址，任一无法解析就停止。
- **附件策略**：不把来源退款 Excel 原样附到发出邮件；退款明细已经按模板写入 HTML 正文表。

### 命令

```powershell
$py = "%USERPROFILE%\AppData\Local\Programs\Python\Python312\python.exe"
$s  = "%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\monthly_refund.py"

# 1. 按当前日期检查是否到期、是否收到上月退款邮件
& $py $s generate --mode status

# 2. 只读预览，不创建或修改 Outlook 草稿
& $py $s generate --mode preview

# 3. 用户确认后只落 Outlook 草稿
& $py $s generate --mode draft
```

历史月份仅用于回归时可加 `--year 2026 --month 9 --force`；`--force` 只绕过工作日限制，不能发送。脚本没有 `send` 子命令。

若同期间邮件已经发送，但用户明确要求再生成一版仅供检查的草稿，可加 `--allow-existing`：

```powershell
& $py $s generate --mode draft --year 2026 --month 9 --force --allow-existing
```

该开关只在 `draft` 模式跳过“已发送”判断，仍会检查草稿箱；已有本期间草稿时不会重复创建。

### 状态与去重

- `already_sent`、`draft_pending`：同一来源已发送或已有草稿，静默跳过，不重复建草稿。
- 去重优先读取草稿的 `CodexSourceKey / CodexSourceReceived / CodexSourceCategory`；旧邮件按“同主题且活动时间晚于来源邮件”兜底。
- `needs_attention`：模板缺失、Excel 格式变化、明细与手游总计不一致、经营表查不到唯一公司主体或收件人无法解析时停止，不落草稿。
- **任何情况下都只允许写 Outlook 草稿，不得发送、删除邮件或草稿。**

## PUSH 申请 + 物料同步

适用关键词：`PUSH申请 + 物料同步`、`PUSH申请+物料同步`、`PUSH申请`、`推送申请`。参考模板为用户 Outlook 已发送中的 `《Game-A》PUSH申请+物料同步`（2026-09-07）。

### 邮件规则

- **主题**：`《{游戏名}》PUSH申请+物料同步`，不使用 `转发：` 前缀。
- **收件人**：`Contact-01 <user-01@example.com>`。
- **固定抄送**：Contact-19、Contact-20、Contact-04、Contact-12、Contact-06、Contact-07、Contact-05、Contact-15、Contact-14；申请人解析成功后自动追加申请人。不要自动带入原邮件的其他收件人。
- **默认称呼**：`Contact-01好，`。
- **正文**：按最新成品重建，不转发原正文：申请说明 + 六列 HTML 表格（推送日期、游戏、游戏包名、文案、跳转目标、数据组量级）+ 跳转链接 + 人群包 ID + 用户自己的 Outlook 签名。原申请人签名和历史转发链全部删除。
- **附件**：只从原邮件 `.zip` 中识别并提取 `push首页弹窗大图700_300.png` 与 `push icon70_70.png`；不携带原 ZIP、`image.png`、`Outlook-*.png` 或历史图片。同一种物料有多份时保留文件体积最大的一份。
- **缺失值**：数据组量级、跳转链接、人群包 ID 等原申请没有的值必须显示 `【待补充】` 并进入 `warnings`，不得猜测。可用对应 `--push-*` 参数人工补齐。
- **申请人**：发件人 SMTP 解析失败时必须问用户要地址，不能根据正文签名、历史邮件或邮箱命名规则猜测。

### 命令

```powershell
$py = "%USERPROFILE%\AppData\Local\Programs\Python\Python312\python.exe"
$s  = "%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\outlook_app_mail.py"

# 只读预览
& $py $s relay -c push-material-sync --entry-id <Item.EntryID> --mode preview

# 补齐字段并预览；申请人地址也必须由用户确认
& $py $s relay -c push-material-sync --entry-id <Item.EntryID> --mode preview `
  --sender-email <申请人邮箱> `
  --push-audience-size "<数据组量级>" `
  --push-link "<跳转链接>" `
  --push-audience-id "<人群包ID>"

# 用户确认预览后才保存到草稿箱；绝不发送
& $py $s relay -c push-material-sync --entry-id <Item.EntryID> --mode draft `
  --sender-email <申请人邮箱> ...
```

可用覆盖参数：`--push-game`、`--push-date`、`--push-package`、`--push-title`、`--push-description`、`--push-jump-target`、`--push-audience-size`、`--push-link`、`--push-audience-id`、`--push-intro`。脚本没有独立的 PUSH 发送自动化；标准交付始终是用户检查后的 Outlook 草稿。

## 收件人规则

通用规则：**收件人 = 配置方；抄送 = 管理层 + 申请人（原邮件发件人）**。各类别的具体名单见 [references/categories.md](references/categories.md)。

`cc_sender: true` 的类别会自动把申请人追加进抄送；若申请人地址没解析出来，`warnings` 会提示，此时先问用户要地址。

脚本创建草稿时会调用 Outlook `ResolveAll()` 校验全部收件人，并在预览 JSON 的 `recipient_resolution` 里列出 `name / smtp / resolved`。Outlook 界面把 Exchange 收件人显示成姓名（如 `Contact-03`）是正常的，不代表地址丢失；要看实际地址就核对 `recipient_resolution`。若任一收件人 `resolved=false`，会写入 `warnings`，发送前必须先处理。

## 类别清单

| key | 名称 | 状态 |
|---|---|---|
| `search-optimization` | 搜索优化申请 | ✅ 已定稿 |
| `search-banner` | 搜索banner申请 | 🟡 已可生成（抄送名单待你确认） |
| `special-resource` | 特殊资源申请 | ⛔ 待共建 |
| `mobile-noti` | 移动端noti申请 | ✅ 已定稿 |
| `material-sync` | 物料同步 | ⛔ 待共建 |
| `push-material-sync` | PUSH申请+物料同步 | ✅ 已定稿 |
| `monthly-budget` | 月度代金券预算统计 | ✅ 已定稿（专用脚本） |
| `monthly-refund` | 月度退款核减邮件 | ✅ 已定稿（专用脚本） |

> 搜索优化正文固定为：`申请搜索词和联想词搜索优化，辛苦支持，详细见附件。` + 原申请表格；裁切合并邮件时自动去掉原小标题“新增搜索优化需求”、搜索 banner 章节及 banner 提示。单封（日常）与季度批量都会附上按需求内容生成的标准导入模板 `搜索词和联想词导入模板-移动端.xls`；差别是日常版取**本次申请正文表格**，季度版取**需求总表**。日常巡查见「日常搜索优化巡查」，季度批量版见「搜索优化季度批量申请」。

未定稿的类别调用 `relay` 会直接拒绝并说明缺什么。新增一类时的做法：

1. 先让用户确认该类别的**收件人、抄送人、主题写法、正文写法、附件策略、默认称呼**。
2. 用 `find` 从用户邮箱里捞该类别的真实样例，按样例定型。
3. 在 `scripts/outlook_app_mail.py` 的 `CATEGORIES` 里补齐 `to`、`cc`、`subject_tpl`、`body_mode`、`default_greeting`，并把 `configured` 改成 `True`。
4. 在 [references/categories.md](references/categories.md) 里补一节说明。

## 参数速查

### patrol

| 参数 | 说明 |
|---|---|
| `--mode` | `status`(默认，只看状态) / `preview`(只读预览) / `draft`(预检无告警后保存草稿) |
| `--lookback-days` | 只检查最近 N 天，默认 30 |
| `--greeting` / `--no-greeting` | 覆盖或关闭默认「Contact-03好，」 |
| `--sender-email` | 申请人地址解析失败时手动指定 |
| `--save-applicant` | 把指定地址写入申请人表 |
| `--no-attachments` | 不携带任何原附件 |
| `--no-signature` | 不追加用户签名 |

### find

| 参数 | 说明 |
|---|---|
| `-k/--keyword` | 必填，搜索关键词 |
| `--scope` | `inbox`(默认) / `sent` / `drafts` / `all` |
| `--deep` | 连子文件夹一起递归搜（如 `收件箱/Contact-15`、`收件箱/Colleague-E`）。**很多原始申请被归档进子文件夹，找不到时务必加这个。** |
| `--sender` | 按发件人姓名或邮箱再过滤 |
| `--limit` | 最多返回条数 |
| `--no-status` | 跳过已处理/未处理状态判定（更快） |
| `--status-max` | 最多对前 N 条做状态判定（默认 8；`0` 表示全部） |
| `--compact` | 不打印缓存路径提示 |

### show / who

`--ref N`（引用上次 find 的第 N 项）或 `--entry-id <EntryID> --store-id <StoreID>`；`--use-heuristic` 才允许用正文启发式**自动**填申请人地址（默认关闭，仅作线索展示）。

### relay

| 参数 | 说明 |
|---|---|
| `-c/--category` | 必填，类别 key 或中文别名 |
| `--ref` / `--entry-id` | 指向原邮件 |
| `--mode` | `preview`(默认) / `draft` / `send` |
| `--greeting` | 改写正文称呼为「{称呼}好{后缀}」；不传则用类别默认称呼（搜索优化=Contact-03好，） |
| `--no-greeting` | 不改写称呼，保留原正文称呼 |
| `--body-file` | 整段正文覆盖 |
| `--body-format` | `auto`(默认) / `text` / `html` |
| `--sender-email` | 手动指定申请人邮箱（解析不到时用） |
| `--save-applicant` | 把申请人邮箱写入 `references/applicants.json` |
| `--no-attachments` | 不携带原附件 |
| `--keep-inline` | 保留判定为内嵌图片的附件（默认跳过 `image.png`、`Outlook-*.png` 这类） |
| `--use-heuristic` | 允许用正文启发式自动填申请人地址（默认关闭） |
| `--confirm` | `send` 模式必须显式加上 |

## 已知坑

- **Outlook 必须开着**（见前置条件 1）。
- `MailItem.PropertyAccessor` 在本机只认 `urn:schemas:*` 命名空间，`http://schemas.microsoft.com/mapi/proptags/...` 一律报"参数错误"。所以拿不到 PR_TRANSPORT_MESSAGE_HEADERS，取地址只能走发件人对象。
- 跨租户/离职发件人（如 `Contact-11`）的 `SenderEmailAddress` 是 Exchange DN，`GetExchangeUser()` 返回空 SMTP——正常现象，此时**问用户要地址**，别用启发式猜的。
- `find` 的关键词是**主题子串匹配**：关键词越泛越容易串味到同名/相似主题的其它邮件。状态判定同理，泛主题下务必人工看 `status_detail`。
- 正文里提取的地址要注意排除收件人列表串味：`hints`/`alternates` 只是给人工核对用的线索。
- **`find` 默认不搜子文件夹**。用户把不同人的来件归档进了 `收件箱/Contact-15`、`收件箱/Colleague-E` 等子文件夹；搜不到原邮件时加 `--deep`。
- **称呼替换的两种情况**：多数邮件称呼带「好」（如「Self好：」）；少数是光秃秃的名字（如「Self」）。后者只有类别开了 `greeting_allow_bare` 才会被替换，否则会变成"新增一行称呼 + 保留原称呼"。新增类别时如果原正文称呼是裸名字，记得在 `CATEGORIES` 里加 `"greeting_allow_bare": True`。
