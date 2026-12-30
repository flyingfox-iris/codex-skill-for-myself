# 申请类别与收件人规则

通用规则：
- **收件人 = 配置方；抄送 = 管理层 + 申请人（原邮件发件人）+ 申请人带的其他人**。
- **删除原邮件开头对「对方」的称呼**：原邮件是发给用户的（如「Self好，」），转发给Contact-03时要把这个称呼删掉，换成新称呼（如「Contact-03好，」）。脚本用 `strip_greeting`（默认开启）实现；原称呼内嵌在正文里时同样处理。
约定：用户是 `Self <self@example.com>`，处在申请链条中间——游戏运营把申请发给她，她再转给配置方并抄送管理层。
**默认只落草稿，用户自己点发送。**

配置位置：`scripts/outlook_app_mail.py` 里的 `CATEGORIES` 字典。

---

## ✅ search-optimization — 搜索优化申请（已定稿）

- **收件人**：`Contact-03 <user-03@example.com>`
- **抄送**：`Contact-19 <user-19@example.com>`；`Contact-16 <user-16@example.com>`；+ 申请人
- **主题**：`转发：{原主题}`（自动剥掉原主题已有的 `转发:/回复:/RE:` 前缀）
- **正文**：固定开头 `申请搜索词和联想词搜索优化，辛苦支持，详细见附件。` + 原申请表格；HTML 保真。**默认称呼 `Contact-03好，`**（`default_greeting: Contact-03` + `greeting_suffix: ，`），可用 `--greeting` / `--no-greeting` 覆盖
- **正文裁切**：合并邮件里只取 `新增搜索优化需求` / `搜索优化需求` 那一节，并把原小标题换成上面的固定开头，不再保留“新增搜索优化需求”这句。
- **附件**：非图片附件原样携带（如 `搜索词&联想词移动端-{游戏名}.xls`），自动跳过 `image.png` / `Outlook-*.png` 这类签名内嵌图；合并邮件的搜索 banner 图片（`.png/.jpg/.jpeg/.gif/.bmp/.webp`）不随日常搜索优化草稿携带
- **自动生成导入模板**：另按**本次申请正文里**的 `词/设备类型/应用类型/应用包名/应用名称/内容顺序/开始时间/结束时间` 表格生成 `搜索词和联想词导入模板-移动端.xls`（sheet：`导入模板`/`导入字段类型说明`/`Sheet3`），随草稿一并挂上；原邮件已有同名附件则不重复携带。表内日期异常（如 `2026/1/1` 早于开始时间）只作 `attachment_notes` 提醒，不阻断草稿。
- **申请人**：原邮件发件人。解析不到就**问用户要**，不要用启发式猜（常见于离职同事）

### 日常巡查

- **手动**：`patrol --mode status|preview|draft --lookback-days 30`。
- **自动**：每天检查最新一封日常搜索优化申请；无新申请或已处理时保持安静，有新草稿或需要人工补地址时通知。
- **去重**：草稿带来源标识；旧邮件按“同主题且时间晚于本封收到时间”才判定已处理。
- **附件**：每次都会按本次申请正文表格生成标准导入模板；日期异常只提醒，表格缺失/解析不出才停下要人。
- **安全**：草稿前预检，任何 `warnings` 都不落草稿；始终只保存草稿，绝不发送。

### 季度批量申请（独立脚本）

单封申请仍用 `relay`；季度批量改用 `scripts/quarterly_search_opt.py`。

- **触发**：读取飞书 `{FEISHU_SHEET_ID_B}`「申请记录」的最新申请日；`最后申请日 +3 个自然月` 到期后执行。
- **统一周期**：从到期日开始，结束日 = 开始日 +3 个自然月。需求总表 `{FEISHU_SHEET_ID_A}` 从第 69 行开始读取，只处理未折叠/未隐藏的可见行；所有有效行统一使用该周期，不沿用旧日期。
- **收件人/抄送**：Contact-03；固定抄送 Contact-19、Contact-16、`user-13@example.com`、`user-15@example.com`、`user-09@example.com`。季度批量没有单一申请人，默认不自动抄申请人，可用 `--cc` 追加。
- **主题**：`移动搜索词优化申请`。
- **正文**：`Contact-03好，` + `申请搜索词和联想词搜索优化，辛苦支持，详细见附件。` + 完整 HTML 需求表 + 用户 Outlook 签名。
- **附件**：固定 `搜索词和联想词导入模板-移动端.xls`；sheet 为 `导入模板` / `导入字段类型说明` / `Sheet3`；8 列为 `词、设备类型、应用类型、应用包名、应用名称、内容顺序、开始时间、结束时间`。
- **清洗**：跳过表头和空行；缺少关键词/包名/应用名时告警跳过；设备/应用/顺序分别默认 `0/2/1`；按 `关键词+设备类型+应用类型+包名+应用名+内容顺序` 去重，保留靠后的最新行。
- **安全**：始终先 `preview`，用户确认后才 `draft`；草稿保存后由用户自己点发送；绝不自动 `send`。

```powershell
$py = "%USERPROFILE%\AppData\Local\Programs\Python\Python312\python.exe"
$s  = "%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\quarterly_search_opt.py"
& $py $s generate --mode status
& $py $s generate --mode preview
& $py $s generate --mode draft
& $py $s record-applied --date 2027-01-27
```

未到期时只能用 `--mode preview --force` 演练；不能用 `--force` 绕过发送前的人工确认。

### 真实样例

| 项 | 样例 A（Game-B） | 样例 B（Game-C） |
|---|---|---|
| 原主题 | `《Game-B》移动端搜索优化申请-0923` | `移动端《Game-C》搜索优化申请-0903` |
| 发件人（申请人） | `Contact-18 <user-18@example.com>` | `Contact-11`（解析不出，疑似离职） |
| 原收件人 | Self | Contact-03 |
| 附件 | `搜索词&联想词移动端-Game-B.xls` | `搜索词&联想词移动端-Game-C.xls` |
| 邮箱现状 | 已转发（09-23 09:10）且Contact-03已回复 | Contact-03/Contact-11均有回复 |

最终中转正文结构（HTML 表格）：

```
Contact-03好，
申请搜索词和联想词搜索优化，辛苦支持，详细见附件。

词 | 设备类型 | 应用类型 | 应用包名 | 应用名称 | 内容顺序 | 开始时间 | 结束时间
实况 | 0 | 2 | {GAME_PKG} | Game-H | 1 | 2026/10/9 | 2026/12/31
```

已验证命令：

```powershell
# 找原邮件（带状态：已转发 / 已有回复 / 草稿待发 / 未处理）
... outlook_app_mail.py find -k "移动端搜索优化申请"
# 看申请人 + 状态
... outlook_app_mail.py who --ref 2
# 预览（称呼默认已是「Contact-03好，」）
... outlook_app_mail.py relay -c search-optimization --ref 2 --mode preview
# 落草稿，用户自己去 Outlook 点发送
... outlook_app_mail.py relay -c search-optimization --ref 2 --mode draft
# 日常巡查（最新一封；draft 仅保存草稿）
... outlook_app_mail.py patrol --mode status
... outlook_app_mail.py patrol --mode preview
... outlook_app_mail.py patrol --mode draft
# 申请人解析不出来时，问用户拿到地址后：
... outlook_app_mail.py relay -c search-optimization --ref 2 --mode draft --sender-email someone@example.com --save-applicant
```

> ⚠️ 样例 A 的原正文里写的是「《Game-C》」，但附件和包名都是「Game-B」——申请人复用了旧正文。生成前提醒用户核对正文与附件是否同一款游戏。

---

## 🟡 search-banner — 搜索banner申请（已可生成，抄送名单待确认）

- **收件人**：`Contact-03 <user-03@example.com>`
- **抄送**：`Contact-19 <user-19@example.com>`；`Contact-16 <user-16@example.com>`；+ 申请人
- **主题**：`转发：{原主题}`（自动剥掉原主题已有的 `转发:/回复:/RE:` 前缀）
- **正文**：沿用原邮件正文（HTML 保真，带表格）；**默认称呼 `Contact-03好，`**（`default_greeting: Contact-03` + `greeting_suffix: ，`）
- **附件**：携带原附件（banner 图，jpg/png），自动跳过 `image.png` / `Outlook-*.png` 这类签名内嵌图
- **申请人**：原邮件发件人。解析不到就**问用户要**，不要用启发式猜
- **称呼特殊**：`greeting_allow_bare: True` —— 原正文称呼常是光秃秃的名字（如「Self」，不带「好」），需要这个开关才能被替换成「Contact-03好，」

### 真实样例

| 项 | 样例 A（Game-F，Contact-15） | 样例 B（Game-E） | 样例 C（Game-G延期） |
|---|---|---|---|
| 原主题 | `搜索banner申请` | `《Game-E》搜索banner申请` | `转发: "Game-G"搜索banner延期申请` |
| 位置 | `收件箱/Contact-15`（需 `--deep`） | 收件箱 | 收件箱 |
| 申请人 | `Contact-15 <user-15@example.com>` | Contact-11 | Contact-11 |
| 原收件人 | Self | Contact-03 | Contact-03 |
| 原抄送 | Colleague-B | Contact-19; Contact-16; Contact-09; Contact-18; Colleague-C | Contact-16; Contact-19; Colleague-B; Contact-15; Contact-05 |
| 附件 | `…jpg`（banner 图） | `活动banner-720×323（不大于2MB）JPGPNG(1).jpg` | `…jpg` |
| 用户实际转发结果 | 发给 Contact-03，Contact-15; Colleague-B（+Contact-19/Contact-16） | CC Contact-19+Contact-16 + 申请人 | CC Contact-19+Contact-16+Colleague-B+Contact-15+Contact-05 |

样例 A（Contact-15）原正文（纯文本，无表格）：

```
Self

申请以下搜索词结果下配置搜索banner

Game-F

Game-F

跳转链接：
《Game-F》Company版老用户迁移须知 <https://store.example.com/appeditor/detail/{STORE_APP_ID}.html>
```

> ⚠️ **待确认：抄送名单是否固定为 Contact-19 + Contact-16 + 申请人**。Game-E样例还抄了 Contact-09/Contact-18/Colleague-C，蛋仔样例还抄了 Colleague-B/Contact-15/Contact-05，当前脚本只配了 Contact-19+Contact-16+申请人。
> ⚠️ **待确认：Contact-15常把「搜索词优化 + banner」合并成一封 `移动搜索词优化` 发来**（9-28 / 9-21 都有），banner 部分只是其中一节，用户实际是拆开转发的。需确认这种合并邮件是否只取 banner 那一节。

已验证命令：

```powershell
# 找原邮件（子文件夹里的需加 --deep）
... outlook_app_mail.py find -k "搜索banner申请" --deep
# 预览（称呼默认已是「Contact-03好，」，会替换掉原文的「Self」）
... outlook_app_mail.py relay -c search-banner --ref 11 --mode preview
# 落草稿，用户自己去 Outlook 点发送
... outlook_app_mail.py relay -c search-banner --ref 11 --mode draft
```

---

## ⛔ special-resource — 特殊资源申请（待共建）

已知线索：`《Game-B》特殊资源延期申请`（发件人 Contact-11）。
待确认：同上。

## ✅ mobile-noti — 移动端noti申请（已定稿）

- **收件人**：`Contact-03 <user-03@example.com>`
- **抄送**：`Contact-19`；`Contact-16`；+ 申请人 + 原邮件里申请人带的其他人（`cc_original_recipients`）
- **主题**：`转发：{原主题}`（自动剥已有转发/回复/RE 前缀）
- **正文**：固定开头 `届时请按照如下物料配置noti，辛苦支持。` + **原邮件正文**（含物料表格，HTML 保真），**不裁切**。默认称呼 `Contact-03好，`
- **称呼**：`strip_greeting: True` + `greeting_prepend: True` —— 先**删掉原邮件开头的对方称呼**（如「Self好，」），再在正文最前面加一行「Contact-03好，」。因为原称呼是内嵌在正文里的，不能只靠替换。历史上用户转发 noti 时用的是「Contact-03，」，现默认统一「Contact-03好，」。
- **附件**：原样携带；自动跳过 `image.png` / `Outlook-*.png` 内嵌图（noti 申请通常无附件）
- **申请人**：原邮件发件人；解析不到就问用户要

### 真实样例

| 项 | 样例 A（Game-D） | 样例 B（Game-B） |
|---|---|---|
| 原主题 | `移动端《Game-D》noti申请-10-10` | `Game-B移动端noti物料同步` |
| 发件人（申请人） | `Contact-18` | `Contact-18` |
| 原抄送 | Contact-19; Colleague-C; Contact-09 | — |
| 附件 | 无 | 无（仅内嵌 image.png） |

最终中转正文结构（纯文本示意，实际为 HTML 保真）：

```
Contact-03好，
届时请按照如下物料配置noti，辛苦支持。

《Game-D》为移动端新游首发，现有需求申请noti资源，详情如下，辛苦支持~
人群包届时跑出后同步；
[物料表格：推送日期 / 游戏 / 游戏包名 / 文案 / 跳转目标 / 数据组量级]
```

验证命令：

```powershell
... outlook_app_mail.py find -k "noti" --scope all --deep --compact
... outlook_app_mail.py show --ref 1
... outlook_app_mail.py relay -c mobile-noti --ref 1 --mode preview
... outlook_app_mail.py relay -c mobile-noti --ref 1 --mode draft
```

> ⚠️ 历史上用户转发 noti 时称呼用的是「Contact-03，」；当前默认统一为「Contact-03好，」。如需切回可用 `--greeting Contact-03`。

## ⛔ material-sync — 物料同步（待共建）

已知线索：`《Game-B》移动端首页弹窗物料同步`（发件人 Contact-18，附件 `移动端商店弹窗素材.zip`）。
待确认：同上。

## ✅ push-material-sync — PUSH申请+物料同步（已定稿）

真实模板：Outlook 已发送中的 `《Game-A》PUSH申请+物料同步`（2026-09-07），原申请线索为 `Game-A首发物料+推送同步`。

- **收件人**：`Contact-01 <user-01@example.com>`
- **固定抄送**：沿用最新模板中的 Contact-19、Contact-20、Contact-04、Contact-12、Contact-06、Contact-07、Contact-05、Contact-15、Contact-14；另自动追加原邮件发件人（申请人）。不自动带入原邮件其他收件人。
- **主题**：`《{游戏名}》PUSH申请+物料同步`，不添加 `转发：` 前缀。
- **正文**：按成品重建为申请说明 + 六列 HTML 表格（推送日期、游戏、游戏包名、文案、跳转目标、数据组量级）+ 跳转链接 + 人群包 ID + 用户自己的 Outlook 签名。删除原申请人签名和历史转发链。
- **附件**：只从原邮件 ZIP 中提取 `push首页弹窗大图700_300.png` 和 `push icon70_70.png`；不携带原 ZIP、`image.png`、`Outlook-*.png` 或历史图片。同类物料多份时保留体积最大的正常文件。
- **缺失值**：数据组量级、跳转链接、人群包 ID 等缺失时正文写 `【待补充】` 并告警，绝不猜；可用 `--push-audience-size`、`--push-link`、`--push-audience-id` 补齐。
- **申请人**：原邮件发件人；SMTP 解析不到就问用户要地址，不猜离职同事地址。
- **安全**：先预览，用户确认后才生成 Outlook 草稿，绝不自动发送或删除邮件。

```powershell
$py = "%USERPROFILE%\AppData\Local\Programs\Python\Python312\python.exe"
$s  = "%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\outlook_app_mail.py"
& $py $s relay -c push-material-sync --ref <原邮件序号> --mode preview
# 用户确认并补齐申请人、量级、链接、人群包 ID 后：
& $py $s relay -c push-material-sync --ref <原邮件序号> --mode draft --sender-email <申请人邮箱> ...
```

## ✅ monthly-budget — 月度代金券预算统计（已定稿，独立脚本）

不使用通用 `relay`，因为该类邮件需要读取飞书预算表并重建统计邮件。脚本：

```text
scripts/monthly_coupon_budget.py
```

- **触发**：每月第 1 个中国法定工作日；按 `chinesecalendar` 判断。其他日期返回 `not_due`，不读邮箱和飞书。
- **统计期间**：上一个自然月。
- **数据源**：Wiki `{FEISHU_WIKI_NODE_TOKEN_A}`；Spreadsheet token `{FEISHU_SPREADSHEET_TOKEN_A}`；sheet「代金券预算」，只读 `A1:M100`。通过 `lark-cli --as user` 读取，必须验证完整范围与列顺序。
- **数据字段**：A 月份、B 平台返利、C VIP返利、D VIP代金券、E 机型营销（可空）、F 赠送类活动、G 商人代金券-商人消耗、H 子渠道赠送、I 数优、J 自营活动（可空）、K 页游、L 合计、M 自营汇总。
- **校验**：本期及历史预算/消耗的 B/C/D/F/G/H/I/K/L/M 必须存在；L 必须等于 B:K 求和，M 必须等于 B:F 求和。下月预算的 F「赠送类活动」允许未定为空，校验时按 0 计算但表格仍显示空白，不补 0；其他缺字段或合计不一致时停止。
- **汇总**：整体=L；自有业务=M；商人业务=G；子渠道=H+I+J+K。
- **模板**：Outlook 已发送中最近一封非本期的 `N月代金券预算统计`；复用称呼、To/CC 和用户签名，但重建正文，不带历史转发链。
- **主题/正文**：`{M}月代金券预算统计`；称呼沿用模板（当前为 `Colleague-E好：`），正文分别列示上月执行数据与下月预算，附飞书链接、13 列 HTML 表格和用户签名。
- **固定表格行**：`下月预算 → 本月消耗 → 本月预算 → 上月消耗 → 上月预算`。例如 2026-11-02 生成 10 月统计时必须为 `2026-11月预算 / 2026-10月消耗 / 2026-10月预算 / 2026-9月消耗 / 2026-9月预算`。
- **禁止自动结论**：不得脚本推断“结余 / 均未超支 / 超支”；只呈现飞书数据，并注明上月最终结算口径以业务确认为准。
- **收件人**：新建草稿时模板 To 为 `Contact-19 <user-19@example.com>`；CC 为 `Contact-17 <user-17@example.com>`、`Contact-02 <user-02@example.com>`。任一地址解析失败即停止。原地更新已有草稿时保留现有 To/CC/BCC。
- **附件**：不生成或携带 Excel；数据在正文 HTML 表格中。
- **去重**：草稿写入 `CodexSourceKey / CodexSourceReceived / CodexSourceCategory=monthly-budget`；同期间已有草稿或已发送时静默跳过。
- **安全**：脚本仅支持 `status / preview / draft`，没有 `send`；绝不删除邮件或草稿，也不写飞书。
- **原地改稿**：用户指出同期间草稿数据错误时，使用 `--mode draft --update-existing --entry-id <EntryID>`；只允许修改主题及来源标识完全匹配、位于草稿箱的 Class=43 邮件，保留原 To/CC/BCC，不新建、不删除、不发送。

```powershell
$py = "%USERPROFILE%\AppData\Local\Programs\Python\Python312\python.exe"
$s  = "%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\monthly_coupon_budget.py"
& $py $s generate --mode status
& $py $s generate --mode preview
& $py $s generate --mode draft
```

## ✅ monthly-refund — 月度退款核减邮件（已定稿，独立脚本）

不使用通用 `relay`，因为该类邮件不是转发原邮件，而是从退款 Excel 重建汇总邮件。脚本：

```text
scripts/monthly_refund.py
```

- **触发**：每月第 1、第 2 个中国法定工作日；按 `chinesecalendar` 判断。非工作日返回 `not_due`，不读邮箱。
- **退款期间**：上月。
- **来源**：`user-08@example.com` 发来的主题 `{YYYY}年{M}月退款`；递归搜索收件箱及子文件夹，取最新一封带 `.xlsx/.xlsm` 的邮件。第 1 个工作日未收到时等待；第 2 个工作日仍未收到才提醒。
- **模板**：`26年9月份退款核减金额`（已按用户邮箱真实邮件回归）。
- **主题**：`{YY}年{M}月份退款核减金额`。
- **称呼/正文**：`Contact-10，`；正文按模板生成移动端退款汇总段落、HTML 表格和用户 Outlook 签名，不带历史转发链。
- **取数**：源 Excel 的 `CP退款金额`、`CP核减金额`；不取“用户退款金额”。
- **筛选**：只取手游，排除名称中含 `会员`、`畅玩卡` 的行。明细合计必须与“手游总计”一致；不一致则 `needs_attention`。
- **公司主体**：先按 9 月模板的游戏名映射；模板没有的新游戏通过 `ai-data` 查询经营表 `{COOP_TABLE_NAME}`，按 `mane` 精确匹配、取 `eventdate` 最新快照的唯一 `partner`。无记录、主体为空或最新主体不唯一时停止并让用户确认。
- **收件人**：沿用 9 月模板，To 为 `Contact-10 <user-10@example.com>`。
- **抄送**：沿用 9 月模板：Contact-19、Contact-15、Contact-05、Colleague-A、Colleague-B、Contact-09、Contact-18、Contact-13、Colleague-C、Contact-07。任一地址解析失败即停止。
- **附件**：来源 Excel 不随草稿附出；退款明细按模板写入 HTML 正文表。
- **去重**：优先查 `CodexSourceKey / CodexSourceReceived / CodexSourceCategory`；同来源已有草稿或已发送时返回 `draft_pending / already_sent`，静默跳过。
- **安全**：脚本仅支持 `status / preview / draft`，没有 `send`；绝不删除邮件或草稿。
- **人工复核**：同期间已发送后，用户仍明确要求检查版草稿时，可用 `--mode draft --year ... --month ... --force --allow-existing`；该开关只跳过“已发送”判断，仍阻止重复草稿。

```powershell
$py = "%USERPROFILE%\AppData\Local\Programs\Python\Python312\python.exe"
$s  = "%USERPROFILE%\.codex\skills\outlook-application-mailer\scripts\monthly_refund.py"
& $py $s generate --mode status
& $py $s generate --mode preview
& $py $s generate --mode draft
```

9 月回归已通过：来源 `{YYYY}年{M}月退款`，附件为源 Excel，纳入若干手游行；CP退款合计与CP核减合计均与源表“手游总计”核对一致（具体金额略）；已排除名称含 `会员`/`畅玩卡` 的行。
