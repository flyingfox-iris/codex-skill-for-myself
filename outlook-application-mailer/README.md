# outlook-application-mailer（脱敏版）

从 Outlook 中定位原始资源申请邮件，按既定分类规则生成"中转申请"草稿的 Codex skill。
本仓库是**脱敏后的分享版**，不是可直接运行的配置。

## 脱敏范围

| 类别 | 处理方式 |
| --- | --- |
| 邮箱地址 | 全部改为 `self@example.com`（本人）与 `user-01..user-20@example.com`（协作方） |
| 发件人与正文称呼 | 中文/英文真名（含邮件问候语里的称呼）统一替换为 `Contact-01..Contact-20`；无邮箱的同事用 `Colleague-A/B/C/E` |
| 公司域名 | `*.com` 企业邮箱域名、商店后台域名 → `example.com` / `store.example` |
| 公司主体名 | 正文中作为公司实体的表述 → `Company` |
| 飞书资源 token | Spreadsheet / Base / Bitable / Wiki node / table_id / sheet 名 → `{FEISHU_*}`、`{FEISHU_TABLE_ID_A}` 等占位符 |
| 飞书域名与租户 | `feishu.cn` 真实子域 → `feishu.example.com`，租户 ID → `{FEISHU_TENANT_ID}` |
| CLI profile id | `cli_*` → `{LARK_CLI_PROFILE_ID}` / `_ALT` / `_SCHED` |
| Outlook EntryID | 长十六进制串 → `{OUTLOOK_ENTRY_ID_A|B}` |
| 数据仓库标识 | 内部数据源连接名与经营表表名 → `{AI_DATA_CONNECTION}` / `{COOP_TABLE_NAME}` |
| 游戏名称 | 需求样例中的真实游戏名 → `Game-A..Game-H`（占位，不再指向具体产品） |
| 游戏包名 / 厂商 | 具体 `包名` → `{GAME_PKG}` |
| 飞书 sheet / view id | 散落在脚本常量里的真实 sheet/view id → `{FEISHU_SHEET_ID_A|B}` / `{FEISHU_VIEW_ID_A}` |
| 飞书文档名 | sheet / 文档标题 → `{FEISHU_SHEET_NAME_A|B}` |
| 具体金额 | 退款/核减等真实数值已移除，只保留核对口径 |
| 本机绝对路径 | 用户目录和工具目录统一替换为 `%USERPROFILE%`、`{PYTHON}`、`{PYTHON_HOME}`、`{SKILL_DIR}`、`{CODEX_HOME}`、`{LARK_CLI_RUN_JS}` 等环境变量或占位符 |
| 状态文件 / 申请人缓存 | 目录整体不上传；`references/applicants.json` 保留为空对象 |

## 使用前需要自己填的东西

搜索 `{` 找到全部占位符，逐个换成你自己的值，否则脚本会直接报错：

- `{FEISHU_SPREADSHEET_TOKEN_A|B}`、`{FEISHU_BASE_TOKEN_A}`、`{FEISHU_APP_TOKEN_B}`、
  `{FEISHU_WIKI_NODE_TOKEN_A|B}`、`{FEISHU_TABLE_ID_A}`、`{REQUIREMENTS_SHEET_ID}`
- `{LARK_CLI_PROFILE_ID}` / `{LARK_CLI_PROFILE_ID_ALT}` / `{LARK_CLI_PROFILE_ID_SCHED}`、`{LARK_CLI_RUN_JS}`
- `{OUTLOOK_ENTRY_ID_A|B}`、`{STORE_APP_ID}`、`{FEISHU_TENANT_ID}`
- `{PYTHON}`、`{PYTHON_HOME}`、`{SKILL_DIR}`、`{CODEX_HOME}`、`%USERPROFILE%`
- `{AI_DATA_CONNECTION}`（查询网关连接名）、`{COOP_TABLE_NAME}`（经营表表名）

同时需要：Windows + 本机 Outlook（COM/CDO）、`lark-cli`、Node.js、Python 3.12。

## 使用前请补充的新占位符

- `{FEISHU_SHEET_ID_A|B}`、`{FEISHU_VIEW_ID_A}`、`{FEISHU_SHEET_NAME_A|B}`
- `{GAME_PKG}`（游戏包名）、`Game-A..Game-H`（样例游戏名，按需替换）

## 已知残留（有意保留，请自行评估）

- **业务规则与口径**：分类判定、汇总校验、工作日触发、清洗去重等逻辑完整保留，这是本 skill 的主要价值，属于内部运营方法，请自行评估是否适合公开。
- **`联想词`** 是商店搜索功能的产品术语（suggest keyword），不是公司名，未做替换。
- **`leapp://`** 是应用跳转协议前缀，脚本靠它识别跳转链接，未做替换。
- **通用常量**：Excel 日期序列号区间、万元换算、COM 错误码等属于公开技术常识，未脱敏。
- **`会员` / `畅玩卡`**：仅作为退款取数的排除关键字出现在 `scripts/monthly_refund.py` 的 `EXCLUDE_NAME_PARTS` 中，不是产品名称，保留原样。
- **`EntryId`**：Outlook COM 对象的属性名，属于标识符而非业务数据，保留。
- 替换后原邮箱/姓名与占位编号的对应关系**未随仓库发布**，无法反向还原。

## 目录结构

```
SKILL.md                      主流程与分类规则
agents/openai.yaml            skill 元数据
references/categories.md      各申请类型的正文/附件/收件人规范
references/applicants.json    申请人缓存（已清空）
scripts/outlook_app_mail.py   主脚本：查找原邮件、生成草稿
scripts/quarterly_search_opt.py        季度批量搜索优化申请
scripts/search_opt_attachment.py       生成导入模板 xls
scripts/special_resource_apply.py      特殊资源申请
scripts/monthly_refund.py              月度退款邮件
scripts/monthly_coupon_budget.py       代金券预算月报
scripts/push_material_sync.py          Push 素材同步
```
