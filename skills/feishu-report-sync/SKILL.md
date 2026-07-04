---
name: feishu-report-sync
description: Use this skill when the user asks to organize Douyin Compass / Qianchuan Excel reports and sync Tea Vitality or Yili protein powder daily sales data into Feishu Bitable. Handles local report classification, Feishu record upsert/rebuild, ad-spend scaling, duplicate-date checks, validation, month-suite maintenance, and deleting old local Excel files.
---

# Feishu Report Sync

用于把本地下载的抖音电商罗盘、巨量千川 Excel 报表同步到飞书多维表格。默认处理两个项目：

- 茶活力：`C:\Users\blind\Desktop\数据报表\茶活力报表`
- 伊利蛋白粉：`C:\Users\blind\Desktop\数据报表\伊利蛋白粉`

优先复用本仓库的 `scripts/report_sync.py`。它会统一完成本地 Excel 分类、payload 计算、按日期 upsert、可选公式修复和摘要输出，默认 dry-run，不会写飞书；只有用户确认或明确要求同步时才加 `--apply`。

常用命令：

```bash
python scripts/report_sync.py --project protein --month 2026-07 --dates 2026-07-01:2026-07-03 --fix-formulas
python scripts/report_sync.py --project protein --month 2026-07 --dates 2026-07-01:2026-07-03 --fix-formulas --apply
python scripts/report_sync.py --project tea --month 2026-07 --dates 2026-07-01:2026-07-03 --fix-formulas --apply
```

若在 Codex 桌面环境中运行，优先使用 bundled Python：

```bash
/Users/roy/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3 scripts/report_sync.py ...
```

涉及飞书多维表格手工操作时，可参考 `lark-base`；但常规同步不要再把大段 `table-get` / `record-list` JSON 搬进对话，先跑脚本 dry-run 摘要。

## 固定飞书目标

默认使用飞书应用：

- `FEISHU_APP_ID=cli_aa8549e11af9dbb7`
- 不要把 App Secret 写入 skill。优先从环境变量、本地 `.env` 或用户当场提供的信息读取。

蛋白粉 Base：

- Base token: `QKqrbSMrCahsk9sXOo0c2E1Hn2c`
- `tblkgwfQlMJJkbNS`: `5月专卖店销售日报`
- `tblE5T67376gYUOW`: `5月旗舰店销售日报`
- `tbl91wyr5PLT2rlk`: `5月每日销售合计`
- `tblDlE8QL6ZocdOL`: `6月专卖店销售日报`
- `tblGQAq865jWqS8v`: `6月旗舰店销售日报`
- `tblS737CQgNzHjmz`: `6月每日销售合计`
- `tbl1kMEIxBUQWJ23`: `6月专卖店月度合计`
- `tblmS1ucHt1Yub9n`: `6月旗舰店月度合计`
- `tbloHmOYKhNalL9z`: `6月销售月度合计`
- `tblDxx8kczymwJwI`: `7月专卖店销售日报`
- `tblH2rR2cbwe03Sg`: `7月旗舰店销售日报`
- `tbln0drSuewTRyFU`: `7月每日销售合计`
- `tbl73wlYDPyuJ0i9`: `7月专卖店月度合计`
- `tblJpSXwFLvY08Sm`: `7月旗舰店月度合计`
- `tblkSkNdNsmyQEx5`: `7月销售月度合计`

茶活力 Base：

- Wiki token: `EgGew9DaDiezVnkRu86c0n9rnDh`
- Base token: `JGxLbPzsCahGWVsj9eOcSYZBnHh`
- `tblNvWrqiBJ7TS8L`: `5月销售日报`
- `tblKXGrD83DHZXob`: `5月销售合计`
- `tblrBEUcKt49L5Kp`: `6月销售日报`
- `tblHCZkqoJqUy3jq`: `6月销售合计`
- `tblZXwlJHHf30Hbw`: `7月销售日报`
- `tbl1rnslu6TLqVFl`: `7月销售合计`

如果用户临时提供新链接，先从 URL 解析 `base token`、`table id`、`view id`，再用当前应用测试访问权限。不要假设旧应用一定有权限。

## 本地报表来源

常见下载目录：

- macOS 当前工作目录：`/Users/roy/Desktop/店铺数据报表`
- `E:\下载`
- `C:\Users\blind\Downloads`

目标归档目录：

- 茶活力：`C:\Users\blind\Desktop\数据报表\茶活力报表`
- 蛋白粉千川：`C:\Users\blind\Desktop\数据报表\伊利蛋白粉`
- 蛋白粉专卖店罗盘：`C:\Users\blind\Desktop\数据报表\伊利蛋白粉\专卖店`
- 蛋白粉旗舰店罗盘：`C:\Users\blind\Desktop\数据报表\伊利蛋白粉\旗舰店`

常见文件：

- `抖音电商罗盘-成交分析-YYYYMMDD-YYYYMMDD.xlsx`
- `抖音电商罗盘-收支分析-YYYYMMDD-YYYYMMDD.xlsx`
- `收支流水日汇总-巨量千川-*.xlsx`

移动文件时使用 PowerShell `Move-Item -LiteralPath`。如果目标文件已存在，先停下来判断内容和日期，不要盲目覆盖。

## 下载经验

目前自动下载抖音电商罗盘仍然不稳定，主要原因：

- 页面需要登录态、店铺上下文和前端权限，适合用 Chrome 用户态操作，不适合纯接口硬抓。
- 下载按钮藏在下拉菜单里，且日期范围、店铺账号、视图 tab 会影响导出内容。
- 导出文件名相似，浏览器可能自动追加 `(1)`，不能只靠文件名判断店铺或报表类型。

如果用户已经手动下载，优先分析下载目录中的新 Excel 内容，再剪切到固定文件夹。不要要求用户反复改名。

## 固定下载路径与操作

当用户问“从哪里下载数据表”或要求协助下载但尚未执行同步时，按以下入口说明即可；不要把这些路径混同为同步写入目标。

1. 电商罗盘成交分析
   - 使用对应 Chrome 用户窗口/Profile 打开：
     `https://compass.jinritemai.com/shop/business-part`
   - 在页面选择“近30天”。
   - 点击右上角“下载明细”下拉，选择“下载当前明细”。
   - 下载文件通常命名为：
     `抖音电商罗盘-成交分析-YYYYMMDD-YYYYMMDD.xlsx`

2. 电商罗盘收支分析
   - 可从成交分析页中的“收支投放分析”入口进入，或直接打开：
     `https://compass.jinritemai.com/shop/settlement-analysis`
   - 使用上方“收支分析”区域，不是下方“投放分析”区域。
   - 不需要切换到“近30天”；保持页面默认日期范围下载即可。当前页面默认通常是近7天，这对同步足够。
   - 原因：收支分析主要用于读取当前月的 `自然成交金额` 和后端 `直播投放金额` 参考值；历史月回刷只更新退款字段，不需要收支分析数据。
   - 只有当默认日期范围没有覆盖本次需要写入的当前月日期时，才手动调整日期范围。
   - 点击右上角“下载明细”下载。
   - 下载文件通常命名为：
     `抖音电商罗盘-收支分析-YYYYMMDD-YYYYMMDD.xlsx`

3. 巨量千川收支流水日汇总
   - 使用对应账号的巨量引擎财务流水页面，例如：
     `https://business.oceanengine.com/ebp/finance/flow/daily-summary/account?...`
   - 不手动修改页面默认日期范围。
   - 确认组织/账户为目标项目，例如蛋白粉为“免疫球蛋白粉”。
   - 必须切到“巨量千川”页签；不要停留在“巨量营销”页签。
   - 点击表格右上角的下载图标生成下载任务。
   - 进入顶部“任务中心” -> 左侧“下载任务”，点击最新任务的“保存到本地”。
   - 如果 Chrome 保存时跳到 `lf*-stats-sign.oceanengine.com` 并显示 `ERR_BLOCKED_BY_CLIENT`，读取当前签名下载 URL 后用系统网络请求保存到本地。
   - 下载文件通常命名为：
     `收支流水日汇总-巨量千川-YYYY_MM_DD_HH_MM_SS-*.xlsx`

4. Chrome 用户/Profile 对应关系
   - `茶活力`：下载茶活力罗盘成交、罗盘收支、茶活力千川。
   - `健康科学伊利专卖店`：下载蛋白粉专卖店罗盘成交、罗盘收支。
   - `营养食品旗舰店`：下载蛋白粉旗舰店罗盘成交、罗盘收支，以及蛋白粉千川。
   - 如果 `@chrome` 只能看到其他 Profile，先用带引号参数打开正确 Profile，例如：
     `chrome.exe --profile-directory="Profile 25" --new-window "https://compass.jinritemai.com/shop/business-part"`
   - Profile 名称和目录可从 Chrome `Local State` 的 `profile.info_cache` 读取；不要猜测带空格的 profile 参数，必须给 `--profile-directory="Profile N"` 加引号。

## 文件分类规则

不要只靠文件名分类，同名文件可能带 `(1)`。先读取内容：

- 千川流水表：
  - 包含茶活力官方旗舰店、上海漠象科技贸易有限公司、茶活力官方工作台等账号，归茶活力。
  - 包含伊利营养食品、伊利蛋白粉三人团直播01，或组织包含蛋白粉专卖店/蛋白粉旗舰店，归蛋白粉。
- 蛋白粉千川账号拆分：
  - 账号名包含 `伊利营养食品` 或组织包含 `旗舰店`，归旗舰店。
  - 其他蛋白粉账号归专卖店。
- 蛋白粉罗盘报表：
  - 专卖店和旗舰店可能文件名一样。若无法从路径判断，读取最新一天 `成交概览` 的 GMV 和店铺体量对比判断。
  - 用户曾说明：账号名为 `伊利营养食品` 的是旗舰店。

## 字段映射

从 `成交分析` 的 `成交概览` 工作表读取：

- `日期`
- `载体类型`
- `投放时段`
- `成交金额`
- `成交退款金额(支付时间)`；这是写入飞书 `退款金额`、`直播退款金额`、`视频退款金额` 的唯一退款口径。不要使用 `退款金额(支付时间)` 或退款时间口径。

只取 `投放时段 = 不限`：

- `载体类型 = 全部` -> `GMV`, `退款金额`
- `载体类型 = 直播` -> `直播GMV`, `直播退款金额`
- `载体类型 = 短视频` -> `视频GMV`, `视频退款金额`

从 `收支分析` 的 `收支分析` 工作表读取：

- 自然成交金额：`经营类型=全店`、`载体类型=全部`、`推广时间段=非投放时间段` 的 `结算金额`
- 后端直播投放参考值：`经营类型=全店`、`载体类型=直播`、`推广时间段=不限` 的 `投放消耗（店铺被投）`
- 收支分析只需要覆盖当前月待全量写入的日期。跨月近30天刷新时，历史月只回刷退款字段，收支分析缺少历史月日期不应阻塞同步。

从 `巨量千川` 的 `Sheet1` 工作表读取：

- 广告投放金额：按日期汇总 `非赠款消耗`
- 缩放比例：`非赠款消耗 / 账户总消耗`
- 直播投放金额：`后端直播投放参考值 * 缩放比例`

直播投放金额必须按上述比例缩放。原因是后端直播投放包含赠款消耗，而飞书中的广告投放金额不包含赠款消耗；若不缩放，公式 `商品投放金额 = 广告投放金额 - 直播投放金额` 可能出现负数。

## 写入行为

### 脚本优先流程

1. 先 dry-run：
   ```bash
   python scripts/report_sync.py --project protein --month 2026-07 --dates 2026-07-01:2026-07-03 --fix-formulas
   ```
2. 检查摘要中的文件分类、目标表、计划写入日期和公式更新数。
3. 用户确认或已明确要求同步时，加 `--apply` 真写入。
4. 写入后只报告摘要；需要排查时再用 `lark-cli base +record-list --field-id ... --jq ...` 做小范围校验。

脚本参数：

- `--project protein`：同步蛋白粉专卖店、旗舰店、每日合计。
- `--project tea`：同步茶活力销售日报，并可修销售合计公式。
- `--month YYYY-MM`：目标月份，必须在脚本配置中存在。
- `--dates`：支持单日、逗号列表和范围，如 `2026-06-29,2026-06-30` 或 `2026-07-01:2026-07-03`。
- `--fix-formulas`：修复从上月复制来的合计公式引用。
- `--apply`：实际写入；不加则只 dry-run。

蛋白粉：

- 专卖店和旗舰店销售日报按 `日期` upsert。
- 每日销售合计只写入 `日期` 字段，让飞书公式/关联自动计算合计。不要向合计表写 GMV、退款、投放等公式字段。
- 明细表写入字段：`日期`, `GMV`, `退款金额`, `广告投放金额`, `自然成交金额`, `直播GMV`, `直播退款金额`, `视频GMV`, `视频退款金额`, `直播投放金额`

茶活力：

- 月初或首次同步新月份时，必须写入当月新表。先按本地报表日期范围解析目标月份，例如 `20260601-20260630` -> `6月`；不要继续写入上月表。
- 同步前先列出茶活力 Base 内表名，查找 `<月>销售日报` 和 `<月>销售合计`。两张表都存在时，日报写入 `<月>销售日报`，合计表只用于公式汇总。
- 如果当月套表不存在，参考上月套表创建当月两张表：`<月>销售日报` 和 `<月>销售合计`。日报表复制上月日报字段结构和公式，但公式中的表 ID 必须替换为当月日报表 ID；合计表复制上月合计字段结构，汇总公式必须指向当月日报表。
- 如果 OpenAPI 不能创建 lookup 字段，可用等价公式字段替代：`bitable::$table[当月日报表ID].FILTER(CurrentValue.$column[目标字段ID]!="").$column[目标字段ID].LISTCOMBINE().SUM()`。创建后必须检查所有公式里没有残留上月表 ID。
- 创建当月套表后，把新表 ID 记录回本 skill 的固定目标清单，再继续同步；不要只在本轮临时记忆。
- 默认按 `日期` upsert，保留既有记录，新增当天记录，覆盖过往日期字段。
- 写入前读取飞书当前记录顺序，检查 `日期` 是否升序。
- 只有当前飞书记录日期不是升序时，才删除旧记录并按日期升序重建。
- 多维表格不支持用 API 自动拖拽排序；重建是修复日期顺序的兜底方案，不是每次同步的默认动作。
- 茶活力表当前不写 `自然成交金额` 字段。
- 写入字段：`日期`, `GMV`, `退款金额`, `广告投放金额`, `直播GMV`, `直播退款金额`, `视频GMV`, `视频退款金额`, `直播投放金额`

Feishu Date 字段写入时使用 UTC 零点毫秒时间戳，例如 `YYYYMMDD -> datetime(..., tzinfo=timezone.utc).timestamp()*1000`。历史表格用这个方式能被现有公式稳定识别。

读回 Feishu Date 字段做唯一键或校验时，必须兼容旧记录里可能存在的北京时间零点毫秒值：

- 正确写入值示例：`2026-06-04 -> 1780531200000`（UTC 零点）。
- 曾出现的旧值：`2026-06-04 -> 1780502400000`（北京时间零点，即 UTC 前一天 16:00）。
- 因此读取远端日期时不要只按 UTC 归一；应按 `Asia/Shanghai` 解释毫秒值，或同时兼容 UTC 零点与北京时间零点，确保两种时间戳都归到用户看到的自然日期 `YYYYMMDD`。
- 对每日销售合计这类只写 `日期` 的表，若已有记录日期自然日正确但毫秒值不是 UTC 零点，必须更新该记录的 `日期` 字段为 UTC 零点毫秒值。否则明细表 lookup/公式可能匹配不到，表现为合计当天没有数据。

## 重复日期守卫

飞书中的 `日期` 必须当作唯一键处理。同步前先读取目标表全部记录，建立 `日期 -> record_id[]` 索引；Feishu 日期字段是毫秒时间戳，读回时按 `Asia/Shanghai` 自然日归一为 `YYYYMMDD`，并兼容历史北京时间零点和新写入 UTC 零点两种毫秒值。

处理规则：

- 某日期没有记录：`batch_create`。
- 某日期只有 1 条记录：`batch_update` 这条记录。
- 某日期已有多条记录：先暂停常规写入并做重复收敛。
- 重复收敛时，优先保留与本地最新报表字段一致的记录；如果只有一条记录有最新退款金额、自然成交金额或投放金额，保留这条，其他同日期记录用 `batch_delete` 删除。
- 每日销售合计表只保留一个同日期记录，且只维护 `日期` 字段。
- 删除重复后必须重新读取所有相关表，确认 `total records == unique dates`。如果仍有重复日期，不要继续同步或清理本地旧文件。

2026-06-01 曾发现蛋白粉 `20260529` 被写入两条。原因不是源表有两个 29 日，而是远端已有重复日期后，旧 upsert 逻辑只用 `{date: record}` 保存一个 record id，后续全月报表刷新了 29 日退款/自然成交等历史值时，只更新了其中一条，另一条旧记录残留；每日销售合计又因为同日期也重复，公式把两条明细都算进去了。遇到类似问题时，先查重再删，不能直接重跑同步。

## 6 月套表维护

蛋白粉 6 月套表已存在时，不需要新建；需要检查表头和公式是否参考 5 月。

检查重点：

- 6 月专卖店/旗舰店明细表字段与 5 月对应明细表一致。
- 6 月每日销售合计的公式引用必须指向 6 月专卖店和 6 月旗舰店表，不能残留 5 月或 4 月 table id。
- 6 月月度合计公式必须引用 6 月每日销售合计或 6 月明细表。
- OpenAPI 对 type 19 rollup 字段改目标表不稳定，必要时可转成等价 type 20 formula，但要先确认公式结果一致。

测试写入 6 月时，可以把本地 5 月日期映射成 6 月日期做效果验证；测试结束后按用户要求清空 6 月测试记录。清空前必须确认目标是 6 月表，不要误删 5 月正式数据。

## 已知公式修复

5 月蛋白粉每日销售合计曾发现 `视频退款金额` 公式残留引用 4 月表。正确逻辑是引用：

- `tblkgwfQlMJJkbNS`：5 月专卖店销售日报
- `tblE5T67376gYUOW`：5 月旗舰店销售日报

以后检查月度套表时，必须扫描公式中的旧月份 table id，尤其是从旧表复制来的字段。

## 校验清单

同步后必须检查：

- 优先用 `scripts/report_sync.py` 的 dry-run/apply 摘要确认文件分类和写入数量，避免在对话里输出整张表。
- 本地最新文件日期范围是否到目标日期，例如 `20260501-20260531`。
- 月初同步时，确认目标表名与本地报表月份一致，例如 6 月报表必须写入 `6月销售日报`，不能写入 `5月销售日报`。
- 新建当月套表后，检查日报表和合计表公式中没有残留上月表 ID。
- 蛋白粉专卖店、旗舰店、每日销售合计记录数是否一致，且没有重复日期。
- 茶活力记录数是否等于本地日期天数；若飞书当前日期顺序原本不是升序，确认已升序重建，否则确认 upsert 后字段值一致。
- 抽查最新一天和容易回刷的一天，例如 29 日：
  - `GMV`
  - `退款金额`
  - `广告投放金额`
  - `直播投放金额`
  - 蛋白粉还要检查 `自然成交金额`
- 对比本地待写字段和飞书返回字段，数值误差不超过 `0.011`。
- 检查 `商品投放金额` 是否有负数；如有，优先检查直播投放缩放比例。

## 本地旧文件清理

用户说“更新完删除昨天下载的旧表格”时：

- 只删除 `C:\Users\blind\Desktop\数据报表\伊利蛋白粉` 和 `C:\Users\blind\Desktop\数据报表\茶活力报表` 下 `LastWriteTime.Date == 昨天` 的 `.xlsx`。
- 删除前列出候选文件。
- 删除时用 `Remove-Item -LiteralPath`。
- 先验证目标路径在上述两个根目录内，防止误删。
- 删除后再次列目录，确认只剩今天最新批次。
- 如果飞书同步校验未通过，不要删除本地旧文件。

## PowerShell / Python 注意事项

中文路径和中文字段容易被 PowerShell 管道编码破坏：

- 优先用 PowerShell `Get-Item -LiteralPath` 找到文件，再通过环境变量传给 Python。
- Python 里从 `os.environ` 读取路径。
- Python 脚本中的中文常量可用 Unicode escape 写法，避免 stdin 编码问题。
- 运行项目脚本时优先使用虚拟环境：
  `C:\Users\blind\Documents\飞书文档自动同步\.venv\Scripts\python.exe`

## 标准工作流

1. 读取下载目录和归档目录，找出今天新下载的 Excel。
2. 打开 Excel 内容，按账号、组织、报表结构分类并剪切到固定文件夹。
3. 解析成交分析、收支分析、千川流水，生成本地待写数据。
4. 同步前读取飞书目标表，检查权限、字段、日期顺序和重复日期。
5. 蛋白粉先处理专卖店、旗舰店，再处理每日销售合计日期；茶活力按升序状态决定 upsert 或重建。
6. 写入后重新读取飞书数据，与本地结果逐项校验。
7. 校验通过后，按用户要求删除昨天下载的本地旧表格。

## Cross-Month 30-Day Refresh Rule

Use this rule when the user says they downloaded "near 30 days" / "近30天" reports, especially at the beginning of a new month.

1. Classify the newly downloaded files by reading content, not only filename:
   - Tea Vitality: accounts/organizations containing `茶活力官方工作台`, `茶活力官方旗舰店`, or `上海漪象科技贸易有限公司`.
   - Yili protein powder flagship: organizations containing `蛋白粉旗舰店` or accounts such as `伊利营养食品 1` / `伊利营养食品 5`.
   - Yili protein powder specialty store: protein powder files not classified as flagship.
2. Split local rows by month after parsing the source report date:
   - Historical-month rows, such as May rows in a `20260503-20260601` report, update refund-related fields only: `退款金额`, `直播退款金额`, `视频退款金额`.
   - Current-month rows, such as June rows, write the full daily fields into the current-month tables.
   - Never write June rows into May tables just because the source file spans May and June.
   - Settlement reports do not need to span the full near-30-day transaction range. They only need to cover current-month rows that require `自然成交金额` and backend live-spend reference values; the default near-7-day settlement download is normally enough.
3. Use `成交退款金额(支付时间)` as the refund source for all projects and carriers. Do not use `退款金额(支付时间)` or refund-time columns.
4. Current-month targets:
   - Tea Vitality June: `tblrBEUcKt49L5Kp` (`6月销售日报`), with `tblHCZkqoJqUy3jq` (`6月销售合计`) calculating totals.
   - Protein powder June specialty store: `tblDlE8QL6ZocdOL`.
   - Protein powder June flagship store: `tblGQAq865jWqS8v`.
   - Protein powder June daily total: `tblS737CQgNzHjmz`; write only the `日期` row and let formulas calculate totals.
5. Historical-month targets remain their own month tables:
   - Tea Vitality May: `tblNvWrqiBJ7TS8L`.
   - Protein powder May specialty store: `tblkgwfQlMJJkbNS`.
   - Protein powder May flagship store: `tblE5T67376gYUOW`.
   - Do not update historical-month GMV, ad spend, natural成交, or live spend unless the user explicitly requests a full rebuild.
6. Ad spend and live spend:
   - `广告投放金额` comes from Qianchuan `非赠款消耗`, grouped by date and project/store.
   - `直播投放金额` comes from backend live `投放消耗（店铺被投）` multiplied by `非赠款消耗 / 账户总消耗`.
   - Apply this scaling to Tea Vitality as well as protein powder. If `账户总消耗` is zero, write `0` and call it out in validation.
7. Protein powder current-month detail tables must include `自然成交金额` from backend `全店 + 全部 + 非投放时段` `结算金额`.
8. Before writing, read the target table and build a normalized `YYYYMMDD -> record_id` index. If duplicates exist, stop and dedupe first; do not update only one of several duplicate records.
9. Write behavior:
   - Historical month: update existing rows only; if a historical date is missing, stop and report it.
   - Current month: upsert by date; create missing current-month rows.
   - Protein powder current-month daily total: upsert date rows only.
10. After writing, read back and validate:
   - `total records == unique dates` for each touched daily table.
   - Current-month rows exist in current-month tables.
   - Historical-month rows changed only in refund-related fields.
   - Spot-check at least one historical backfill date such as `20260529` and the newest current-month date such as `20260601`.
   - Check `商品投放金额` is not unexpectedly negative; if it is, inspect live-spend scaling.
11. Archive the downloaded Excel files only after Feishu read-back validation passes. Move files with PowerShell `Move-Item -LiteralPath`, and stop if the destination file already exists.
12. After successful archive, automatically delete old local report spreadsheets from the fixed report folders:
   - Delete `.xlsx` files with `LastWriteTime.Date < today` under `C:\Users\blind\Desktop\数据报表\茶活力报表`.
   - Delete `.xlsx` files with `LastWriteTime.Date < today` under `C:\Users\blind\Desktop\数据报表\伊利蛋白粉`, including `专卖店` and `旗舰店`.
   - Keep today's newly archived files.
   - Before deleting, resolve each absolute path and verify it is inside one of the fixed report roots. Use PowerShell `Remove-Item -LiteralPath`; never delete from Downloads or unrelated folders in this cleanup step.
   - Do not run cleanup if Feishu write/read-back validation failed.
