# 店铺数据报表同步

复用脚本：

```bash
/Users/roy/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3 scripts/report_sync.py --project protein --month 2026-07 --dates 2026-07-01:2026-07-03 --fix-formulas
```

默认是 dry-run，只输出摘要，不写飞书。确认后加 `--apply`：

```bash
/Users/roy/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3 scripts/report_sync.py --project protein --month 2026-07 --dates 2026-07-01:2026-07-03 --fix-formulas --apply
```

常用项目：

- `--project protein`：蛋白粉专卖店、旗舰店、每日合计
- `--project tea`：茶活力销售日报、销售合计

日期可用单日、逗号列表或范围：

```bash
--dates 2026-06-29,2026-06-30
--dates 2026-07-01:2026-07-03
```

脚本默认读取桌面目录：

```text
/Users/roy/Desktop/店铺数据报表
```

如目录不同，用：

```bash
--report-dir /path/to/reports
```
