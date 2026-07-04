# Feishu Document Synchronization

Utilities and Codex skill instructions for syncing local Douyin Compass /
Qianchuan Excel reports into Feishu Base sales tables.

## Report Sync Script

Primary entrypoint:

```bash
python scripts/report_sync.py --project protein --month 2026-07 --dates 2026-07-01:2026-07-03 --fix-formulas
```

The script defaults to dry-run and only prints a compact summary. Add
`--apply` to write to Feishu:

```bash
python scripts/report_sync.py --project tea --month 2026-07 --dates 2026-07-01:2026-07-03 --fix-formulas --apply
```

Supported projects:

- `protein`: Yili protein powder special store, flagship store, and daily total tables
- `tea`: Tea Vitality daily sales and monthly summary tables

Date syntax:

```bash
--dates 2026-06-29,2026-06-30
--dates 2026-07-01:2026-07-03
```

Default local report directory:

```text
/Users/roy/Desktop/店铺数据报表
```

Use `--report-dir /path/to/reports` when the downloaded Excel files live elsewhere.

## Skill

The Codex skill lives at:

```text
skills/feishu-report-sync/SKILL.md
```

It documents file classification, field mappings, Feishu table IDs, formula
repair behavior, duplicate-date guards, and validation expectations.
