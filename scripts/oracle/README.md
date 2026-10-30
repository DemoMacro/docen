# Office projection oracle

The oracle compares the DOCX/PPTX projection against PDF exports from Microsoft Office and WPS Office. Each source is exported twice, reduced to page geometry and normalized text lines, and then checked against the browser projection.

```powershell
pnpm oracle:generate --limit 10
pnpm oracle:check
```

`oracle:generate` fills `.temp/oracle`; `oracle:check` reuses those artifacts and reports pass, oracle-split, fail, and missing counts. A missing sample fails the gate because a quiet gap would otherwise look like success.

When both desktop engines agree, the projection must match both votes. When their exports disagree, matching either engine is reported as `oracle-split`; use `--strict` to fail split decisions. The script records each export's application name, version, and executable path so a compatibility ProgId cannot masquerade as a second oracle.

Inputs come from `DOCEN_ORACLE_ROOT` (default `.temp/oracle-corpus`); reports go to `DOCEN_ORACLE_OUTPUT` (default `.temp/oracle`). Set `DOCEN_CHROME` to choose the headless browser used for projection capture. Do not commit corpus files or generated reports.
