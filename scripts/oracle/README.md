# Office projection oracle

The oracle compares the DOCX/PPTX projection against PDF exports from Microsoft Office and WPS Office. Each source is exported twice, reduced to page geometry and normalized text lines, and then checked against the browser projection.

```powershell
pnpm oracle:setup
pnpm oracle:generate --limit 10
pnpm oracle:generate --offset 10 --limit 10
pnpm oracle:check
```

`oracle:setup` creates sparse checkouts for the same pinned revisions used by office-open and materializes only DOCX and PPTX corpus files. Set `DOCEN_ORACLE_ROOT` before setup to place them outside the repository.

Use `--only <source>` to set up or review one pinned source and `--format docx|pptx` to review one family. `--report-json <path>` writes the structured per-file report, including both engine comparisons, package classification, and failure reasons.

Use `--projection-only` to capture browser geometry. Its report counts successful projections as `projected` and lists failures, encrypted packages and malformed packages separately. Run `oracle:check` with desktop PDFs to obtain comparison votes.

`oracle:generate` fills `.temp/oracle`; `oracle:check` reuses those artifacts and reports pass, oracle-split, fail, and missing counts at both corpus-source and run levels. Encrypted containers are classified before projection and skipped because neither a browser projection nor an editable document model can represent their opaque payload. A missing sample fails the gate because a quiet gap would otherwise look like success. Add `--existing` to reuse completed oracle PDFs without triggering exports; it still counts unfinished samples as missing so a partial artifact cache cannot narrow the gate. Projection and PDF artifacts use versioned fingerprints over source bytes and relevant engine metadata, so stale caches cannot survive a projection change, source change, or Office upgrade.

When both desktop engines agree, the projection must match both votes. When their exports disagree, matching either engine is reported as `oracle-split`; use `--strict` to fail split decisions. The script records each export's application name, version, and normalized vendor identity so a compatibility ProgId cannot masquerade as a second oracle; local executable paths are never written to reports.

The committed baseline stores aggregate pass/fail counts by corpus package and format—never corpus names or file contents. `--update-baseline` refreshes it only when the run did not regress against the current baseline.

Inputs use the same pinned external repositories as office-open. Populate `.temp/corpus` with those checkouts (or point `DOCEN_ORACLE_ROOT` at their corpus root); reports go to `DOCEN_ORACLE_OUTPUT` (default `.temp/oracle`). Sample ids derive from the pinned package and source path, so checkout bytes and artifact caches remain stable across machines. Add `--local` for one-off debugging with loose files; otherwise a missing pinned checkout fails instead of silently narrowing the corpus. Set `DOCEN_CHROME` to choose the headless browser used for projection capture. Do not commit corpus files or generated reports.
