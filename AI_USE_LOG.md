# AI-use log

date | task | files changed | what I (Rabin) reviewed or tested
--- | --- | --- | ---
2026-11-29 | Compared repo, Downloads and USN_PhD copies of nea_table_extractor.py against README features (Claude Code) | none | Read the comparison; confirmed with my own disk search that NEApdfdataextractorv1.py does not exist
2026-11-29 | Added project setting denying Read of **/*.pdf (Claude Code) | .claude/settings.json | Approved the file content before saving
2026-11-29 | Replaced repo nea_table_extractor.py with newest working version from Downloads (Claude Code copied file, no code edits) | nea_table_extractor.py | Reviewed the git diff; test run blocked by Smart App Control on numpy/pandas
2026-11-29 | Removed unused pandas import and pandas from install line; Excel writing was already openpyxl-only (Claude Code) | nea_table_extractor.py, AI_USE_LOG.md | Reviewed diff; ran 2016 p146-147, 2019 p217-224 and 2022 p202-206; Claude compared outputs with Sample Output: 2016 identical, 2022 same tables without the stray heading table
2026-11-29 | Added .gitignore for Data/Output/ and Python cache files (Claude Code) | .gitignore, AI_USE_LOG.md | Approved the file content before saving; checked git status
2026-11-29 | Replaced Sample Output 2022 xlsx with new extractor output that drops the false 'A YEAR IN REVIEW FISCAL' heading table (Claude Code copied file) | Sample Output/7. NEA Annual Report_2022_tables.xlsx, AI_USE_LOG.md | Approved the copy; Claude checked: same 5 sheets (Page 202-206), 'YEAR IN REVIEW' hits 5 -> 0, hashes match
2026-12-01 | Added MIT licence, Copyright (c) 2026 Rabin Shrestha (Claude Code) | LICENSE, AI_USE_LOG.md | Approved the full licence text before commit
2026-12-01 | Stopped tracking the 10 NEA report PDFs in Data/ (git rm --cached; files kept on disk) and added Data/*.pdf to .gitignore (Claude Code) | .gitignore, Data/*.pdf (untracked), AI_USE_LOG.md | Reviewed .gitignore diff and git status; Claude confirmed all 10 PDFs still in Data/
2026-12-01 | Stopped tracking duplicate root Output/ folder (git rm --cached; file kept on disk) and added /Output/ to .gitignore (Claude Code) | .gitignore, Output/1. NEA Annual Report_2016_tables.xlsx (untracked), AI_USE_LOG.md | Reviewed .gitignore diff and git status; approved after Claude confirmed identical cell values (hashes differed only by file metadata)
2026-12-01 | Rewrote README.md to describe only what nea_table_extractor.py does now; listed docstring/banner claims that disagree (Claude Code) | README.md, AI_USE_LOG.md | Reviewed full draft and diff; requested 3 wording edits (NEA download source, month names, licence note); checked UTF-8 without BOM and diff stat
