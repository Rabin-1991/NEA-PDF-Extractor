# Working rules for this repo

## Saving usage
- Never open or read PDF files directly. To check extraction, run the Python script and read only the Excel/CSV output or a short summary.
- Read only the files needed for the current task. Ask before reading anything larger than 100 KB.
- Keep answers short. Show diffs, not whole files.
- When a task is finished, remind me to type /clear before starting the next one.

## Review and safety
- Explain each change in one or two lines before making it.
- Never commit or push without asking me first.
- Don't delete files; tell me which ones and I will decide.

## AI-use log (needed for journal disclosure)
- After each completed task, append one line to AI_USE_LOG.md:
  date | task | files changed | what I (Rabin) reviewed or tested.
- Don't add separate AI_USE_LOG.md lines for pushes; mention the push in the next task's log line.

## Project facts
- The README was rewritten on 2026-12-01 to match the code. Never describe a feature as existing unless it is in the code and tested.
- The repo copy of nea_table_extractor.py is the current version (the Downloads copy is older).
