# NEA Annual Report Table Extractor

Extracts tables from Nepal Electricity Authority (NEA) Annual Report PDFs into a formatted Excel workbook.

## What it does

`nea_table_extractor.py` is a command-line script. When you run it, it asks three things:

1. **Folder.** The folder where the NEA report PDFs are saved. Press Enter to use the current folder.
2. **Report.** It lists the PDFs in that folder with numbers. You pick one by its number.
3. **Pages.** One page (`45`), a list (`45,46,47`) or a range (`45-48`). You can mix them, for example `45,47-49`.

For each page, the script prints a short preview of the tables it found in the terminal. It then saves the Excel file. At the end it asks whether you want to extract from another report in the same folder.

## Requirements and install

- Python. Tested on 3.12.
- Two libraries:

```
pip install pdfplumber openpyxl
```

Tested versions: pdfplumber 0.11.11, openpyxl 3.1.5.

## Getting the reports

This repository does not include the NEA PDFs. Download the Annual Reports from the NEA website (https://nea.org.np/annual_report lists most years; recent reports may be on NEA directorate pages) and save them in one folder. For example, use a `Data/` folder in the repository. PDFs in `Data/` and the `Data/Output/` folder are git-ignored.

## Usage

```
python nea_table_extractor.py
```

Example session (paths and file names are made up):

```
  Folder where the NEA reports (PDFs) are saved
  (e.g.  D:\NEA Reports   — press Enter for the current folder): D:\NEA\Data

  PDF files in D:\NEA\Data:
      1.  1. NEA Annual Report_2016.pdf   (12.3 MB)
      2.  4. NEA Annual Report_2019.pdf   (15.8 MB)

  Choose a report by number [1–2]: 1

  ✔  Opened: 1. NEA Annual Report_2016.pdf  (220 pages)

  Page number(s) to extract [1–220]
  (e.g.  45   or   45,46,47   or   45-48): 146-147

  (preview of each page's tables)

  ✔  Saved: D:\NEA\Data\Output\1. NEA Annual Report_2016_tables.xlsx

  Extract from another report in this folder? (y/n): n
```

**Which page number to enter:** the page's position in the PDF file. The first page of the file is page 1. This is the number your PDF viewer shows in its page box. It is often different from the page number printed on the page. The code uses `page = pdf.pages[page_number - 1]`.

## How tables are found

For each page, the script tries three pdfplumber settings in this order and stops at the first one that finds a table:

1. `lines`: rows and columns from drawn lines.
2. `lines+text_h`: columns from drawn lines, rows from text position.
3. `text+text`: rows and columns from text position.

A result counts as a table only if it has at least 2 rows and 2 columns, at least 4 filled cells, and at least 2 rows with 2 or more values (`is_real_table`). This drops page banners and headings that pdfplumber reads as tables.

If none of the three settings finds a table, a text fallback runs:

- It keeps lines of 140 characters or less that contain a digit or an NEA keyword (for example S.N, Province, GWh, MW, NRs, IPP, Total, Import, Export, or the month names Shrawan, Bhadra, Ashwin and Kartik).
- It looks for gaps of 3 or more spaces. A gap position that appears in at least 35% of the kept lines (and at least 2 lines) becomes a column break.
- If no column breaks are found, each line becomes one cell.

The strategy used for each page is shown in the preview and in the Excel sheet.

## Settings

The values above can be changed without editing the code. Copy `settings.example.json` to `settings.json` in the same folder as the script and edit it. You only need to include the values you want to change.

| Key | Default | Meaning |
|---|---|---|
| `strategies` | `["lines", "lines+text_h", "text+text"]` | Which pdfplumber settings to try, in order |
| `min_rows`, `min_cols` | `2`, `2` | Minimum table size (`min_rows` also applies to the text fallback) |
| `min_filled_cells` | `4` | Minimum non-empty cells for a real table |
| `text_fallback_keywords` | see example file | Text fallback keeps lines matching any of these (regex, case-insensitive; write `\` as `\\` in JSON) |
| `max_line_length` | `140` | Text fallback drops longer lines |
| `column_gap_threshold` | `0.35` | Share of kept lines a gap must appear in to become a column break |
| `min_gap_rows` | `2` | Minimum number of lines a gap must appear in |

At start-up the script prints one line saying whether it used the defaults or `settings.json`, and which values were changed. Without `settings.json`, the defaults in the table are used. If the file cannot be read, all defaults are used. An invalid value or unknown key is skipped with a short warning, and the default is used for that value.

`settings.json` is not tracked by git. `.claude/settings.json` is a different file (Claude Code settings).

## Output

- File: `<folder>/Output/<pdf name>_tables.xlsx`. The `Output` folder is created if needed.
- An existing file with the same name is overwritten.
- One sheet per page, named `Page N`.
- Rows 1–2: source file name, page number and extraction strategy.
- Tables start at row 4. If a page has more than one table, each is labelled `Table k`, with a gap between tables.
- Sheet tab is navy when the page has data and grey when it has none. A page with no data says "No table data found on this page."
- Formatting: Arial 9. The first row of each table is the header (navy fill, white bold text). Data rows are striped. Numbers are right-aligned. Thin borders on all cells.
- The table's header row is frozen. If a sheet has several tables, the freeze is at the last table's header. Column widths are set from the content, between 8 and 45.

See `Sample Output/` for example workbooks.

## Tested on

- 2016 report, pages 146–147. Output matches `Sample Output/1. NEA Annual Report_2016_tables.xlsx`.
- 2019 report, pages 217–224.
- 2022 report, pages 202–206. Output matches `Sample Output/7. NEA Annual Report_2022_tables.xlsx`. The false "A YEAR IN REVIEW" heading table is no longer produced.

Other years and pages have not been checked.

## Known limitations

- A table that runs over several pages is not merged. Continuation pages lose the column headers.
- Page headers and footers are not stripped.
- Some date cells hold several values in one cell.
- The text fallback is a heuristic. Check its output by hand.
- No OCR. Scanned PDFs (images of pages) will not give tables.

## Repository contents

- `nea_table_extractor.py`: the extractor script.
- `settings.example.json`: all adjustable settings with their defaults (see Settings).
- `Sample Output/1. NEA Annual Report_2016_tables.xlsx`: example output, 2016 report, pages 146–147.
- `Sample Output/7. NEA Annual Report_2022_tables.xlsx`: example output, 2022 report, pages 202–206.
- `README.md`: this file.
- `LICENSE`: MIT licence.
- `AI_USE_LOG.md`: log of AI assistance used in this project.
- `CLAUDE.md`: working rules for the Claude Code AI assistant.
- `.claude/settings.json`: Claude Code project settings.
- `.gitignore`: files git does not track (report PDFs, output folder, Python cache, personal `settings.json`).

## Planned (not yet implemented)

An option to start each table at a chosen column header (such as S.N.) with a fixed number of columns; an option to read HTML tables from a web page; tests on other agencies' reports.

## Licence

MIT. See `LICENSE`.

The NEA reports are published by the Nepal Electricity Authority and are not part of this repository or its licence. Cite NEA as the source of any figures extracted with this tool.

## Author

Rabin Shrestha.

AI assistance used in this project is logged in `AI_USE_LOG.md`.
