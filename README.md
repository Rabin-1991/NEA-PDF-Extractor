# NEA Annual Report Data Extractor & Matrix Reconstructor

A specialized, high-accuracy data engineering pipeline built in Python to extract structured tabular generation data from the Nepal Electricity Authority (NEA) Annual Review PDFs. This pipeline is specifically designed to isolate table boundaries, strip out corporate page frames, eliminate background artifacts, and programmatically reconstruct fragmented multi-line cell text wraps into a single, cohesive, professionally formatted Excel workbook (`.xlsx`).

## The Engineering Problem

National grid data, generation profiles, and independent power producer (IPP) records within public utility reports like those from the NEA are frequently distributed as static PDF files. When trying to extract these tables programmatically for power system stability simulations, grid modeling, or demand forecasting, standard parsers face two major structural challenges:

1. **Ghost Elements & Border Noise:** Corporate banners, page margins, running headers, and footers are captured by geometric text engines, creating offset columns and shifting the underlying matrix data out of alignment.
2. **Multi-line Text Wrapping:** Long descriptive strings (such as developer names and project locations) wrap across multiple rows inside a single cell block. Standard extraction tools interpret each text wrap as a brand-new row, leaving numerical parameter cells blank and fracturing the continuity of your data rows.

This utility implements a custom topological column slicing framework combined with a **Serial-Number-Driven Parent/Child Merging Algorithm** to repair cell segmentations natively.

---

## Features

- **Strict Table Isolation:** Automatically targets and anchors the real structural matrix using the `S.N.` column index, slicing exactly 6 columns from that anchor point and trimming off ghost outer page elements.
- **Smart Multi-line Cell Reconstruction:** Evaluates the row structures. If a text string does not begin with an independent serial index or a dedicated subtotal phrase, the logic automatically processes it as a text wrap and merges the string pieces upward into the correct parent record.
- **Global Page Header Stripping:** Clears out repeating column headers, page numbers, and fiscal year tags across multi-page document tables.
- **Professional Engineering Layout:** Automatically generates native Excel sheets (`.xlsx`) using `openpyxl`, forcing typography rules to **Times New Roman (11pt)**, applying clean cell grid borders, bolding titles, right-aligning numerical data, and dynamically auto-fitting column widths to eliminate text clipping.

---

## Repository Structure

```text
├── NEApdfdataextractorv1.py   # Core Python automated extraction program
├── 4. 2018-2019.pdf           # Sample input NEA Annual Report PDF
├── 5. 2019-2020.pdf           # Sample input NEA Annual Report PDF
├── 4. 2018-2019_217-224.xlsx  # Perfect, isolated extracted Excel output
└── README.md                  # Detailed documentation profile