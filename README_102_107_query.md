# Legacy 102-107 Query-Page Scraper

This document covers `mops_board_approval_102_107_query_scraper.py`.

## Scope

- ROC years `102-107`
- Query-page HTML only
- Excludes `IFRSs`-before pages such as `t147sb02`
- Uses the rendered `通過財報之日期及程序` row inside the query page

## Install

```bash
pip install -r requirements.txt
```

## Examples

Single company sample:

```bash
python mops_board_approval_102_107_query_scraper.py --company-id 1309 --period 107Q4 --period 103Q4 --period 102Q4
```

Batch run from the only `.xlsx` file in the current directory:

```bash
python mops_board_approval_102_107_query_scraper.py
```

Explicit Excel file and sheet:

```bash
python mops_board_approval_102_107_query_scraper.py --company-file 公司清單.xlsx --sheet-name Sheet1
```

## Output

- CSV: `outputs/mops_board_approval_102_107_query.csv`
- Checkpoint: `outputs/mops_board_approval_102_107_query.csv.completed.txt`

The CSV columns match the main scraper output format.
