# MOPS 董事會通過日期爬蟲

這個腳本會從公開資訊觀測站的 `單一公司案例文件查詢及下載` 頁面抓出：

- `通過財務報告之日期及程序`
- `董事會通過日期`，並正規化成西元 `YYYY-MM-DD`

## 解析邏輯

- `108Q1` 起，也就是西元 `2019Q1` 起：
  直接解析 inline XBRL HTML 中的 `tifrs-notes:DateAndProceduresOfAuthorisationForIssueOfFinancialStatements`
- `107Q4` 前，也就是西元 `2018Q4` 以前：
  先從舊版主表頁追到附註清單，再下載 PDF，從附註第 `二、通過財務報告之日期及程序` 段落抽取日期

## 需求套件

```bash
pip install -r requirements.txt
```

## 常用指令

單一公司測試新版與舊版：

```bash
python mops_board_approval_scraper.py --company-id 2330 --period 114Q4 --period 107Q4
```

批次跑目前資料夾唯一的 Excel 名單：

```bash
python mops_board_approval_scraper.py
```

指定 Excel 檔與工作表：

```bash
python mops_board_approval_scraper.py --company-file 公司清單.xlsx --sheet-name 工作表2
```

先小量測試：

```bash
python mops_board_approval_scraper.py --company-id 2330 --limit-per-company 3
```

## 輸出欄位

- `company_id`
- `roc_year`
- `gregorian_year`
- `quarter`
- `period`
- `report_type`
- `regime`
- `parser_mode`
- `board_approval_date`
- `approval_text`
- `query_url`
- `note_list_url`
- `document_url`
- `error`

CSV 會輸出到 `outputs/mops_board_approval.csv`，編碼是 `utf-8-sig`，可直接用 Excel 開。
