---
name: excel-table-generator
description: Generate customized, professionally styled Excel (.xlsx) spreadsheets on demand with dynamic formulas, realistic sample data, and clean formatting. Use whenever the user asks to create, generate, design, or build a table, spreadsheet, tracker, budget, comparison matrix, or academic paper comparison table (such as 生成表格, 做个表格, 排期表, 预算表, 竞品对比表, 论文对比表, Excel模板), unless they explicitly request Google Sheets or a chat-only Markdown table.
---

# Excel Table Generator

Generate tailored, ready-to-use Excel (`.xlsx`) workbooks from natural-language requirements, combining structured schemas, dynamic formulas, realistic sample data, and clean visual formatting.

## When to Use

- The user asks to create, design, or generate a table or spreadsheet without specifying another format.
- Project and task management tables: schedules, milestone plans, progress trackers, and to-do lists.
- Financial and statistical tables: budgets, expense or reimbursement logs, KPI summaries, and data rollups.
- Comparison and organization tables: competitor analyses, solution/vendor selection matrices, and information ledgers.
- Academic literature reviews: paper comparison tables (论文对比表) summarizing methods, datasets, metrics, strengths, and limitations.
- Skip this skill when the user explicitly requests Google Sheets, CSV, or an inline Markdown table in chat.

## Steps

### 1. Assess Complexity and Confirm Schema When Needed

- For straightforward requests (single sheet, clear columns, standard layout), proceed directly to generating the Excel file.
- For complex requests (multi-sheet workbooks, custom scoring weights, specialized research dimensions, or ambiguous scope), present a brief proposed outline of sheets, columns, and key formulas first, and wait for user confirmation before generating the file.

### 2. Design the Table Blueprint by Type

Adapt the default columns and structure to the request type while keeping column names in the same language as the user's prompt.

- **Project and task management**: Include ID, Task/Milestone, Owner, Priority, Status, Start Date, Due Date, Progress (%), and Notes. Add a top or side KPI summary using `COUNTA`, `COUNTIF`, and `AVERAGE` for total tasks, completed count, and overall progress.
- **Finance and statistics**: Separate raw input columns from calculated columns. Include dynamic formulas (`SUM`, `AVERAGE`, `SUMIF`, share of total, budget variance) and apply proper number formats (currency, percentage, thousands separators).
- **Comparison and organization**: Keep attributes symmetric across all compared items. When evaluating options, add a weighted score row or column using `SUMPRODUCT` plus a concise summary or recommendation column.
- **Paper comparison table (论文对比表)**: Default to Paper Title / Citation, Year / Venue, Research Problem, Core Method / Architecture, Datasets / Benchmarks, Key Metrics / Results, Strengths, Limitations, and Notes. Prioritize readable multi-line layout with generous column widths and text wrapping.

### 3. Populate Sample Data or User Data

- If the user provides real data, files, or paper details, populate those exact facts without inventing figures or citations.
- If the user only describes the table requirement (and does not explicitly ask for a blank template), fill 3 to 6 realistic, domain-appropriate sample rows so formulas, formatting, and layout are immediately clear and easy to overwrite.

### 4. Build and Style the `.xlsx` File

Write a Python script using `openpyxl` to build the workbook, save it to the sandbox output directory, and display it to the user with `google:show_file`.

- **Typography and color**: Use a clean sans-serif font (e.g., `Arial` or `Microsoft YaHei` for Chinese content) at 10-11pt for body cells and 11pt bold for headers. Use a restrained palette such as dark navy header fill (`#1F4E78`) with white bold text, subtle zebra striping (`#F7F9FC`) on alternating rows, and light gray borders (`#D9D9D9`).
- **Usability**: Freeze header panes (`freeze_panes`) and enable auto-filter on the main table range.
- **Sizing and wrapping**: Enable `wrap_text=True` for descriptive columns (especially in paper comparison and notes columns). Compute column widths by counting CJK characters as 2 units and ASCII characters as 1 unit, clamped to sensible min/max bounds, and set explicit row heights for wrapped multi-line rows so text is never clipped.
- **Conditional formatting**: Apply subtle conditional formatting where helpful, such as status highlights (completed, in progress, delayed), negative budget variance alerts, or data bars for progress and scores.

### 5. Verify Before Delivering

- Confirm all calculated cells use standard English Excel formula names (`SUM`, `AVERAGE`, `COUNTIF`, `SUMIF`, `SUMPRODUCT`) so they evaluate cleanly in all Excel locales.
- Verify the generated `.xlsx` file opens cleanly and contains the expected sheets, headers, sample rows, and formulas.
- In the response, briefly summarize the sheet structure and built-in formulas, and remind the user if placeholder sample rows were included for easy replacement.

## Gotchas

- Never hardcode totals, averages, percentages, or counts; always use live Excel formulas.
- Naive `len(text)` column width calculation truncates Chinese text. Always weight CJK characters at 2x when sizing columns.
- Avoid heavy borders or bright rainbow fills across every cell; reserve strong color strictly for headers, summary rows, and status indicators.
- Do not fabricate citations, benchmark numbers, or financial figures when the user asks to organize real papers or real data.
