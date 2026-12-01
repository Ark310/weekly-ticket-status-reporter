# Weekly Ticket Status Reporter

A small Tkinter tool that turns two ticket exports into the weekly delivery-status workbook: how many open tickets are delayed, on time, waiting for a target date, and how that changed since last week.

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-150458?logo=pandas&logoColor=white)
![openpyxl](https://img.shields.io/badge/Excel-openpyxl-217346?logo=microsoftexcel&logoColor=white)
![Tkinter](https://img.shields.io/badge/GUI-Tkinter-3776AB)
![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)
![Built with Claude Code](https://img.shields.io/badge/Built%20with-Claude%20Code-D97757?logo=anthropic&logoColor=white)

<!-- showcase:banner:start -->
> 🧭 Part of **Abdul Raqeeb Khatri's portfolio**: [📂 Hub](https://github.com/Ark310/portfolio) · [🌐 Site](https://portfolio.khatris.ca) · [💼 Experience](https://github.com/Ark310/experience)
<!-- showcase:banner:end -->

## Overview

Every week the support lead reported on the open enhancement and bug backlog: how many tickets were past their internal target date and by how much, how many were on track, how many still had no date, and where the delays sat by project and client. The numbers came from a pivot table rebuilt by hand from the portal's export each week.

This tool reproduces that pivot in one click. Pick the main open-tickets export and the overdue export, type in last week's five headline numbers, and it writes a four-sheet workbook with the week-over-week change already calculated.

<!-- showcase:why-impact:start -->
## 💡 Why I Built It

Each week the support lead rebuilt a pivot table by hand to report delayed, on-time and undated tickets.

## 📈 Impact

- The weekly pivot became one click, with week-over-week change already calculated.
- Fixed a bucket bug inherited from the manual pivot: tickets 121–150 days late had been reported in the wrong bucket.

`4-sheet workbook` · `1 click`
<!-- showcase:why-impact:end -->

## Features

- **Delay buckets**: days past the internal target date, grouped as On Track, 1–14, 15–30, 31–60, 61–90, 91–150, 151–200 and 201+ days, plus *No Internal Target Date*.
- **Report-ready filtering**: drops parked tickets, tickets in New / Clarification Required / Pending Client Approval / Pending Client UAT, and the company's own internal organization (`INTERNAL_ORG_FILTER`).
- **Pending vs. no date**: undated tickets still in scoping or estimating count as *pending assignment*. Undated tickets past scoping count as *no date*.
- **Week over week**: last week's figures are entered in the GUI. The report shows the % change and each metric's share of the total.
- **Four sheets**: *Weekly Metrics*, *Project Breakdown* (on track / delayed / no date per project), *By Organization* and *Status Distribution* (from the overdue export).
- **Tolerant loader**: `.csv` (UTF-8, Latin-1 or CP1252), `.xlsx` / `.xlsm` and `.xls`.

## Tech Stack

Python 3.10+ · pandas · openpyxl (xlrd for legacy `.xls`) · Tkinter

## Architecture

```mermaid
flowchart LR
    F1["Main open-tickets export"] --> L["load_file()"]
    F2["Overdue export"] --> L
    G["GUI: last week's 5 numbers"] --> R
    L --> B["bucket_days()<br/>days past internal target date"]
    B --> R["run_report()<br/>filters, counts, pivots"]
    R --> X[["Weekly workbook<br/>Weekly Metrics / Project Breakdown /<br/>By Organization / Status Distribution"]]
```

## Getting Started

```bash
git clone https://github.com/Ark310/weekly-ticket-status-reporter.git
cd weekly-ticket-status-reporter
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
python weekly_ticket_reporter.py
```

## Configuration

- `INTERNAL_ORG_FILTER`: organization name (case-insensitive substring) to exclude, e.g. your own company.
- `STATUS_REMOVE` and `SCOPING`: status names used by your portal.
- Column positions follow the portal's export layout: D = project, E = organization, K = status, Z = internal target date, AA = parked flag. Adjust the `iloc` indexes in `run_report()` if your export differs.

## Project Journey

| Date | Step |
|---|---|
| 2026-01-30 | First working version (`Weekly Report Automation Test/script.py`): its bucket logic is marked "EXACT MATCH", written to mirror the existing manual pivot. |
| 2026-05-26 | Portfolio pass: hard-coded company name moved to `INTERNAL_ORG_FILTER`, sheets renamed from Part1–4, bare excepts narrowed, `requirements.txt`. |
| 2026-09 | v3 rebuild: dated history and this README. |

**Bucket fix (Sep 2026):** the original mirrored the manual pivot exactly, including its off-by-range threshold: *91–150 Days Delayed* only covered 91–120 days, so tickets 121–150 days late were reported under *151–200*. `bucket_days()` now uses 150 as the upper bound, so every bucket matches its label.

History note: never under git. Commits were rebuilt from file modification times, with the company name replaced by a placeholder.

## 🤖 Built with AI

- **Original tool (January 2026):** written with ChatGPT. ChatGPT conversation logs were not kept, so there are no session counts.
- **Claude Code:** the May–June 2026 portfolio pass (configurable org filter, sheet names) and the September 2026 rebuild (dated history, sanitization scan: clean, this README).
- **Commits:** 4, each with a `Co-Authored-By: Claude` trailer. **Tests:** none. `python -m py_compile` passes.

## License

MIT, see [LICENSE](LICENSE).

<!-- showcase:footer:start -->
---

<p align="center"><a href="https://github.com/Ark310/portfolio">← Back to the portfolio hub</a> · <a href="https://portfolio.khatris.ca">Interactive site</a> · <a href="https://github.com/Ark310/experience">Experience</a></p>

**Related projects:** [Weekly Time Reports](https://github.com/Ark310/weekly-time-reports) · [Resource Matrix](https://github.com/Ark310/resource-matrix) · [Support Portal Dashboard Widgets](https://github.com/Ark310/support-portal-dashboard-widgets)
<!-- showcase:footer:end -->

## Author

**Abdul Raqeeb Khatri** · [GitHub @Ark310](https://github.com/Ark310)
