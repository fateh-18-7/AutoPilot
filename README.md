# AutoPilot: Regulatory Reporting Automation Proposal

An audit of the manual tasks in a monthly regulatory reporting workflow, with five automation proposals in Excel VBA, Excel formulas and SQL.

## Problem

Copy-paste, manual duplicate checks, FX lookups and last-minute field checks take hours every month and cause most reporting errors. AutoPilot measures where that time goes and proposes specific fixes.

## Approach

1. **Task audit.** 10 recurring reporting tasks rated by time spent, error risk and how feasible they are to automate.
2. **Top 5 solutions,** each with working code or formulas:

| Task | Solution | Tool |
|---|---|---|
| T-001 Data import | One-click CSV import into the report template | Excel VBA macro |
| T-002 Duplicate detection | `COUNTIF` flag with conditional formatting, plus a SQL `GROUP BY ... HAVING` check | Excel / SQL |
| T-004 FX conversion | Lookup against a monthly rate table | Excel `VLOOKUP` |
| T-005 Mandatory fields | Single readiness cell: "fields missing, do not submit" or "ready" | Excel `COUNTBLANK` |
| T-010 Source vs report reconciliation | Join source and report, flag variances above 5% | SQL |

3. **Impact estimate.** A before/after comparison of time and error risk.

## Estimated impact

| Measure | Estimate |
|---|---|
| Manual hours before | 10.5 hrs/month |
| Hours after automation | 0.62 hrs/month |
| Time saved | ~9.9 hrs/month (~94%), ~119 hrs/year |
| Critical error-prone tasks automated | 4 of 4 |

These figures are planning estimates for an illustrative workflow, not measured results.

## Files

- `AutoPilot_Process_Automation_Proposal.xlsx`: task audit, solutions and impact model
- `AutoPilot_SUMMARY.pdf`: project summary

**Tools:** Excel VBA, Excel formulas, SQL
