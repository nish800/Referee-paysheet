# Referee-paysheet
An Excel VBA–driven paysheet system for 120+ employees that automates roster ingestion, structures data into daily paysheets, computes referee workloads, and supports accurate payroll processing, reducing manual effort by approximately 5 hours per week.

## Workbook Structure
The workbook is organised into clearly defined sheets, each with a specific responsibility.

## Start
Entry point for the workbook. Contains navigation controls and high-level instructions for using the system.

## Roster
Input sheet where weekly or daily rosters are pasted or imported.
This sheet supports multiple competition types (e.g. Juniors, Seniors, representative competitions) and is the sole source of truth for assignments.
Key features:
  Flexible time handling (supports text, Excel time values, AM/PM overrides)
  Detection of special roles (e.g. supervisors, solo officials)
  Support for forfeits, finals, and round-specific logic

## Daily Paysheets (Mon – Sun)
Each day of the week has its own paysheet (e.g. Mon, Tue, Wed).
These sheets display:
  Referee names (one per row)
  Time-based assignment columns (e.g. 4:30 PM – 9:30 PM)
  Encoded game assignments per time slot
  Automatic aggregation of assignments per referee

Design principles:
  Imports are time-scoped: only time columns present in a roster upload are modified
  Existing data outside the imported time range is preserved
  Re-importing a roster cleanly corrects mistakes without wiping unrelated data

## Game Codes
Each assignment is stored as a compact game code representing:
  Court number
  Competition type (junior / senior)
  Special conditions (solo official, supervisor, forfeit, three-person crew)
  Finals indicators (semi-final / grand final)
These codes allow the system to remain compact while still retaining all information required for payroll calculations and reporting.

## Games Refereed
A normalised table that expands all daily paysheets into one row per referee per game.
This sheet acts as the analytical backbone of the system.
Used for:
  Cross-day validation
  Duplicate detection
  Weekly summaries
  Downstream reporting

## Ref Pays
Maps game codes to pay rates and calculates payments automatically based on:
  Role
  Competition level
  Game type
  Special conditions
This enables consistent, auditable payroll calculations without manual intervention.

## Summary
A management-facing dashboard that aggregates key metrics, including:
  Total games per referee
  Workload distribution
  Pay totals

## Automation & Design Philosophy
Built entirely in Excel VBA for portability and ease of use
Minimal manual editing required after initial roster import
Strong separation between raw data, processing logic, and reporting
Designed to be resilient to partial uploads, corrections, and late roster changes
