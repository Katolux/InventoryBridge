# InventoryBridge

InventoryBridge is a Flask-based inventory management tool developed to simplify a real inventory workflow in a restaurant environment.

## Background

The project originated from a practical problem observed in daily operations.

Inventory counts were performed manually using paper sheets and later transferred into Excel. This process was repetitive, time-consuming, and prone to transcription errors.

Rather than replacing the existing Excel system, the goal was to create a bridge between the familiar Excel workflow and a more efficient tablet-friendly interface.

## Solution

InventoryBridge allows users to:

- Load an existing inventory workbook.
- Select an existing inventory year or create a new inventory year from a previous sheet.
- Perform inventory counts from a tablet, phone, or computer.
- Search and filter inventory items quickly.
- Save and resume inventory sessions.
- Export a new Excel workbook while preserving the original file.

The original workbook is never modified.

## Key Design Principles

- Preserve existing business workflows.
- Minimize training requirements.
- Remain compatible with Excel-based inventory processes.
- Generate new workbook copies rather than modifying source files.
- Support real-world use by non-technical users.

## Technologies

- Python
- Flask
- SQLite
- OpenPyXL
- Pandas
- HTML/CSS
- PyInstaller

## What I Learned

This project was developed as part of my transition into software and IT.

The primary learning objectives included:

- Working with Excel data programmatically.
- Understanding workbook structure and export workflows.
- Building web applications with Flask.
- Designing software around real business requirements.
- Using AI-assisted development tools effectively while maintaining understanding and control of the codebase.
- Packaging and deploying Python applications for non-technical users.

## Current Status

Pilot-ready.

The application is currently being tested in a real workplace environment to validate usability and workflow improvements.

## Future Ideas

Potential future improvements include:

- Inventory difference reports.
- Historical inventory comparisons.
- Price trend analysis.
- Category summaries and dashboards.
- Offline draft protection.
- Multi-company support.

These features are intentionally outside the scope of the current pilot release.

## Confidentiality

The public repository contains only sample data.

Real inventory files, pricing information, session databases, exported workbooks, and other business-specific information are excluded from the repository.
