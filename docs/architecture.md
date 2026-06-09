# Architecture

## Design Goals

The project is designed around three core principles:

1. Workbook safety
2. Resumable inventory workflows
3. A year-sheet workbook model

Original Excel workbooks are treated as immutable source files. Inventory changes should never modify the uploaded workbook directly.

All modifications are written into newly generated workbook copies.

V1 intentionally optimizes for a year-sheet workbook structure instead of attempting to support every
possible Excel inventory layout.

---

## Architectural Overview

The application follows a layered Flask architecture using:

- Flask App Factory
- Blueprint-based routing
- Service layer separation
- Repository-based persistence
- SQLite session storage

Routes remain intentionally thin and delegate business logic to service modules.

---

## Flask App Factory

`app/__init__.py` exposes `create_app()`.

The app factory is responsible for:

- initializing Flask
- configuring storage paths
- initializing SQLite
- registering blueprints
- loading application configuration

---

## Blueprints

Routes are separated by workflow responsibility.

### `main_routes.py`

Landing page and primary navigation.

### `upload_routes.py`

Workbook upload and validation entry point.

### `inventory_routes.py`

Inventory session views, filtering, editing, and save operations.

### `export_routes.py`

Workbook-copy export generation, listing, and download endpoints.

---

## Service Layer

Services coordinate application workflows and isolate business logic from routing.

### `excel_reader.py`

Responsible for:

- workbook loading
- sheet inspection
- dynamic inventory-table detection
- header-pattern matching
- extraction of editable inventory data

### `excel_writer.py`

Responsible for:

- generating workbook copies
- preserving workbook structure and formatting
- writing updated inventory values
- timestamped export generation

### `inventory_service.py`

Responsible for:

- inventory session orchestration
- inventory state management
- filtering and search operations
- progress saving/loading

### `difference_report.py`

Reserved for a possible future reporting phase. It is not part of the required V1 pilot workflow.

---

## Repository Layer

Repositories own persistence logic and isolate database access from the service layer.

### `inventory_repository.py`

Responsible for:

- inventory session storage
- item persistence
- working-state retrieval
- save/resume operations

SQLite is intentionally used for simplicity, portability, and local-first operation.

---

## Workbook Safety Model

The V1 intended workflow is:

```text
1. Upload workbook
2. Store original workbook in data/uploads/
3. Scan workbook without modification
4. Detect available year sheets
5. Select the active year sheet
6. Detect stacked inventory sections in the active sheet
7. Extract editable inventory data
8. Save working state in SQLite
9. Generate updated workbook copy
10. Write changes only to the selected active sheet in the copy
11. Store exported workbook in data/exports/
```

At no point should the original workbook be modified.

---

## Inventory Detection Strategy

V1 inventory detection should not rely on:

- fixed row numbers
- a single hard-coded active sheet
- globally fixed section positions

Instead, workbook scanning should identify year-named sheets, let the user choose the active inventory
year, and detect stacked inventory sections in that selected sheet using configurable header patterns.

Examples:

```text
Artikel / Menge / Einheit / Preis
Name / Bestand / Einheit
Product / Quantity / Unit
```

The V1 reader service should support:

- multiple year sheets in one workbook
- one active selected year sheet per inventory session
- multiple vertically stacked inventory sections in the active sheet
- manually maintained rows with sparse or irregular content
- header-pattern detection rather than fixed row-number detection

V1 explicitly does not target every possible Excel inventory format. For example, a workbook model with
one sheet per product category should be treated as a future adapter concern, not part of the first
parser implementation.

---

## Version Roadmap

### V1

Status: pilot-ready.

V1 solves the current workplace workflow:

- upload the existing workbook
- select an existing year or create a new year from a template sheet
- count inventory on a tablet-friendly interface
- save and resume local sessions
- export a new workbook copy while preserving the source workbook
- run from a packaged Windows executable

### Future Ideas

Possible later work includes reports, graphs, offline operation, long-term comparisons, multi-year
analytics, and advanced deletion. None of these are required for the V1 pilot.

---

## UI Philosophy

The web interface is intended primarily for Android tablet usage during inventory sessions.

The interface should prioritize:

- fast search
- simple filtering
- large touch-friendly controls
- minimal navigation complexity
- quick quantity editing
- session continuity

The application acts as a safer and more efficient interface layer on top of existing Excel workflows rather than replacing them.
