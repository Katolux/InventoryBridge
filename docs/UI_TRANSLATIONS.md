# UI Translation Approach

InventoryBridge should support English and German interface text through a small application-owned
translation dictionary.

This translation layer applies only to the web app interface. It must never translate, normalize, or
modify content read from an uploaded Excel workbook.

## Scope

Translate app-owned text only:

- labels
- buttons
- navigation
- headings
- validation messages
- status messages
- empty-state text
- export/session interface messages

Do not translate or modify workbook-owned content:

- Excel sheet names
- item names
- category names
- supplier names
- Excel headers
- formulas
- notes or labels typed into the workbook
- any other text inside the uploaded workbook

## Dictionary Shape

Use stable message keys in templates and views. Store translations by locale:

```python
UI_TRANSLATIONS = {
    "en": {
        "app.title": "Inventory Bridge",
        "nav.upload": "Upload workbook",
        "nav.resume": "Resume inventory",
        "nav.exports": "Reports and exports",
        "upload.title": "Upload Workbook",
        "upload.original_unchanged": "The original workbook will be stored unchanged.",
        "upload.workbook_label": "Excel workbook",
        "upload.start_session": "Start inventory session",
        "inventory.title": "Inventory",
        "inventory.placeholder": "Resumable session workspace placeholder",
        "inventory.sessions": "Sessions",
        "inventory.no_sessions": "No inventory sessions yet.",
        "export.title": "Reports and Exports",
        "export.placeholder": "Export and difference report workflows will be added in a later phase.",
    },
    "de": {
        "app.title": "Inventory Bridge",
        "nav.upload": "Arbeitsmappe hochladen",
        "nav.resume": "Inventur fortsetzen",
        "nav.exports": "Berichte und Exporte",
        "upload.title": "Arbeitsmappe hochladen",
        "upload.original_unchanged": "Die originale Arbeitsmappe wird unveraendert gespeichert.",
        "upload.workbook_label": "Excel-Arbeitsmappe",
        "upload.start_session": "Inventursitzung starten",
        "inventory.title": "Inventur",
        "inventory.placeholder": "Platzhalter fuer eine fortsetzbare Inventursitzung",
        "inventory.sessions": "Sitzungen",
        "inventory.no_sessions": "Noch keine Inventursitzungen vorhanden.",
        "export.title": "Berichte und Exporte",
        "export.placeholder": "Export- und Differenzberichtsfunktionen werden in einer spaeteren Phase ergaenzt.",
    },
}
```

The exact storage location can be decided during implementation. Reasonable options include:

- `app/translations.py` for a simple module-level dictionary
- `app/services/translations.py` if locale selection needs service-level behavior
- JSON files under `app/translations/` if non-developers will maintain copy later

For the current scaffold, a Python dictionary is sufficient.

## Locale Selection

Start with two locales:

- `en`
- `de`

German is the default interface language for the V1 pilot. English remains available through the
language selector and is also the fallback when:

- the selected locale is unsupported
- a translation key is missing in the selected locale

Possible later selection mechanisms:

- query parameter such as `?lang=de`
- session-stored user preference
- browser `Accept-Language` fallback

Keep locale handling independent from workbook parsing. The active UI language must not affect workbook
reading, detected sheet names, detected headers, exported workbook text, or formulas.

## Template Usage

Templates should call a helper instead of hard-coding app text. Example:

```jinja
<a href="{{ url_for('upload.upload_form') }}">{{ t("nav.upload") }}</a>
```

The helper should return the requested locale value, then fall back to English, then fall back to the
message key itself.

## Dark Mode

Dark mode is also app-interface-only. It may change colors, contrast, and UI styling, but it must not
alter generated workbook content or workbook formatting.

Initial implementation can use CSS variables:

```css
:root {
  color-scheme: light;
  --page-bg: #f5f7f8;
  --text: #182026;
  --panel-bg: #ffffff;
}

[data-theme="dark"] {
  color-scheme: dark;
  --page-bg: #111820;
  --text: #eef3f6;
  --panel-bg: #18232d;
}
```

The selected theme can later be stored in the session or browser storage. Theme selection must only
affect Flask templates and static CSS.

## Safety Rule

The translation and theme layers are presentation concerns. They must never write to uploaded workbook
files, exported workbook copies, detected workbook metadata, or inventory values.
