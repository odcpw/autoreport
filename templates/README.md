# Report templates

For the 125-question ASA self-assessment, send the company the blank [German](Selbstbeurteilung_Firmenversion_DE.xlsx) or [French](Selbstbeurteilung_Firmenversion_FR.xlsx) workbook. Import the returned copy in AutoBericht. Keep the V14 and V15 workbooks for existing projects.

These are the shared Word, PowerPoint and Excel templates for German (`d`), French (`f`) and Italian (`i`). Keep their filenames: the application selects them by report language.

The application copies missing files into each project's own `templates/` folder using `program/project-setup.json`. Exports use the project's copy first and fall back to these bundled templates when necessary. Updating these shared files does not overwrite an existing project's customised template.

Keep personal/project-specific template changes in the project's `templates/`. This installation folder is replaced when you sync a new version.
