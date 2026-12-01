# Report templates

These are the shared Word, PowerPoint and Excel templates for German (`d`), French (`f`) and Italian (`i`). Keep their filenames: the application selects them by report language.

The application copies missing files into each project's own `templates/` folder using `program/project-setup.json`. Exports use the project's copy first and fall back to these bundled templates when necessary. Updating these shared files does not overwrite an existing project's customised template.

Keep personal/project-specific template changes in the project's `templates/`. This installation folder is replaced when you sync a new version.

## ASA v2 Word reports

The German and French files `Vorlage IST-Aufnahme-Bericht v2 DE.docx` and `Vorlage IST-Aufnahme-Bericht v2 FR.docx` are editable, anonymised report layouts. The cover, section titles, chapter titles, confidentiality text and page numbering are native Word content. Their files contain no project data. Word styles control the headings, lists, contents entries and table text.

Keep each marker in its own body paragraph, as ordinary text in a single run. The export replaces the whole paragraph. You can edit the text and layout around it.

| Location | Markers |
| --- | --- |
| Cover and front matter | `TITLE_V2$$`, `CONTENTS_V2$$`, `GLOSSARY_V2$$`, `FRONT_V2$$` |
| Management summary and profile comparison | `SUMMARY_V2$$`, `COMPARISON_V2$$` |
| Each chapter, with `N` from 1 to 13 | `CHAPTERN_V2$$`, `POSITIVEN_V2$$`, `IMPROVEN_V2$$`, `SOLUTIONSN_V2$$`, `PHOTOSN_V2$$` |
| Field observations in chapter 4 | `SAMPLES4_V2$$` |
| Optional chapters | `BEGIN12_V2$$` and `END12_V2$$` enclose all of chapter 12. The matching `BEGIN13_V2$$` and `END13_V2$$` enclose chapter 13. |
| Agreed action plan | `ACTIONPLAN_V2$$` |

For example, chapter 3 uses `POSITIVE3_V2$$` for positive findings. Keep the native heading bookmarks used in the linked contents, including `asa_foreword`, `asa_summary`, `asa_profile`, `asa_ch1` through `asa_ch13`, and `asa_actions`. The `Contents`, `ListText`, `Light`, `TableHeader` and `TableBody` paragraph styles apply to generated report content.
