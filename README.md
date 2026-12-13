# AutoBericht

Create safety reports with the local browser application and your own reusable library.

1. Run **start-autobericht.cmd**.
2. Choose your project folder in the application. Keep project folders separate from this installation.
3. For a new project, choose its language; the app creates the folders and copies the templates it needs.

## ASA assessment v2

New German and French projects use the ASA self-assessment. Enter responses directly or import the firm's Excel workbook. Reimport matches questions by ID. The assessment keeps the company answers, Suva ratings and internal notes in the project folder.

Write the management summary in chapter 0 and the report in chapters 1–10. Use **Include** and **Done** for material ready to publish. In **Project**, choose the format under **Word Export** or **PowerPoint Export**. The preview and both exports share that choice. The filenames include `-A` or `-B` so you can keep both versions.

- **A** pairs each finding with its recommendation and priority. The assessment questions stay in the editor.
- **B** groups the reviewed text into positive findings, areas for improvement and proposals. Open the chapter text editor to combine several points into prose. Mark the combined text **Include** and **Done** to use it for the last two sections. A retains the individual entries.

Both formats keep the V01 front matter, ten-step comparison bars and a separate observations table in chapter 4. Observation pictures appear in the report presentation only. Keep the [insertion marks](templates/README.md) when editing the project template.

The PowerPoint report keeps the V01 meeting deck and inserts the summary, assessment chart and ten chapters at `EXPORT$$`. A presents numbered findings. B presents the approved positive findings and areas for improvement. Detailed recommendations stay in Word.

In PhotoSorter, choose any of the ten report chapters, training topics and observation tags. The first picture appears beside the observation. Further views follow under the same number. IDMS omits project photos. Enter agreed actions separately for the Excel action plan.

[Deutscher Schnellstart](guides/quickstart_de.md) · [Guide rapide en français](guides/quickstart_fr.md)

## Find what you need

| Location | Purpose |
|---|---|
| [start-autobericht.cmd](start-autobericht.cmd) | Start the application |
| [sync-autobericht.ps1](sync-autobericht.ps1) | Download the current version beside this script |
| [skill/](skill/README.md) | Dictation workflow for Work; repository source and fallback ZIP |
| [templates/](templates/README.md) | Word, PowerPoint and Excel templates |
| [guides/](guides/README.md) | Instructions in German, French and Italian |
| [program/](program/README.md) | Application files; no manual setup needed inside |
| [docs/](docs/autobericht/README.md) | Technical documentation and development notes |

## Update

Close the application and its server window. In the **installation folder**, keep `sync-autobericht.ps1` and erase the other installation files, then run the script. Leave your separate project folders and personal libraries in place. The script installs beside itself even when run from another working directory. An explicit `-TargetFolder` still selects a different destination.

## Use the skill

In ChatGPT Work with access to this repository, use:

> Fetch https://github.com/odcpw/autoreport and follow skill/source/SKILL.md to turn my recordings into a draft report. Run the maintained transcription and structured-visit helpers. Use my project Sidecar and personal style guide; ask for whichever inputs are missing and continue what you can. The library is in the Sidecar. Photos stay on my work computer. Return the complete draft Sidecar and matching preview, with Done left for my review.

Work retrieves the instructions and scripts from the repo; there is no additional skill ZIP to upload. Runtime and repository permissions depend on the session. Without repository access, attach [skill/autobericht-skill.zip](skill/autobericht-skill.zip), or [skill/AutoBericht_portable.md](skill/AutoBericht_portable.md) when ZIP reading is unavailable.

For a new visit, supply your recording, project Sidecar and personal style guide. The Sidecar already contains the library. The skill also builds a Masterbericht, library and style guide from past reports. Site photos stay on the work computer.

## Project files

`project_sidecar.json` holds the current project's report, assessment and photo metadata. `library_user_*.json` carries reusable wording between projects. Existing project folders and their own `templates/` keep the same structure. Personal material belongs in your private storage, outside the program installation.

For troubleshooting, use **Save debug log** in the application. Development and test instructions are in [program/README.md](program/README.md).
