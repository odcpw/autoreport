# Get current AutoBericht application context

Use https://github.com/odcpw/autoreport as the preferred source of both the skill and executable dictation workflow. When the user asks to use the repository, fetch it, read `skill/source/SKILL.md` and run the maintained scripts there. A compatible Sidecar can also be processed by the identical helpers in the fallback ZIP. Neither route includes private author files or model weights.

## Choose an available route

- Reuse a user-provided checkout or source archive first. Read any applicable `AGENTS.md` instructions and note the revision/version.
- With an authorized GitHub connector, read the skill and helper files at one commit, including local imports. Save those exact files into the task environment if execution needs them. Connector access does not automatically authenticate terminal `git` or `gh` commands; use the available connector instead of asking for a ZIP while it can supply the code.
- With permitted shell and network access, clone into a separate working directory when requested. Do not ask again for repository access already authorized. For a fresh checkout:

  ```sh
  git clone https://github.com/odcpw/autoreport.git autoreport-context
  git -C autoreport-context rev-parse HEAD
  ```

  If the destination exists, inspect its remote, revision and working-tree status before using it. Do not overwrite it or pull over local work just to obtain context. A separate checkout is sufficient.
- If access is unavailable, explain the specific limitation and continue with the supplied sidecar and portable helpers when compatible. An uploaded source archive is another option. Do not ask a colleague to paste passwords or access tokens into a chat.

## Read the relevant implementation

Start with `README.md`, `docs/autobericht/workflow.md` and `docs/autobericht/mini/`. Use `program/mini/` for the current app; `legacy/` and `experiments/` are not evidence of current production behaviour. Locate current modules rather than assuming paths in an older skill still apply.

For photo tags and report rows, trace the PhotoSorter tag changes through sidecar saving/loading and report-row normalization. A category missing from an exported row list alone does not prove the app lacks automatic row creation. For report wording, use the colleague’s own library and writing profile; app code and repository examples do not replace them.

Inspect the relevant tests and documented commands before running them. Work on a copy of the supplied sidecar and state whether verification covered JSON preservation, actual app normalization, or interactive import/export. Record the inspected commit in a separate technical note, not in report prose.

Reading/cloning for context does not authorize pushing changes or modifying the colleague’s project originals. If the user also requests implementation, follow that authorization and the repository’s instructions. Keep client recordings, photos, reports, sidecars and personal libraries out of source commits and skill distribution packages.
