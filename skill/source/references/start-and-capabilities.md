# Starting in ChatGPT Work, ChatGPT or Codex

## What a colleague provides

For the normal report workflow, provide four inputs:

- this skill and its helpers, read directly from the authorized repository or an existing installation; use the package/portable document only as fallback;
- the project's `project_sidecar.json`, not yet filled for this visit, with its loaded library and imported self-assessment when available;
- the consultant's personal style guide (also called author profile);
- the visit MP3 recording(s), or a full transcript when already available.

The Sidecar is the normal source of question structure, library findings/recommendations and photo references. “Empty” means the project-specific assessment is not yet drafted, not that the library or metadata are absent. Do not ask for a standalone library, a separate collection of examples or another package. Use a text-only filename map only if spoken photo identifiers cannot be resolved from the supplied Sidecar.

For author setup, start with anonymised past reports (Word preferred; PDF or existing JSON/sidecars also useful). The full route produces an editable Word Masterbericht, a personal library and a personal style guide; follow [master-report.md](master-report.md) and [onboarding.md](onboarding.md). Use the designated base report for Word consolidation and build the guide from the original writing without asking the colleague to curate an example collection. Request an actual application structure only when library mapping requires it; do not repeat onboarding for every visit.

A sidecar stores photo metadata, not the photo image bytes. Use the consultant’s descriptions as the evidence; do not request images or claim to inspect them. Do not substitute thumbnails, contact sheets, embedded report photos or screen sharing for uploads. Check that an export intended for Work contains no embedded image bytes. Reopen the returned sidecar on the work computer, where the app resolves its existing photo paths. Its embedded library is the starting snapshot for this report. A newer standalone library matters only for an explicitly requested refresh or library update; it is not a fifth report input.

## Minimal first message from the colleague

For initial author setup:

“Use these anonymised reports to build my reusable material: consolidate their useful content into a copy of the designated base Word report, retaining its formatting and finding/recommendation tables; build my AutoBericht library and a style guide based on my own writing. Keep distinct useful alternatives and remove duplication. Guide me only where essential information is missing.”

For a new visit:

“Fetch https://github.com/odcpw/autoreport, read skill/source/SKILL.md and run its maintained transcription and structured-visit helpers. Use my style guide, the project Sidecar and these MP3s to prepare my report. Ask only for missing inputs and continue independent work. The library is already in the Sidecar. Choose and assemble the relevant passages and write in my style. The photos stay on my work computer; use my descriptions and the Sidecar's filenames. Keep customer answers and unrelated project data intact. Return the complete draft Sidecar and a clean preview, with working questions and software feedback separately. Leave Done for my review.”

## Capability check, without ceremony

Inspect the actual session for file reading/writing, ZIP extraction, audio transcription, code execution, model-download access and repository access; image access is not required. Do not ask the consultant to diagnose tools that you can inspect yourself. Use available capabilities and state only material gaps.

**Audio file accepted and transcription available:** verify duration, language and full processed coverage. Use the maintained transcription helper to keep checkpoints and original offsets; its default is 20-minute chunks with 5-second overlap for long files. Adjust to actual capacity. An MP3 attachment being accepted does not prove its entire speech has been transcribed.

**Audio transcription absent:** first check whether the session can prepare and run a multilingual transcription engine itself; see [transcription-runtime.md](transcription-runtime.md). Handle setup and processing when the tools permit it. If execution or necessary resources are absent, use the complete transcript from the user’s recorder, ChatGPT Record where available, or a transcription tool they choose. Preserve the audio for verification. A meeting summary is insufficient when details, negation or later corrections matter. Do not initiate a separately billed API service without the user’s authorization.

**Files can be read but not written:** produce the text and external edit plan, then explain that a tool-enabled session is required to return an edited sidecar. Do not claim the file was created.

**Repository execution:** this is the preferred source of the workflow and scripts. Reuse an accessible checkout or authorized GitHub connection; when the user requests this route, fetch https://github.com/odcpw/autoreport without a second confirmation. Read skill/source/SKILL.md and execute its helpers. No skill ZIP is needed after fetching the repo. Follow [repository-context.md](repository-context.md). A compatible existing sidecar can still be edited using this package alone. If the schema differs, inspect its source/docs or obtain an app-exported current sidecar before applying incompatible edits.

## Official product guidance checked on 6 September 2026

Capabilities and account availability may change; recheck these official pages when setup differs.

- ChatGPT supports reusable skills containing instructions, examples and code. Eligible workspaces can upload and share them through Plugins → Skills; workspace permissions apply. A normal attachment does not prove a skill was installed. If the uploader does not accept the supplied archive, use the complete portable document with “Create with chat”, or supply it as explicit task instructions. [Skills in ChatGPT](https://help.openai.com/en/articles/20001066)
- Work is intended for longer tasks and finished deliverables. Desktop Work can use granted local files; web/mobile Work requires uploads or connected sources. Voice in Work/Codex is documented for eligible desktop accounts. Local execution can still send task context to the cloud; it does not satisfy the photo restriction by itself. Keep image contents out of the task. [ChatGPT Work and Codex](https://help.openai.com/en/articles/20001275/)
- The generic upload guide lists document, spreadsheet and text formats. It does not establish universal transcription of arbitrary long MP3 attachments in every Work session. [Supported file types](https://help.openai.com/en/articles/8983675-what-types-of-files-are-supported)
- Record provides recording/transcription. The documentation checked lists supported paid workspaces, macOS availability and a four-hour session cap. This is a recording feature, not evidence that any uploaded MP3 will be handled identically. [ChatGPT Record](https://help.openai.com/en/articles/11487532-chatgpt-record)
- The separately used transcription API accepts MP3 and other audio formats, with a 25 MB file limit at the date checked. This is an API limit, not the ChatGPT attachment limit. Larger input can be split; API use needs the appropriate tools/account. [File transcription API](https://developers.openai.com/api/docs/guides/speech-to-text)
- The GitHub app retrieves repository content to which the colleague has granted access. Sharing this skill does not share repository permissions or credentials. Reading repository code is different from executing it or editing a local checkout. [Connecting GitHub](https://help.openai.com/en/articles/11145903)

## Long recordings

The consultant may make one long MP3 while thinking, reading and commenting. They need not pre-organise the report. Prefer natural spoken markers: “photo IMG_0123”, “question on instruction”, “from the interview”, “my assessment”, “correction”, “keep this out of the report”.

The maintained transcription helper uses 20-minute chunks with 5 seconds of overlap for long recordings. These are processing choices, not mandatory recording rules or product limits. `audio_chunks.py` provides offsets. Shorten chunks further for the actual service limit. Reconcile duplicated overlap and apply late corrections to earlier topics using original recording time.

Use the saved transcription job and [structured visit record](structured-visit.md), not an improvised progress summary. They retain source hashes, ranges, segment dispositions, topic destinations and corrections. Resume unfinished ranges and batches after interruptions. Keep a private copy of the working folder if the session will expire; fetching the repo again does not recover private visit progress. Distinguish silence, reading from a checklist, actual visit evidence and a proposed recommendation. Reading a negative generic finding aloud does not mean the author confirms that defect.

## Reuse and sharing

Reuse the shared skill and the consultant's latest style guide with each new project's Sidecar and recordings. The application has already loaded the selected library into that Sidecar. Keep each company's live case separate. Anonymised onboarding examples and generalised reusable language may be shared as authorized; the colleague package itself contains neither a personal corpus nor a client project. Installing in local Codex does not establish installation or synchronization in ChatGPT Work.
