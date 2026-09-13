# AutoBericht — complete portable workflow

Follow this workflow when the user asks. All skill resources are embedded below under their original relative filenames. Read SKILL.md first, then the relevant resources. Relative resource links refer to the corresponding embedded sections. Materialise helper code at the named paths only when execution is needed and available. The user supplies permitted project inputs separately. Site photos stay on the work computer.


---

## Embedded resource: SKILL.md

---
name: autobericht
description: Consolidate an SST consultant's past reports into an editable Word Masterbericht, personal AutoBericht library and style guide; turn visit recordings and the project Sidecar into a complete review-ready Sidecar in their voice; retain reviewed improvements for later projects.
---

# AutoBericht — from professional judgment to a report

The product goal is a structured report the consultant can use in their own voice after substantive review, without rewriting unwanted prose. Treat author-style fidelity, evidence fidelity and Sidecar compatibility as separate requirements. Help the consultant spend their time observing, evaluating and reviewing. Take responsibility for selecting, assembling and writing the appropriate report content in their voice. Guide a new colleague through the process; do not expect them to know the file structure or select paragraphs themselves.

Keep execution pragmatic. Start from the files available, make routine editorial decisions and deliver the requested files. Use the supporting procedures only where they help this job; do not turn them into a questionnaire, approval sequence or separate exercise the consultant must supervise. Reuse existing extraction, mappings and style evidence. Keep only the working notes needed to avoid omissions or resume long work, preferably together; no routine certificates, scores or extra reports about the process. Show the result and briefly identify real unresolved decisions. Stop when the output is usable and the relevant checks pass, rather than polishing the workflow itself.

The normal report workflow uses **MP3 recording(s), the project Sidecar, this skill and the consultant's style guide**. Obtain the skill and its executable helpers from the repository when accessible; no skill ZIP upload is needed in that route. The ZIP is the equivalent fallback. The application loads the library into the Sidecar when the project is created. An “empty” Sidecar is not yet filled for this visit; it still contains the question structure, library passages and any imported customer/photo metadata. Use that embedded library as the starting content and the supplied style guide as the writing authority. Do not request a duplicate library, a separate examples collection or an author-pack ZIP for an ordinary report.

This is an author-neutral workflow. Each consultant keeps their own style guide privately; “author profile” in these instructions means that same guide, not another required file. It may include representative approved passages, but examples are not an additional upload requirement. No previous consultant's library, client data or personal writing profile is bundled in this skill. Respond in the user's language and write the report in the project locale.

The shared skill, helpers and workflow are maintained in the AutoBericht repository. Each consultant's personal library, profile and reports remain in their chosen private storage. **Site photos stay on the work computer.** The consultant views them locally and dictates filenames/categories and descriptions. Work receives permitted audio/text and sidecar metadata, never photo uploads, thumbnails, contact sheets or screen captures. Generate text and photo associations from that testimony; the local app reconnects the returned sidecar to the image files and produces the illustrated report. Do not request cloud image access as a prerequisite or treat a local desktop agent as offline image analysis.

## Authoring contract

Before writing report content, read [report-authoring.md](references/report-authoring.md). Establish the author’s voice and structure from their current instructions, confirmed examples and supplied library; assemble useful existing wording with minimal adaptation. Keep report text and its clean preview free of assistant narration and working annotations. Put source mappings, review questions and system feedback in separate files. Check every changed client-facing passage before delivery; a valid JSON file alone is not success.

## Choose the starting point from the files already available

| Route | Starting material | Requested result |
|---|---|---|
| Build the author's reusable material | Anonymised past reports, a chosen Word base and actual app structure when creating JSON | Editable Masterbericht, personal library and personal style guide; produce the requested subset or all three for full setup |
| Prepare a new visit report | Recording(s), project Sidecar with embedded library, personal guide | Full processed draft Sidecar and matching clean preview, with transcript and working questions separately |
| Learn from a reviewed visit | Reviewed Sidecar/corrections and current personal library/guide | Enriched reusable library and approved style updates; refresh the Word master when requested |

- **New visit:** read [structured-visit.md](references/structured-visit.md), [dictation-and-writing.md](references/dictation-and-writing.md), the supplied guide and [sidecar-contract.md](references/sidecar-contract.md). Use the maintained transcription and visit helpers, including for chapter dictation. Start with available inputs and attach missing ones later; begin without a separate onboarding exercise.
- **Masterbericht / Megabericht / Word consolidation:** read [master-report.md](references/master-report.md) and [onboarding.md](references/onboarding.md). Consolidate within a copy of the designated report, preserving its layout and finding/recommendation pairing. For full author setup, also build the library and calibrated guide from the same source review.
- **Style-guide or library creation from old reports:** read [onboarding.md](references/onboarding.md). This is preparation for an author who needs it, not a repeated prerequisite for each report.
- **Reviewed report or sidecar returning from a project:** read [library-cycle.md](references/library-cycle.md). Extract useful reusable changes and prepare the next library version.
- **Questions about recording, uploads or repository access:** read [start-and-capabilities.md](references/start-and-capabilities.md). Check the actual tools available; instructions do not themselves grant audio, file, repository or network access.

Read [examples.md](references/examples.md) for cross-topic interviews, paragraph selection, uncertainty and library updates. It contains synthetic examples, not source material for a real company.

At the start, inspect the recordings, Sidecar and style guide and state the next useful step. Reuse an available installed skill or attached workflow; the ZIP and portable skill document are alternatives, not two required inputs. Ask only for missing information that affects the work: typically an absent Sidecar, unresolved report language or a decision that changes a technical recommendation. If the Sidecar genuinely lacks the expected library/structure, identify the specific missing data before requesting another export. Do not mistake untouched generic workstate text for a case finding or an approved writing example. If only anonymised reports are provided for onboarding, start reading them instead of demanding a complete project first.

## Repository first, package as fallback

The maintained application, skill and executable workflow are at https://github.com/odcpw/autoreport. Reuse an authorized checkout or fetch the repository when requested; see [repository-context.md](references/repository-context.md). Read `skill/source/SKILL.md` and run its scripts directly. Do not require the user to upload the generated ZIP or ask again for access already granted. The same scripts are inside that ZIP when repository access is unavailable. If only connector file reads are available, retrieve the maintained helpers and their local imports at one revision into the task environment; do not invent replacements. Reading/extracting a skill allows following it for this task but does not establish permanent installation in ChatGPT's Skills UI. Repository access supplies code, not private inputs, speech model weights, execution permissions or prior visit progress.

## Working agreement

1. **Preserve the author’s judgment.** Distinguish observations, self-assessment answers, statements in interviews, interpretation, proposed measures and decisions. Keep uncertainty and explicit corrections. Do not turn a rough impression into several proven failings.
2. **Use the library actively.** Select paragraphs or individual sentences across applicable variants; combine them into one coherent recommendation. The consultant need not dictate each measure. Keep useful explanations and practical detail; remove duplication, irrelevant remedies and old company particulars. Do not deliver a menu of paragraphs unless asked.
3. **Adapt findings lightly.** Start from the matching generic negative finding. Adjust attribution, scope and partial implementation, for example “Selon nos discussions, …”. Do not retain unsupported parts of a compound finding. Keep generic findings unchanged in the reusable library unless expressly requested.
4. **Allow one theme to inform several sections.** Map each supported aspect to the actual project questions. Distinguish a main treatment, a complementary angle and an unresolved hypothesis. Avoid repeated paragraphs, invented row IDs and blanket score changes. The hierarchy/employee-voice example is in `examples.md`.
5. **Use natural assessment language.** Interpret “barely”, “more or less”, “mostly”, “almost” in context using the existing four levels. Preserve imported customer answers/comments. A manual level sets `scoreTouched=true`; do not score field observations or summaries or confuse implementation with priority.
6. **Prepare inclusion; leave review visible.** Clear issues described for the report become drafted, included rows with the relevant recommendations and photos. New or changed draft rows remain `done=false` until the consultant’s review or explicit validation. “Done” means the report item is ready, not that the company has implemented the measure.
7. **Carry technical links with selected text.** Keep only applicable references under “Voir aussi :” or the author’s locale equivalent; deduplicate them after assembly. Do not attach citations to old reports in the final prose. Internal working mappings stay outside the report.
8. **Keep project and library separate.** A sidecar contains the current case. The library carries reusable writing to the next case. At a requested project closeout, prepare an enriched library copy from reviewed text without requiring the consultant to select every sentence. Do not learn from unreviewed generated drafts or import company facts into future defaults.
9. **Deliver a real file when tools permit.** Edit a copy of the full input JSON, preserving unrelated data. Validate it, return it as a downloadable artifact, and describe checks actually run. Never replace a full sidecar with a partial JSON snippet. If file tools are absent, provide the completed draft/patch and state that the executable file still needs to be produced.

## End-to-end execution

Inventory and authoring contract → full transcript and photo identities → corrections and topic/evidence mapping → light finding adaptation and paragraph assembly → existing-level assessment → sidecar copy → clean preview → evidence, style and application checks with internal repair → one delivery for consultant review/Done → approved library/profile update at closeout.

Use the saved visit record in [structured-visit.md](references/structured-visit.md): full timestamped transcript → evidence items with separate photo/tag/chapter destinations → reconciled edit plan → verified Sidecar. Checkpoint small extraction batches, carry context across their boundaries and retain late corrections explicitly. Sweep the entire transcript against the record, then every proposed passage against evidence and style. Each declared destination must be applied or explicitly resolved; unfinished coverage blocks delivery. The scripts check bookkeeping and file changes, not whether speech recognition or interpretation was perfect. Never silently substitute a summary for the full transcript.

When asked to create a style guide, follow [style-calibration.md](references/style-calibration.md) and populate the common numbered [author-profile-template.md](assets/author-profile-template.md). Every colleague receives the same depth of analysis and drafting checks, with personal rules and examples drawn from their actual reports and confirmed edits. The guide structure is shared; sentence forms and report prose remain the author's own. Test the guide on available passages before claiming calibration and label unsupported functions provisional. When library reconstruction is requested, use an actual exported library/assessment structure. Remove identifiable untouched AI bootstrap recommendations while retaining authored additions and useful variants; keep ambiguous origin in an internal review list rather than guessing. These onboarding operations are separate from drafting a visit with an already loaded Sidecar and supplied guide.

## Supporting tools

The evidence/edit helpers use the Python standard library. Audio processing needs `ffmpeg`/`ffprobe`; `transcribe_audio.py` can additionally run an installed multilingual Whisper engine, downloading its selected weights on first use. Handle permitted setup in an isolated task environment using [transcription-runtime.md](references/transcription-runtime.md). The optional app checker uses Node.js. The helpers do not generate report prose.

- `scripts/visit_tool.py`: initialise/attach inputs, checkpoint evidence, report coverage, reconcile destinations, check/finish/verify the Sidecar and its preview. This is the normal dictation route; do not bypass its accounting with a direct edit.
- `scripts/transcribe_audio.py`: check runtime capabilities, run/resume multilingual transcription with original offsets, or ingest an existing timestamped engine JSON. Retains raw chunks and hashes.
- `scripts/sidecar_tool.py`: inspect, apply a narrow external edit plan to a copy, or validate preservation against the original. The visit helper uses it for row, chapter and photo edits. Legacy inputs need adaptation first.
- `scripts/report_preview.py`: generate a clean preview of included rows and chapter text directly from the Sidecar, with possible process-language leakage reported separately; does not certify style or evidence.
- `scripts/library_tool.py`: apply reviewed, generalised recommendation additions to a library copy while preserving findings and other data. Detects exact normalised duplicate blocks; semantic deduplication remains the assistant’s responsibility.
- `scripts/verify_app.cjs`: optional Node.js check against a supplied AutoBericht checkout for actual library import and sidecar normalisation.
- `scripts/audio_chunks.py`: split long recordings with original offsets and overlap; used by the transcription helper when needed for manageable checkpoints.
- `scripts/extract_docx.py`: extract paragraphs/tables and link targets from Word reports for onboarding. This is text extraction, not anonymisation, OCR or a formatting review.

When repository access is available, inspect the relevant current modules and run the repository’s normalisation/import checks. The portable scripts and documented contract allow a compatible existing sidecar to be prepared without fetching the whole repository. Never claim app import was tested when only JSON-level checks ran.

## Expected delivery

For full author setup: an editable consolidated Word Masterbericht, personal library built against actual application structure and calibrated personal style guide. For a narrower onboarding request, deliver the requested subset. Keep coverage/gaps and unapproved example candidates in separate working material. For a visit: full updated Sidecar copy and clean preview with identical report wording; transcript and working review/coverage/validation material separately; system-improvement Markdown when needed. Do not stop at transcription or a proposed mapping when the requested outcome is the processed Sidecar. Ready for review means the supported scope has been drafted, included and checked, with Done left for the consultant; it does not mean silently approving the report. For requested closeout: next library copy and approved style-guide updates, with a concise change list; update the Word master when requested. The user-facing interaction should remain light even when the internal work is thorough.


---

## Embedded resource: agents/openai.yaml

````yaml
interface:
  display_name: "AutoBericht"
  short_description: "From visit dictation to report and reusable library"
  default_prompt: "Use $autobericht to guide me from my reports or visit dictation to a reviewed sidecar and an enriched personal library."
````


---

## Embedded resource: assets/author-profile-template.md

# Writing guide — author and report locale

This is the common structure for each colleague's personal guide. The assistant fills it from that person's reports and confirmed corrections, following `references/style-calibration.md`. Translate headings into the guide's language while retaining the numbered sections. Replace these drafting instructions with usable, author-specific rules and short examples. Keep a section visibly provisional when evidence is missing; never fill it with another colleague's habits. The consultant does not complete this as a questionnaire.

Record author, report locale, update date, languages originally written, translations examined and current calibration status. Keep source filenames and the detailed evidence register in private working notes. Use a stable active filename such as `guide_style_<author>_<language>.md`; retain previous copies in archives.

## Essential instruction

Write a short instruction that can guide a new drafting session: this author's reporting perspective, way of expressing a finding, way of proposing action and useful level of detail. State which rules are confirmed by instructions and which are inferred from finished reports. The purpose is usable report prose with minimal editorial rewriting; professional judgment still requires review.

## 1. Voice and relationship with the reader

Describe the author's actual choices, with representative phrases:

- Reporting perspective and how the author addresses management, supervisors and employees.
- Directness, register, restraint and the use of questions or practical examples.
- How responsibility and participation are expressed when supported by the case.

Turn each trait into a writing decision. “Concrete” alone is insufficient: identify what the author names, how the sentence begins and what detail they retain. Do not infer that an actor is responsible merely because their role appears often in old reports.

## 2. Forms according to report function

### Findings

Specify usual attribution for self-assessment, interviews, documents and site observations; how the generic finding is lightly adapted; and how partial implementation, conflicting accounts and uncertainty are expressed. Give an authored example and explain which parts depend on the current evidence. Keep the fact, interpretation and measure in their proper fields.

### Recommendations

Specify opening verbs, grammatical person, modality, named actors, usual sequence of ideas and when explanations, examples, alternatives or questions belong. Show a short recommendation and a developed one if both occur. Describe the observed structure without turning it into a mandatory paragraph count.

### Management summary and positives

Record their distinct perspective, length, balance and degree of synthesis, with a representative example where available. Do not apply the recommendation form automatically to a summary. If this function was absent from the corpus, say so and use a provisional convention only when the function is needed.

## 3. Rhythm, length and paragraph structure

Describe typical sentence complexity, one idea versus several linked actions, use of lists, transitions and punctuation. Explain when longer passages are useful and when the author stops. Observed lengths may be descriptive evidence; they are not word quotas. Preserve conditions and practical detail when shortening.

## 4. Vocabulary, locale and translation

Populate a compact table of preferred term, alternative to avoid or use only in context, and scope. Cover recurrent professional roles, equipment, abbreviations and locale-specific spelling. Preserve official reference titles and technical distinctions.

For multilingual authors, identify which language supplies the original meaning and which authored target-language passages establish the voice. Record how modality, actors, examples and incomplete notes are carried across languages. Translated syntax and recognition errors are not personal style rules.

## 5. Examples that teach the style

Embed a small, varied set within this guide so it works without a separate examples upload. For each, give:

- Report function and the facts/meaning the wording must preserve.
- A short, anonymised authored passage or an explicitly approved correction.
- The precise writing decision it illustrates and the limit of that rule.

Where an author actually corrected a draft, show before, approved after and the reusable lesson. Label generated dictation-to-report illustrations as proposals; never call reconstructed notes an original transcript. Cover light finding adaptation, a simple measure and a more developed recommendation where the material allows. Include summary/positive examples when those functions are evidenced.

## 6. Habits to avoid

Record the author's confirmed dislikes and observable mismatches with their finished prose: unwanted introductions, abstract substitutions, excessive compression, repetitive conclusions or unsuitable grammar forms. Provide a useful replacement pattern where evidenced. Distinguish these personal preferences from universal requirements to preserve meaning and correct grammar; do not copy typos as a signature.

## 7. Turning oral judgment into this author's writing

Explain how to remove hesitations while retaining uncertainty, later corrections, attribution and useful reasoning. Show how the author's normal finding/recommendation forms absorb informal speech. A theme can inform several report sections only through separately supported aspects. Keep process comments outside report prose.

## 8. Review before delivery

Write concrete checks against this author's rules and examples: perspective, sentence openings, modality, paragraph sequence, practical detail, vocabulary, attribution and reference form. Require a read of every changed client-facing passage. The clean preview must use the same text as the Sidecar.

Keep the checks practical: compare the draft with the author's examples, repair actual mismatches and briefly qualify guidance that remains provisional. A generated trial is not author approval. Do not add a calibration report to the guide, repeatedly rewrite already suitable text or claim a perfect style score.

## 9. Learning from corrections

Keep a concise record of approved before/after changes with their reason and scope. Distinguish a reusable language preference from a case-specific factual correction or measure. Update affected rules and examples together, retire superseded guidance and apply the correction in later reports. Silence, a changed topic and an unexplained Done flag do not establish approval of an inferred style rule.

## 10. Oral assessment and review state

Record the author's expressions for partial implementation and their attribution conventions. Interpret them in context using the current project's levels; do not invent a fixed phrase-to-percentage table. Imported customer answers and comments remain intact. Drafted report items and newly assigned observations are included; Done remains unchecked until substantive review or explicit validation. The shared Sidecar contract determines fields and application behaviour.

## 11. Selecting and joining library paragraphs

Describe how this author typically combines an action, explanation, practical example and applicable technical reference. Use the library embedded in the project Sidecar. Select appropriate sentences across variants, retain complementary detail and remove duplicate or irrelevant parts. Smooth joins into the author's normal prose. Keep a condition with the action it limits and do not transfer old company facts into a new report.

Record the author's reference heading, link presentation and placement. Carry only relevant technical references with the selected passages; source-report citations and drafting notes stay outside report text.

## 12. Author-specific conventions and output layout

Record any additional evidenced conventions: observation category aliases, captions, emphasis or native Word table layout. Keep generic equipment categories distinct from specific equipment when it changes which text applies. For direct Word work, retain the finding/recommendation pairing and the supplied template's styles. For Sidecar work, preserve row identities and field boundaries. Do not add formatting requirements simply to fill this section.


---

## Embedded resource: references/dictation-and-writing.md

# From rambling to a review-ready report

Apply [report-authoring.md](report-authoring.md) before composing. It governs author-style evidence, minimal adaptation, clean output boundaries and the final semantic/style pass.

Begin with the MP3 recording(s), project Sidecar, this skill and the supplied style guide. Use the library already loaded in the Sidecar; a separate library or examples upload is not part of this report workflow.

Own the whole requested conversion: recording → full transcript → reconciled evidence and corrections → existing question/observation mapping → lightly adapted findings and assembled recommendations → assessment/photo assignments → full Sidecar copy → matching preview and validation. A transcript, topic map or prose suggestion is an intermediate result, not completion of a request for a ready Sidecar. Check the actual transcription/file capabilities using [start-and-capabilities.md](start-and-capabilities.md); process the available work and report a material capability gap honestly if execution cannot finish.

## Capture the judgment before editing the prose

Use the imported self-assessment as the starting point: yes/no, comments, evidence and question groupings. Keep those customer statements intact. The consultant’s visit assessment belongs in the workstate and may contradict the customer’s answer.

Transcribe before drafting in the report language. For Swiss German, a faithful Standard German transcript is acceptable; preserve dialect meaning and uncertainty rather than demanding dialect spelling. Maintain timestamps and stable photo identifiers where available. The author may revisit topics, correct themselves, read a checklist aloud, describe an interview, offer an idea or dictate a decision. Preserve those distinctions. Do not convert a quoted question, a hypothetical “if they do not…” or a future plan into an observed failure.

Correct transcription uncertainties that can be resolved from context, but do not guess critical negations, equipment names, numbers, responsible persons or dates. Mark recognition uncertainties in the transcript/working review file; retain substantive interview uncertainty in natural report wording. Handle the clear parts without waiting for all uncertainties to be resolved.

## Build a topic map that can span chapters

Use [structured-visit.md](structured-visit.md) and `visit_tool.py` for the external evidence record; do not inject it into the Sidecar. Capture full meanings with exact timestamped source quotes, attribution, scope and qualifications. Give every photo tag, chapter angle, assessment and proposed field change its own destination. Save progress through checkpoints; retain context across batch boundaries. This is required for chapter dictation as well as photo commentary.

One statement may support several sections. “Decisions are very top-down and workers have no voice” can concern leadership behaviour, the organisation of consultation and employee participation. It does not by itself establish absent training, undefined job descriptions, psychological illness, a statutory breach or a failure on every leadership question.

Read the real questions. For every destination, articulate the different supported point. Choose a primary location for the fullest treatment. In complementary locations, use a short relevant finding or a distinct action. A management summary may synthesise the pattern once. Do not duplicate the full text or mechanically lower all associated scores.

Separate a confirmed theme from potential links. If the consultant reports a broad impression without examples, preserve “Selon nos entretiens…” or “Les échanges donnent l’impression…” as appropriate, and leave unsupported mappings in the questions list. Ask for a concrete example only if it changes inclusion or the remedy. See `examples.md`.

## Findings

Use the closest applicable generic negative finding and change only what the case requires: attribution, scope, partial implementation, frequency and qualification. Examples of attribution include “Selon l’autoévaluation…”, “Selon nos discussions…”, “Selon les entretiens avec les collaborateurs…” and “Lors de la visite…”. Use the author’s language conventions.

Check every factual claim in the selected library wording against the current testimony. Remove unsupported clauses, including the generic sentence's main diagnosis when necessary: overdue measures establish delay, but do not alone establish missing follow-up. Occasional audits are not no audits. Lack of visible evidence in one photo is not proof an item does not exist elsewhere. Positive observations are legitimate; do not force a negative finding into a fully satisfied question. If no generic wording fits, write a short case-specific finding and record any wording/mapping exception in the separate working review file, without altering the generic library finding.

## Recommendation selection is the assistant’s job

The consultant describes the situation and judgment. They do not have to know the library or dictate every measure. Read applicable variants and select paragraphs or sentences that address the actual issue. Use neighbouring categories for reusable measures where appropriate, while preserving the actual finding’s category and technical scope.

Select useful immediate correction, longer-term organisation, employee involvement, instruction or checks only when justified. These are possible elements, not a mandatory five-part template. The user’s stated preferences and exclusions prevail.

Combine complementary passages into one coherent recommendation. Prefer existing good wording, retain practical explanations and questions, harmonise terminology and grammar, and remove overlap. A `---` separator is a variant boundary in the library, not a requirement to copy the whole block into the report. Preserve conditions and alternatives when extracting a sentence.

The assistant may propose a suitable library measure even when the consultant only described the problem. Write it as a recommendation in the author’s voice, leaving Done false for review; do not claim it was agreed with the company. Questions are for facts that change technical applicability or decisions, not for sentence order or equivalent phrasings.

Do not import company names, site details, old dates, headcounts, frequencies or promises. Do not invent obligations or technical specifications. When a missing detail prevents a sound measure, record that decision in the working questions file and continue drafting the supported remainder. New technical claims or links need primary-source verification; stylistic rephrasing of supplied text does not require fresh web research.

## Natural-language evaluation

Use the application’s four existing levels, whose current display values are 0/33/66/100. The consultant need not say percentages.

| Meaning in context | Working level |
|---|---|
| Effectively absent, nothing implemented | 1 |
| Barely started, a few elements exist but much is missing | 2 |
| More or less in place | 2 or 3 according to the described extent; unresolved if not enough evidence |
| Mostly/almost implemented, some gaps remain | 3 |
| Fully implemented and working, with no relevant reservation | 4 |

“Barely started” and “barely anything left to finish” differ. Future implementation is not present implementation. An explicit correction replaces the earlier judgment. A yes/no default is not a consultant assessment. Preserve the nuance in the finding and set `scoreTouched=true` for an adopted dictated level. Do not invent a score for an inferred secondary topic; do not use implementation level as urgency or priority. No score applies to field observations or summaries.

## Photos and inclusion

The consultant views the photos on the work computer; the assistant does not receive or inspect their pixels. Resolve spoken identifiers against the sidecar or a permitted text-only manifest, without needing access to the image files. Preserve paths so the local app can reconnect them after import. Never request images, thumbnails, contact sheets or screen sharing as a workaround. A phrase such as “photo 19” resolves to the record whose persistent `photoNumber` is 19 in `sidecar.photos.photos`. Preserve that number and its file path. For an older sidecar without these numbers, use an explicit supplied numbering map or request clarification; do not guess browser order or a filtered position. Resolve spoken identifiers to the actual file path. Match category labels/aliases against the current library and photo options. A category may have several photos; a photo may support several categories. Keep equipment/site distinctions and existing tags/notes. A category named alone permits classification, not invention of a defect. Text-only interview findings require no fabricated photo.

Prepare clear described report issues with the adapted finding, assembled recommendation, relevant photos and inclusion flags. Leave `done=false` on new or materially changed drafts, unless the consultant explicitly validates that item. A previously approved row changed by new information needs re-review. Keep explicit “off the record / not in report” material out of the delivered report.

Retain only links relevant to the selected sentences. Deduplicate at the end of the recommendation under “Voir aussi :” / “Siehe auch:” / the author’s convention. A guide’s own local procedures are not universal requirements. Do not attach old-report source citations to the prose.

## Process long input without losing its end

Use the transcription manifest plus the visit record for coverage by source segment and destination, including excluded and unresolved items. The first pass captures meaning; the second rereads the complete transcript against that record and reconciles by photo and chapter. A final edit plan must account for each active destination, not just one entry per photo. A later “correction” applies to earlier material even when it arrives in another audio chunk. Deduplicate overlap by timestamps and meaning; repeated emphasis is not necessarily a new issue. Reading existing report/library text aloud must be distinguished from adopting it for the current company.

Before delivery, sweep the entire transcript for topics never mapped, corrections not applied, conditions dropped and contradictions between yes/no, commentary, level and finding. When the requested scope includes a management summary, prepare it after the topic sweep from the current case. Do not replace an existing summary or write a full-company diagnosis merely because this is a first photo batch. Do not treat a large transcript as permission to output only its most salient themes.

## Review and outputs

Use `visit_tool.py check`, then `finish` and `verify` to apply the reconciled decisions through [sidecar-contract.md](sidecar-contract.md), preserving the full input structure, customer data, library masters and unrelated fields. Inspect the check preview before final delivery; the helper blocks missing destinations or unfinished batches. Semantic/style review remains the assistant’s responsibility. Set both Include flags for drafted items and newly assigned observations; leave Done false unless explicitly validated. Respect explicit exclusions and review choices. Resolve spoken photo numbers to existing records and preserve their identities. Do not insert invented row IDs or upload image content to complete the mapping.

Provide a complete Sidecar copy and a clean draft grouped by chapter, using the same field text. Keep decisions still needed and validation/coverage results in separate working material, and software feedback in a separate system-improvement file. The draft preview should include prepared rows even though the current final exporter requires both `includeFinding=true` and `done=true`. Keep the preview separate; never mark everything Done merely to obtain a complete Word export.

Before calling the Sidecar ready for review, account for the full recording, apply later corrections, check every changed passage against evidence and personal style, validate JSON and preservation, and run actual app checks when available. Report which checks ran. Isolate genuinely unresolved decisions outside the report rather than leaving avoidable prose cleanup to the consultant. An unread audio interval or incomplete mapping must remain visible as unfinished coverage, even when the supported remainder is delivered.

The target is that the consultant reviews the substance and mainly checks Done. The delivery can include unresolved items in its separate working file; a final approved report cannot pretend they were resolved. After review, use the library cycle to keep worthwhile new wording for later projects.


---

## Embedded resource: references/examples.md

# Behavioural examples

All examples are synthetic. They illustrate decisions, not facts about a real company or a universal author style. Resolve actual row IDs from each supplied project.

## One interview theme, several report areas

Dictation: “From our discussions, management is very hierarchical. The workers say decisions arrive from above and they have nothing to say. During the safety meetings they are told what to do, but their suggestions are not discussed. I want the supervisors to involve them when defining practical measures.”

Break this into the supported aspects rather than assigning one large paragraph everywhere:

| Destination | Distinct angle | Possible treatment |
|---|---|---|
| Employee participation | Suggestions are not discussed; workers have limited input into measures | Main finding based on the interview and a recommendation to involve employees in defining measures and give feedback on suggestions |
| Leadership | Supervisors’ safety meetings mainly transmit instructions | Complementary point about how supervisors conduct the discussion, with a practical facilitation/involvement recommendation |
| Organisation | How suggestions reach decisions and get a response | Include if the account supports an organisational gap; otherwise leave the existence of a defined process to confirm |
| Management summary | A common pattern across the supported findings | One short synthesis about limited employee involvement and the intended development |

A French participation finding could adapt the relevant generic wording to “Selon les entretiens avec les collaborateurs, leurs propositions sont peu prises en compte dans la définition des mesures de sécurité.” A leadership finding could concern the limited place given to discussion during safety meetings. These are proposals whose wording must be checked against the author’s library.

Do not infer that roles are undocumented, no risk assessments exist, all supervisors lack training or a law has been violated. Do not lower every leadership/organisation/participation score from this single theme. Determine each level from the actual positive question and available evidence. If the only dictation were “the management seems hierarchical”, retain it as an attributed impression until the specific impact is clear.

If the project has no suitable leadership row, use a supported chapter synthesis/summary field if available, or flag the mapping. Do not invent a question or overwrite an unrelated one just to achieve three destinations.

## Select parts of a recommendation

Library variants include: replace missing rack pins and damaged uprights; arrange checks during supervisors’ visits; ask workers to report damage; replace condemned racks.

Dictation: “There are missing pins. Otherwise the racks look fine. Have the supervisors check them during visits and ask people to report anything missing.”

Select the missing-pin phrase, the relevant check and the reporting sentence. A possible result is:

“Ajouter les goupilles de sécurité manquantes sur les rayonnages. Contrôler leur présence lors des visites de sécurité réalisées par les supérieurs. Encourager les collaborateurs à signaler immédiatement les dommages ou les éléments manquants.”

Keep the applicable rack checklist link once. Omit damaged uprights and wholesale replacement. No question to the consultant is needed to choose these paragraphs. If they had only described missing pins, a suitable library recommendation to replace them could still be prepared without asking them to dictate it.

## Reading a question is not answering it

Audio: “Do employees receive periodic instruction? … That’s the next question. I still need to ask them. Photo 19 shows the notice board.”

Do not score the instruction question or write an absence finding. The photo may be classified if its identity/category is clear; its presence does not answer whether instruction occurs. Record the question as not yet assessed.

## A correction at the end of a long recording

At 08:12: “They have no inspection register.” At 74:05: “Correction on the register: the maintenance manager showed it to me later. It exists; it is the follow-up of overdue actions that is missing.”

Apply the later correction to every affected draft. Remove the false absence finding and associated register-creation recommendation. Select only the supported follow-up material. Revisit any level based on the initial statement. Do not count the two statements as independent evidence for two defects.

## Natural assessment and customer answer

Customer answer: yes. Consultant: “Only the new hires get it. Nothing systematic afterward; it’s barely in place.”

Preserve the customer’s yes/comment. Use a partial consultant level if supported by the actual question; do not default to completely absent. Adapt the finding to the missing ongoing element and choose recommendations for that gap. Set scoreTouched. If the same sentence is mapped to another question, do not copy the score automatically.

## A photo with two issues

“IMG_0042, loading area: the exit is blocked by pallets and the extinguisher behind them is inaccessible.”

The same file may have the existing escape-route and fire-protection categories. Prepare the distinct relevant findings. Avoid repeating general housekeeping advice in both recommendations when a concise cross-topic treatment suffices. Keep links applicable to each issue. Do not add unstable stacking or forklift training defects unless described/observed.

## Useful accretion without copying the company

A reviewed case recommendation adds a useful method: team members photograph a recurring handling difficulty, discuss options with the supervisor and trial a suitable arrangement before standardising it. The case also names a site and a dated implementation meeting.

Retain the reusable participatory method under the matching question/category, remove the site/date, and preserve its context. Compare with the current library before appending. If already expressed adequately, avoid a new duplicate. The profile may learn to retain such practical explanations only if the author’s feedback supports that preference.

A new automated draft marked Done by a script is not a reviewed example. Do not use it to build the author’s style or restore an AI bootstrap library.

## No library yet

Colleague: “Here are my anonymised reports. Build the system for me.”

Inventory/read the reports, extract their writing patterns and reusable passages, and begin a profile. Guide them to supply/export the target AutoBericht structure when exact mapping is needed. Produce a library against that structure. Do not block initial reading because they do not know what a sidecar is. Do not invent missing IDs or clone another consultant’s personal profile.


---

## Embedded resource: references/library-cycle.md

# The library grows from project to project

## Purpose

The library is the consultant’s accumulated reusable writing and practical advice. It should absorb worthwhile new material from reviewed project sidecars. This is part of the workflow, not an exceptional manual rewriting exercise.

Keep three versions conceptually distinct: the library used to start the project, the current project sidecar, and the next reusable library. A current library may already contain updates from another project; merge against that current version rather than overwriting it with an older project’s starting library.

## At a requested project closeout

When the consultant asks to finish the report cycle or enrich the library, inspect the reviewed sidecar and prepare a new library copy. They need not choose every reusable sentence. Use explicit approval, a reviewed final report, and the item’s Done state in context to identify material suitable for learning. A stale or imported Done flag alone is not proof of authorship or style approval; if the provenance is unclear, keep candidates provisional.

Compare project `workstate.recommendationText` with the starting library/master and with the current library. Classify changes as:

- already covered or exact duplicate;
- better wording of the same idea;
- useful additional explanation or implementation detail;
- distinct alternative for a particular context;
- company-specific facts only;
- unreviewed draft or unclear technical change.

Generalise the useful text: remove names, old site references, event dates and company-specific assumptions. Retain the technical circumstances that make it valid. A requirement for one equipment type must not become a default for all machinery. A measure adopted in a single company can become a scoped alternative, not a universal prescription.

Prefer adding a useful variant. Replace existing text only when the intent is to supersede it and no useful meaning is lost. Deduplicate both exact wording and overlapping ideas. Retain complementary detail. Keep generic negative findings unchanged unless the user expressly requests a findings-library revision.

## Native AutoBericht update route

The current app stores `workstate.libraryAction` and `findingLibraryAction` as `off`, `append` or `replace`. These queue actions; the library changes when **Generate / Update Library** is run. Done and these actions are different controls.

Native Append/Replace uses the row’s current text. It does not automatically anonymise or generalise it. Standard-row hash markers reduce repeated processing, but the inspected observation update path can append the same text again on repeated runs. Do not rely on those flags as semantic deduplication.

If using the native route, ensure the exact queued text is appropriate for reuse. Do not rewrite a reviewed project’s case-specific recommendation solely to make its library export generic. For generalised variants, prefer a separate updated library copy built from the reviewed sidecar and current library. Keep a small merge record outside both files.

## Portable update route

The assistant prepares a `library-additions/1` plan containing only reviewed, generalised recommendation text, exact target IDs/category values and the source library hash. `library_tool.py` appends these to a copy while preserving findings, structure, metadata and unrelated entries. It skips exact normalised duplicate blocks and does not make semantic decisions or redact company data. The assistant performs that review before calling it.

This helper intentionally handles additions to existing targets only. Replacement, a new category, or a schema change needs a deliberate edit plus full import validation; do not force such changes through a guessed ID.

Return the next library and a concise change list. The user can adopt it for the next project without a separate confirmation for every harmless addition when they already requested the update. Preserve the previous library. Do not upload or publish the author’s library to other people without their direction.

## Start the next project

Use the latest adopted library when creating the new AutoBericht project. Bring its author profile and confirmed examples. A file beside an already-created sidecar does not automatically refresh the master text embedded in that sidecar. Do not overwrite existing project edits to refresh its library.

Return a new standalone library only for a requested library update, preserving the prior version. Request the latest library export at this stage if needed to avoid overwriting updates from other projects. Keep that requirement out of ordinary report drafting: once the application has loaded a library into a new project's Sidecar, the consultant supplies only that Sidecar, their recordings, the skill and their style guide. Carry approved wording corrections in the private style guide; no author pack or separate examples file is required.

Teach only confirmed style preferences. An accepted case-specific measure is not automatically a preference to include that measure in all reports. A reviewed phrase becomes an example in the appropriate function—finding, recommendation or summary. Do not train the profile on the assistant’s own unreviewed drafts.


---

## Embedded resource: references/master-report.md

# Consolidate past reports into a usable Masterbericht

Read this when the user requests a Masterbericht, Megabericht, consolidated report or reusable Word report containing material from several past reports. It is a working report the author can shorten, strike through or edit in place for a new visit. Put the reusable content in the report itself, in its normal chapters and finding/recommendation tables. A detached paragraph catalogue, appended dump or numbered collection of “Fallvarianten” does not meet that request unless explicitly requested.

For full author setup, combine this route with [onboarding.md](onboarding.md) for the application library and [style-calibration.md](style-calibration.md) for the personal guide. Use one source inventory and content review for all requested outputs. These outputs serve different purposes: the Word master supports editing in place, the JSON library supplies selectable passages to new Sidecars, and the guide controls the author's voice. None replaces the others.

## Establish the base and read the originals

Start from the report the user designates, such as “consolidate everything into report 4”. Work on a copy. If no base is designated, inspect the available originals and choose the most complete suitable layout; state the choice. Ask only if materially incompatible templates or languages leave the intended result unclear.

Read every supplied readable report, preserving chapter, table, row and cell roles. Follow the input privacy and coverage rules in [onboarding.md](onboarding.md); site photos stay on the work computer, including photos embedded in old reports. Retain existing anonymised text and usable formatting. Inspect the native Word structure and, where available, its rendered layout. Text extraction alone cannot establish which recommendation belongs to which finding or whether table formatting survived.

Keep a private working inventory of source units: chapter/topic, finding, paired recommendations, scope/conditions, applicable references and destination. Distinguish useful additions, repeated wording, complementary detail, context-specific alternatives and contradictions. “Everything” means accounting for all useful authored material, not duplicating repeated text or retaining old company particulars. Record exclusions and reasons outside the report.

Use an available document editing tool or library that preserves native DOCX structures; use `ooxml-cli` when available and suitable, checking its actual help before using commands. The bundled `extract_docx.py` is an extraction aid, not a lossless Word editor. Do not claim the skill itself installs an editor or that writing Markdown produces the requested Word file. If editing is unavailable, complete the content mapping and identify the missing execution capability; do not present that intermediate work as the finished Masterbericht.

## Consolidate by meaning and keep the pairs intact

For each source unit, find its actual topic in the chosen base. Keep existing suitable wording, then integrate useful additions beside it. Correct grammar and smooth joins in the author's style with minimal changes to meaning. Use the original authored reports and confirmed corrections as style evidence; the generated consolidation must not become its own proof of the author's voice.

- Merge repeated statements and genuinely complementary measures into a coherent entry without discarding useful reasoning, practical examples, conditions or links.
- Keep distinct situations separately editable in the relevant chapter. A manual pallet truck and an electric truck may require different measures even if their topic is related.
- Preserve an alternative as a concise, clearly scoped normal report entry or paragraph. Do not combine mutually exclusive company situations into one asserted finding or invent a fictional company that has every issue. Use a short descriptive topic/condition where needed, following the template's normal style rather than introducing an elaborate variant numbering system.
- Keep each finding aligned with the recommendations addressing that finding. If the source has paired columns, add or clone paired rows. If the template uses a different paired structure, preserve that structure. Do not create two independent long lists whose entries stop corresponding as they grow.
- A new recommendation that fits an existing finding belongs in that recommendation cell. A substantially different finding needs its own paired entry in the appropriate chapter. Review a source cell containing several topics rather than assuming all its paragraphs share one destination.
- Generalise company-specific facts for reuse while retaining the technical circumstances that make a passage valid. Do not turn a local arrangement or a one-off frequency into a universal requirement. Keep contradictions or unresolved technical scope in the external review notes until they can be resolved.

For introductions, positive observations and management summaries, preserve the base layout and useful reusable language. Do not stitch the histories and achievements of several companies into one factual account. Keep conditional alternatives clearly distinguishable and remove old identities. Include only the functions requested or already within the consolidation's scope.

The reusable library's generic negative findings remain unchanged unless separately requested. Editable findings in the Word master may retain the authored situations and useful alternatives; do not overwrite the application question structure merely to make it resemble the Word layout.

## Preserve the actual Word layout

Use the base document's section settings, headings, table widths, column grid, cell margins, borders, merged-cell relationships, paragraph and character styles, list indentation, numbering and header/footer layout. Clone suitable nearby structural elements for additional entries rather than pasting all content into one cell. When copying content from another DOCX, preserve or correctly remap the styles, numbering and hyperlink relationships it uses; relationship identifiers are local to each package.

Keep finding and recommendation content on the intended sides of each pair. Retain relevant emphasis and working links. Remove old company data from headers, footers and fields in the reusable copy as well as the body. Do not carry restricted source images into an uploaded output. Preserve source files unchanged.

Longer content can create unattractive page breaks. When the user accepts manual pagination cleanup, treat those breaks as cosmetic; do not shorten useful content, shrink all text or change the table structure to hide them. Pairing, readable cell contents and a valid editable document still matter. Distinguish a split row continuing across pages from a finding aligned with the wrong recommendation.

## Check the deliverable, not just the extraction

Before delivery:

1. Reconcile the source inventory: every readable useful unit is retained, merged without meaning loss, kept as a scoped alternative or explicitly set aside. A word count or paragraph count alone cannot prove coverage.
2. Re-extract the finished DOCX and inspect every changed finding/recommendation pair against its intended destination. Check for orphaned measures, duplicated blocks, lost conditions, wrong chapter placement and accidental loss of base content.
3. Check DOCX package integrity and internal relationships with available tools. Render or reopen the document when possible and inspect changed tables, headings, long entries and cross-page continuations. If rendering is unavailable, state that the visual layout remains unverified; do not equate XML validity with a visual check.
4. Read the final prose in the author's voice. Keep source citations, coverage notes, drafting instructions and calibration commentary outside the client-facing report. Retain applicable technical references in the author's convention.

Deliver the editable consolidated DOCX using a stable active name such as `Masterbericht_<author>_<locale>.docx`, or the name the user requested. Preserve the prior version in an archive. Include the personal library and guide when the full setup is requested, with a short external coverage/limitations note. Do not substitute a PDF, review HTML or text catalogue for the requested Word master.

## Connect the master to the next report

Build the library from the same reviewed source units, matched to actual application IDs/categories. Do not assume Word row numbers are library IDs. Preserve the intended coverage across Word and JSON even though their structures differ; do not force every Word passage into an unrelated generic question. Any unmapped useful material stays visible in the working coverage notes for resolution.

The consultant loads the adopted library when creating a new project. The new Sidecar embeds it. A normal recording session then needs the recordings, that Sidecar, the personal guide and this skill; neither the Word master nor a duplicate standalone library is a routine additional upload. Follow [dictation-and-writing.md](dictation-and-writing.md) through to the full updated Sidecar and clean preview.

After the consultant's review, follow [library-cycle.md](library-cycle.md) to preserve useful new wording. Update the Word master too when requested; a library update does not silently rewrite an existing Word master or a live project.


---

## Embedded resource: references/onboarding.md

# Build a colleague’s personal library from past work

For a complete author setup, produce the editable Word Masterbericht, personal JSON library and personal style guide from one review of the supplied reports. Follow [master-report.md](master-report.md) for consolidation inside the chosen Word report. If the user requests only some of these outputs, keep that scope. Build the guide from original authored writing and confirmed corrections, not from the assistant's newly generated master.

## Begin with the reports

A colleague may start by uploading all available anonymised reports in manageable batches. Inventory the whole collection: filenames, type, language, author, whether final/reviewed, duplicates and readable status. Read representative full reports before editing; then process the remainder with a coverage register. Do not claim the whole corpus was covered after sampling it for style.

The intended input excludes company-specific information and site photos that must stay on the work computer. Prepare text-only or image-stripped report copies locally before upload; blurring a company name does not make embedded site images eligible to leave the computer. Ask for anonymised copies when originals have not yet been uploaded. If identifiable originals are already present, keep originals unchanged and make a sanitised working copy before building shareable assets. Remove company/person names, contact details, exact site addresses, signatures, logos, revealing photo labels and document metadata where applicable. Do not describe text extraction or name replacement alone as complete anonymisation. Preserve technical context needed for the recommendation. This is a user-requested input constraint, not permission to erase their originals.

Start useful reading even if there is no library. To produce an importable library, later obtain the actual base library or export from AutoBericht in the right locale, including its generic findings and question structure. If necessary, guide them to create a project, select its language and export its library. Do not invent question IDs or reconstruct the entire self-assessment from memory.

## Read Word, PDF and JSON correctly

Word reports often put findings and recommendations in table cells. Preserve table, row and cell boundaries and reading order. `extract_docx.py` emits these plus hyperlink targets; it cannot read scanned images and does not render the page. Inspect the source visually if cell roles or relationships are ambiguous. For PDF, use text extraction and page inspection; scanned reports need OCR. Label unreadable sections and continue with readable ones.

A report is evidence of the author’s previous wording, not evidence about the next company. Existing library JSON may mix bootstrap text, authored replacements and appended text. A sidecar may contain drafts, final edits and explicit library actions. Review its workstate rather than assuming every stored paragraph is approved.

Translations need two sources of judgment: the original-language authored text for meaning and the author’s original writing in the target language for phrasing. A translated JSON need not sound like their own original reports. Establish which version is the original before comparing styles. Translate unique recommendations faithfully if requested; otherwise keep language variants distinct and ask only where the choice matters.

## Separate authored material and bootstrap

Use an identified bootstrap baseline where available. Compare recommendations exactly and by normalised whitespace before classifying them. Remove an untouched bootstrap block from the reconstructed recommendation library. Retain an authored replacement or addition, including edited/appended material that the author confirms they accepted. Do not delete text merely because it sounds generic, and do not attribute AI seed text to the author solely because it appears in a JSON.

When a retained addition depends on a removed seed sentence, preserve the authored meaning through minimal grammatical repair. Do not silently add back the full AI paragraph. Keep uncertain origin and incomplete dependencies in a short internal review list. If the baseline is unavailable, state that bootstrap removal cannot be proven exhaustively and use the reports as the stronger authoring source.

Generic negative findings and structure remain unchanged by default. The reconstruction concerns recommendations. Do not fill empty recommendation categories with invented content to achieve apparent completeness.

## Reconstruct the recommendation library

Maintain an internal candidate inventory with source location, extracted text, technical scope, candidate question/category and inclusion status. These locations need not appear in report prose.

For each candidate:

1. Identify the actual problem and action, preserving useful reasoning and practical examples.
2. Match the real question/observation category by meaning and scope. Use actual IDs and mappings from the supplied structure; several candidates may belong to one question, and a reusable passage may legitimately serve more than one category.
3. Correct language lightly. Remove old company particulars and unsupported carryover of numbers or frequencies. Keep technical conditions, alternatives and modality.
4. Compare with retained variants. Merge exact duplicates, retain meaningful alternatives and do not erase useful detail merely to shorten the library.
5. Keep the applicable technical links. Verify new/replaced checklist links against the primary publisher and correct language edition. A general guide must not be called a dedicated checklist. Do not make legal or technical upgrades under the guise of style correction.
6. Place variants in the application-compatible recommendation string, separated clearly (normally blank line, `---`, blank line). Keep a small external selection index if the corpus needs it; do not add an unrecognised schema inside the library.

Do not assume every paragraph in a given table cell addresses the same category. Conversely, do not split a condition from the action it limits.

## Learn the writing profile

Follow [style-calibration.md](style-calibration.md) and populate the common numbered [author-profile-template.md](../assets/author-profile-template.md). Give every colleague the same structure and depth of analysis while deriving their rules and examples from their own writing. Use the evidence order in [report-authoring.md](report-authoring.md).

Explain meaningful variation, turn observations into actionable rules, and run the internal drafting/comparison trial before calling the guide calibrated. Preserve the difference between authored examples, confirmed corrections and generated proposals. Keep a harmonised experiment separate from the source writing. If evidence is insufficient for a function, mark that part provisional and continue with supported material; do not require the author to fill gaps in a questionnaire.

## Reuse the style guide with a new project

The shared repository distributes the workflow. Each consultant keeps their personal style guide privately. “Author profile” and “style guide” refer to the same file. It records the writing conventions and may include a few approved examples extracted from the supplied reports; the consultant should not have to assemble an additional example collection.

For an ordinary report, the inputs are the MP3 recording(s), project Sidecar, shared skill and style guide. The library has already been loaded into the Sidecar by the application. Do not create or require an author pack, duplicate library upload or repeated onboarding. Record the guide version and identifiable embedded library provenance in the working notes without making these extra user tasks.

After review, retain explicit approved style corrections in a new version of the guide. A reusable library update is a separate requested operation; follow [library-cycle.md](library-cycle.md). Improve common behaviour in the shared skill separately, without copying personal examples or client facts into it.

## Onboarding delivery and coverage

Deliver the personal style guide and, when library creation was requested, the new `library_user_<author>_<locale>.json`; include the native editable Masterbericht for a full setup or requested Word consolidation. Reconcile their coverage against the same source inventory without forcing Word row numbers to serve as JSON IDs. Embed useful confirmed examples in the guide rather than requiring another upload. Keep the short homogeneity assessment and coverage summary separately: reports read, sections unreadable, paragraphs retained/merged, empty categories, uncertain mappings and bootstrap limitations. Preserve source versions. Validate a newly created library against the app's importer when available; the consultant loads it in the application for new projects. Do not bundle their corpus into the reusable skill itself.

“Complete” means every supplied readable report has been accounted for and its usable recommendations matched or explicitly set aside. It does not mean every generic question has a recommendation or that no future report can add useful material.


---

## Embedded resource: references/report-authoring.md

# Write the author's report, ready for substantive review

Read this before drafting any report text, including a first trial. AutoBericht saves time when the consultant reviews the judgment and can use the wording. A technically valid Sidecar that requires a prose rewrite has not met that goal. A rough recording is input to professional writing, not permission to deliver rough report text.

## Establish the authoring contract from available evidence

Use the current user's instructions and corrections first. Then use their confirmed profile and approved examples, their own finished reports in the target language, and the supplied library. Treat unreviewed workstate, generated rewrites and translated bootstrap text as weaker evidence. An assistant's suggestion is not an approved example merely because the conversation continued. Do not assign a percentage of style fidelity or claim a perfect match without a defined evaluation.

For a normal visit, read the supplied style guide as that profile and use the library already embedded in the Sidecar. The guide controls expression; the embedded library supplies candidate content, whose claims still need current evidence. Approved examples mean existing authored or confirmed passages when available, often within the guide; do not ask for a separate examples collection or library as a routine fifth input.

Before composing, establish these choices in a short **internal** working note:

- Report locale and the author's voice: impersonal, first-person plural, direct instructions or another evidenced form.
- Findings: usual attribution, sentence structure, degree of detail and treatment of partial implementation.
- Recommendations: opening verbs, modality, actors, paragraph structure, explanations and practical examples worth retaining.
- Output structure: actual chapter/row identities, finding versus recommendation fields, summary/positive conventions, reference placement and requested scope.
- Explicit dislikes or corrections, with the source that supports each preference.

Do not ask the consultant to fill in that note or choose a paragraph menu. Use the embedded library if a standalone profile is missing; begin with a provisional profile drawn from the supplied authored material. Read several relevant examples rather than treating the first seed paragraph as the author's style. Ask for one missing example only if competing conventions would materially change the result and the available material cannot resolve them. Do not turn optional calibration into a prerequisite for processing the recording.

Preserve each author's choices. French infinitives, “Nous recommandons”, a four-paragraph structure or a particular attribution are not universal defaults. Preserve requested structures when provided; do not force every short finding or recommendation into an invented template.

## Compose from evidence and existing writing

For each report item, settle the supported situation and the intended action before writing. Choose the real destination question/category. Keep the evidence mapping and source locations outside the report.

1. **Keep useful authored wording.** Start with the relevant finding and recommendation passages. Check each claim against the current evidence before keeping it: a library diagnosis is a wording candidate, not evidence that this company has that problem. Adjust scope, attribution, partial implementation, grammatical joins and case-specific details. Remove unsupported claims even if they are central to the generic sentence. Do not paraphrase good text merely to make it look newly generated.
2. **Assemble the recommendation.** Select the relevant sentences across variants and, where appropriate, neighbouring categories. Keep conditions, useful reasoning, examples, implementation detail and the author's preferred sequence. Remove duplication and irrelevant remedies; do not compress everything into generic “clarify, communicate, monitor” advice.
3. **Fill only a real gap.** If the library has no suitable wording, write the missing passage using the same actors, verbs, register and level of detail. An empty library entry does not excuse omitting a clear, supportable recommendation. It also does not authorize inventing a technical requirement.
4. **Keep professional meaning.** Preserve who said what, the extent of the issue and what remains uncertain. Correct speech disfluencies and grammar without copying verbal filler or turning an impression into a proven failure. Keep observations and measures in their respective fields.
5. **Read the result as the author.** Would this person put the paragraph in a client report without deleting framing, translating abstract wording into concrete language, or restoring useful detail? Revise it now if not. Do not ask the user to diagnose avoidable prose defects.

Use the consultant's reporting perspective when authorized by the supplied observations. “Selon nos discussions…” attributes interview evidence without pretending the model attended the visit. Do not wrap that evidence in “le consultant décrit”, “selon la dictée”, “les échanges dictés montrent” or “the transcript indicates”. Similarly, write the recommendation itself in the author's voice, not “the consultant recommends that…”. An explicit request for third-person reporting takes precedence.

Plain wording is a default when examples do not settle a choice: name the object, actor, action and concrete difference. Do not replace “les personnes interrogées donnent des indications différentes” with an abstract account of “la traduction des résultats en modalités opérationnelles”. Do not add an explanatory final sentence simply to give every paragraph the same shape.

### Example: adapt the supplied voice, not a universal voice

Synthetic input: an inspection register exists, but several overdue actions remain open. The author provides these relevant library sentences:

- Finding: “Les mesures définies ne sont pas systématiquement suivies jusqu'à leur réalisation.”
- Recommendation: “Définir avec les responsables les délais de réalisation. Examiner les mesures ouvertes lors des séances de secteur.”

The supported finding is: “Un registre des contrôles est disponible. Plusieurs mesures restent ouvertes après les délais convenus.” Overdue actions establish delay; by themselves they do not establish a lack of follow-up. Use the generic finding about follow-up only if the current testimony supports that additional claim. Keep or lightly adapt the supplied recommendation where it fits. Do not invent absence of the register, rewrite the delay as “le consultant relève un déficit de traçabilité”, or add a new reporting system.

If another author's approved recommendation instead says “Nous recommandons de convenir des échéances avec les responsables et de reprendre les actions ouvertes lors des réunions de secteur”, retain that voice. A helper must not mechanically turn every recommendation into infinitives.

## Keep output boundaries explicit

| Destination | Belongs here | Does not belong here |
|---|---|---|
| Report fields and clean preview | Finished findings, recommendations, scoped synthesis/positives and relevant technical references | Transcript timestamps, confidence labels, source IDs appended as prose, assistant narration, reviewer instructions, explanation of drafting choices |
| Working review file | Time-to-row/photo mapping, uncertain transcription, unresolved decisions, wording provenance and checks actually run | A competing version of the client report |
| System-improvement file | Comments about AutoBericht, tag naming, UI behaviour, import/export, workflow or the skill | Findings about the client's SST practices |
| Transcript | Faithful recognized speech, language changes and marked recognition uncertainties | Silent replacement with a summary or the polished report |

These boundaries cover `findingText`, `recommendationText`, chapter positives/front matter, summaries, captions and any photo notes that the application may display or export. Photo notes should describe the item when needed; do not use them as a hidden evidence database. Preserve existing unrelated notes and source/customer fields.

A clean preview contains the **same report text** as the Sidecar, with headings appropriate to the actual structure. Do not improve only the Markdown while leaving the rejected wording in JSON. Do not append “Repère de revue”, “Source de la dictée”, “à vérifier sur la photo …” or a mini-audit below each paragraph. The working review file may group these details by row instead.

Substantive uncertainty belongs in natural report language when it is itself a supported finding: for example, “Selon nos échanges, l'attribution du contrôle n'est pas clairement définie.” An unresolved transcription or the assistant's inability to inspect a photo is a processing limitation, not a client failing. If only a question was dictated, put it in the working questions list and leave the corresponding finding/score unchanged. If part of a finding is clear, draft that part and keep the unresolved extension outside it. Do not hide a known limitation by making the report sound certain.

## One delivery after internal preparation and repair

“One shot” means the user should not have to supervise the internal passes. Complete the available work before returning it:

- Reconcile the full transcript, later corrections, withdrawn statements, positive evidence and system comments.
- Map and assemble the requested scope in the author's voice. A first batch is not an instruction to manufacture a full-company diagnosis or replace an existing management summary; update a summary only when requested or within the agreed report scope.
- Apply changes to a full Sidecar copy. Validate preservation and actual application behaviour when relevant code is available.
- Generate the clean preview from the finished fields. `scripts/report_preview.py` can do this for included rows, chapter positives and chapter 0 front matter and report possible process-language leakage separately. It does not write prose, render photos, validate facts or certify style.
- Read **all changed client-facing text**, not only a sample, against the authoring contract and matching authored passages. Check field roles, scope, modality, concrete actors/actions, unnecessary abstraction, duplication, and whether useful detail was lost.
- Apply the personal guide's specific rules for each report function and inspect joins between reused and newly written sentences. Then read across the report for unintended shifts of voice. Fix the cause of a recurring mismatch instead of asking the consultant to rewrite each occurrence; retain legitimate differences between findings, recommendations and summaries.
- Resolve delivery problems found by these checks, regenerate affected outputs, then verify those changes. A clean keyword scan is not a substitute for this semantic/style review.

Stop when the requested material is accounted for, technical/structural checks appropriate to this edit pass, and no identified prose or output-boundary defect remains unresolved. Do not keep rewriting already suitable paragraphs to pursue an invented style score. Do not claim this finite review guarantees error-free transcription or perfect imitation.

Deliver a full draft Sidecar and clean preview, with the transcript and compact working review material separately. Create a separate system-improvement Markdown when such comments occur. Keep detailed coverage/validation records available without making the final response another report. If uncertainty cannot be resolved, name the affected decision in the working file and deliver the supported remainder. `done=false` means substantive review is still needed; it is not permission to leave avoidable prose cleanup to the author.

After user review, add only genuinely approved corrections to their private profile/examples. Record the reusable lesson and its scope; do not copy client facts into the shared skill or infer approval from silence. Use those corrections on the next run so the same editorial work is not requested again.


---

## Embedded resource: references/repository-context.md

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


---

## Embedded resource: references/sidecar-contract.md

# File contract and safe execution

Verified against the local AutoBericht code at revision `6d6e32b5f9533103e006512514f42ca0776142e7` on 6 September 2026. This is a compatibility snapshot, not a promise about every future version. The supplied project is the authority for its actual IDs and keys.

## Data ownership

| Object | Meaning and rule |
|---|---|
| `sidecar.report.project` | Report project, with `meta` and `chapters[].rows[]` |
| `row.id` with chapter ID | Existing report destination; preserve identity and order |
| `row.master.finding/recommendation` | Starting library text; keep intact when drafting workstate |
| `row.customer` / `customer.items[]` | Imported answers, comments and evidence; preserve all source fields |
| `row.workstate.findingText` | Case finding, lightly adapted from the generic text |
| `row.workstate.recommendationText` | Selected and assembled case recommendation |
| `selectedLevel` | Integer 1..4; current display 0/33/66/100 |
| `scoreTouched` | True for adopted manual/dictated assessment; prevents self-assessment defaults from overwriting it |
| `includeFinding`, `includeRecommendation` | Inclusion controls; independent of review status |
| `done` | Report row reviewed/ready; final export requires includeFinding AND done |
| `priority` | Existing 0..4 control; do not infer from selectedLevel |
| `chapter.meta.positivesText/positivesInclude/positivesDone` | Chapter positives, included for drafting and left for consultant review |
| `chapter.meta.frontMatterText` | Chapter 0 introduction/context; preserve other chapter metadata |
| `libraryAction`, `findingLibraryAction` | Off/Append/Replace queues for native library update; not proof that the text is generalised |
| `sidecar.photos.photos[path]` | Photo record keyed by the actual project-relative path |
| `tags.report`, `tags.observations`, `tags.training` | Arrays of exact option values, not invented translated labels |
| `sidecar.photos.photoTagOptions` | Available options with values/labels; preserve them |
| `sidecar.photos.photoRoot`, `meta`, `spider`, other branches | Preserve unless explicitly part of the task |

The double `photos.photos` nesting is intentional. The sidecar contains tags/notes, not the image pixels. Standard rows may group several self-assessment items; inspect `id`, `originalId`, `groupId` and `collapsedId` where present. A statement about one sub-item must not be assigned to every sibling automatically.

Field observations are normally in chapter 4.8 and have type `field_observation`. Match them by `tag` against current options/library values. Do not assume a numeric `4.8.x` ID identifies the same category in every project. Summary rows and observations receive no implementation score.

## Work on a copy

Read the complete JSON programmatically and preserve unknown data. Record its SHA-256. Apply only intended changes. If the source changed while drafting, re-read and reconcile before writing; do not overwrite another editor’s updates. Keep original and output under different names. The supplied helpers refuse to overwrite an existing output.

The draft editor switches the relevant library action to `off` when changing a finding/recommendation so the new project text cannot be queued accidentally for library export. This does not discard the separate closeout library workflow. It sets `scoreTouched` and aligns `autoScoreLevel` for an explicit level edit. Material changes reset Done unless the edit plan explicitly records the consultant’s validation.

Writing nonempty `findingText` or `recommendationText` through `sidecar_tool.py` automatically sets both inclusion flags to true unless the same row edit explicitly supplies a different flag. This applies to standard findings and field observations. Adding an observation tag to a photo also includes the matching existing observation row and clears Done. An explicit row-level include/Done choice in the plan takes precedence. The helper checks that the tag maps to exactly one existing observation row; initialise missing categories through the app before applying the plan.

PhotoSorter's save performs the same activation for newly assigned observation tags, including rows it creates from current tag options. A report tab open at the same time reconciles new photo assignments before saving. Merely having a category in the library, reopening a project, saving an unchanged tag or removing a tag does not activate or exclude rows. Report-section tags and training tags are photo classifications; they do not activate all negative findings in a whole section. Raw JSON written by another tool must explicitly follow these rules; arbitrary external file edits do not run this helper automatically.

## External edit plan

For dictation use [structured-visit.md](structured-visit.md): its reconciled plan compiles to this narrow editor format. The visit helper additionally rejects photo paths absent from the input and checks each declared destination against the final file. This is a helper format only. Do not insert it into `project_sidecar.json` or represent it as the app’s native patch API.

```json
{
  "format": "autobericht-editor-patch/1",
  "sourceSha256": "SHA256_OF_THE_ACTUAL_INPUT_FILE",
  "rows": [
    {
      "chapterId": "EXISTING_CHAPTER_ID",
      "rowId": "EXISTING_ROW_ID",
      "changes": {
        "findingText": "Case-specific finding",
        "recommendationText": "Assembled recommendation with applicable links",
        "selectedLevel": 2,
        "includeFinding": true,
        "includeRecommendation": true,
        "done": false
      }
    }
  ],
  "photos": [
    {"path": "photos/resized/ACTUAL_FILENAME.jpg", "observationsAdd": ["EXISTING_CATEGORY_VALUE"]}
  ]
}
```

Replace the illustrative IDs/hash/path with actual values. Omit fields not being changed and omit `selectedLevel` for observations/summaries. The plan also accepts `chapters: [{"chapterId":"EXISTING_ID","changes":{"positivesText":"Case positive"}}]`, with `positivesInclude`, `positivesDone` and chapter 0 `frontMatterText`. Nonempty positive text enables inclusion; changed positive text clears Done unless explicitly supplied, and chapter library actions become off. Other chapter metadata stays intact. Photo changes also support `reportAdd`, `reportRemove`, `observationsRemove`, `trainingAdd`, `trainingRemove` and replacement `notes`; preserve the original notes unless replacement is intended. The helper cannot prove that a named image exists: verify against the supplied sidecar or permitted text-only filename manifest. Verify actual image resolution later in the local app; do not request image uploads.

Run from the skill folder, or resolve these paths relative to the installed skill:

```sh
python3 scripts/sidecar_tool.py inspect project_sidecar.json > project_index.json
python3 scripts/sidecar_tool.py apply project_sidecar.json edits.json project_sidecar_draft.json
python3 scripts/sidecar_tool.py validate project_sidecar.json project_sidecar_draft.json
```

The helper rejects stale hashes, unknown rows, changes outside the allowed fields, unknown new tag values, invalid levels and accidental changes to customer/master data. It supports the nested current format. It does not add chapters, add observation categories, migrate flat legacy sidecars or calculate the spider chart. For those tasks, use the current app code or an app-exported migrated file, preserving the source.

## Clean preview and authoring review

After applying and validating the edit plan, generate the preview from the same fields:

```sh
python3 scripts/report_preview.py project_sidecar_draft.json report_draft.md > preview_checks.json
```

This copy-only helper includes rows with `includeFinding=true` even when Done is false, respects the recommendation flag and observation/summary order, and preserves their field text. It does not fall back to generic library text if a case field is missing. Identifiers shown in headings are persistent row IDs, not a claim about the final export's display numbering.

Inspect its separate diagnostics before delivery. `reviewCandidates` locates possible process annotations or outside narration; resolve these against the authoring contract, without blindly removing legitimate quotations or an explicitly requested third-person voice. A successful exit means the preview was generated, not that prose or evidence passed review. `chapterTextRendered` lists included positives (even before Done) and chapter 0 front matter, rendered verbatim. `chapterTextNotRendered` lists excluded chapter text. The preview does not render photos or Word layout. Review other changed client-facing fields too.

Keep diagnostics and unresolved decisions outside `report_draft.md` and report fields. Apply wording corrections to the Sidecar, then regenerate the preview. See [report-authoring.md](report-authoring.md) for the required semantic/style review; keyword matching cannot perform it.

## Library additions

```json
{
  "format": "library-additions/1",
  "sourceSha256": "SHA256_OF_CURRENT_LIBRARY",
  "additions": [
    {
      "kind": "observation",
      "key": "EXISTING_CATEGORY_VALUE",
      "text": "Reviewed, generalised recommendation with its relevant references",
      "reviewed": true,
      "generalised": true
    }
  ]
}
```

Use `kind: "entry"` with the real library entry ID for question recommendations. The true flags record the assistant’s completed review; the script cannot establish them automatically.

```sh
python3 scripts/library_tool.py library_current.json additions.json library_next.json
```

This appends to existing targets and preserves the generic findings. It checks exact duplicate blocks; the assistant must also resolve semantic overlap and contextual scope.

## Repository verification, when available

For the originating repository `odcpw/autoreport`, use the user-provided accessible checkout, connector or source archive. Do not assume permission to the repository from this name alone. Read:

- `docs/autobericht/workflow.md` and `README.md` for app operations;
- `program/mini/shared/import-self.js` for customer mapping;
- `state.js`, `normalize.js`, `seeds.js` in that shared directory for scores, row types and library imports;
- `report-rows.js` for inclusion/export gates;
- `io-sidecar.js` and `sidecar-storage.js` for file merging and library updates;
- `program/mini/photosorter/io-sidecar.js`, `photos.js`, `tags.js` for photo storage;
- the relevant tests and `program/tests/helpers.js` for actual import/normalisation checks.

Do not treat `experiments/ai-voice-report` or `experiments/ai-evidence-lab` as a finished main-app dictation pipeline; the inspected documentation identifies them as isolated experiments.

Report verification in layers: valid JSON and preserved unrelated data; actual application normalisation/import if run; interactive load/export if performed. One level does not prove the next. The returned sidecar should be complete and downloadable even if final app import remains for the consultant to verify. Do not call an unvalidated file a finished compatible sidecar.

The optional Node.js helper exercises those modules without changing the repo:

```sh
node scripts/verify_app.cjs /path/to/autoreport library_next.json project_sidecar_draft.json
```

Omit the sidecar argument when checking only a library. For an ordinary visit, use `node scripts/verify_app.cjs --sidecar /path/to/autoreport project_sidecar_draft.json`; this checks existing row and chapter text/flags through the actual app without requesting a separate library file. A failure after app evolution requires investigation; do not weaken the checks to make an incompatible file pass.

The checker also reports recommendation coverage. The current importer looks up standard library entries using each question group's collapsed ID. Text stored only under individual sub-item IDs may pass schema validation yet never reach a new project's rows. A coverage failure lists the affected IDs and exits unsuccessfully. Resolve their mapping in a library copy; do not silently discard those passages or treat schema validity as complete import coverage. Section headers may share IDs with actual rows and must be excluded from row lookup, while remaining unchanged in the file.


---

## Embedded resource: references/start-and-capabilities.md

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


---

## Embedded resource: references/structured-visit.md

# Saved evidence, then a reconciled Sidecar

Use this procedure for visit dictation, including photos, chapters, interviews,
positives and summaries. The assistant does the extraction and writing. The
maintained scripts do the bookkeeping and exact file application. Do not generate
a replacement processor for each visit, rely on conversation memory for coverage,
or write the report straight from one long audio summary.

## Start and resume

Run helpers from `skill/source/scripts/` in the repository, or `scripts/` beside
the extracted/installed SKILL.md. Below, `SCRIPTS` means that resolved directory;
use absolute paths in execution. Keep private working folders outside the checkout.
All commands are for the assistant to execute, not a checklist for the consultant.

1. Read the available Sidecar and personal guide. Resolve actual photo paths,
   persistent `photoNumber` values, tag options and chapter/row IDs. Preserve the
   imported customer answers/comments. Use `sidecar_tool.py inspect` and targeted
   JSON reads; never infer photo numbers from array order.
2. Follow [transcription-runtime.md](transcription-runtime.md). Retain the raw
   timestamped output and audio manifest. Transcribe all chunks before attaching
   that recording. Multiple recordings can be attached in their stated order;
   clarify order only if it changes the interpretation of corrections.
3. Create one saved visit folder. Attach whichever inputs exist; ask only for
   missing inputs, while transcribing and capturing clear evidence independently.

```sh
python3 SCRIPTS/visit_tool.py init /work/visit --sidecar /inputs/project_sidecar.json --style-guide /inputs/style-guide.md
python3 SCRIPTS/visit_tool.py attach /work/visit --transcript /work/transcription/transcript.json
python3 SCRIPTS/visit_tool.py status /work/visit
python3 SCRIPTS/visit_tool.py show /work/visit --batch b0001
```

`init` refuses an existing folder. To resume, use `status`, then `show` for
`nextBatch`; do not reinitialise. `attach` can add a missing Sidecar/guide or another
recording later. Exact repeated attachments do nothing. It rejects a changed
version of an attached input. If the consultant edited the Sidecar meanwhile,
create a new visit copy and reconcile the changes against that latest source.

The folder holds `visit.json`, hashed input copies and revision history. Keep it
and the separate transcription folder for resumption; these contain private visit
information. Save a downloadable working archive before losing a temporary Work
environment. Repo access restores the tools, not a previous session's private
progress. Only one writer should update a visit folder at a time.

## First pass: capture every statement

The helper divides the transcript into batches of roughly 1,400 words or 60
segments. These are extraction batches, separate from audio chunks. Read each
batch in full, together with its `contextBefore` and relevant preceding/following
segments. Carry the active photo(s), chapter/question, speaker, topic, and whether
the consultant is reading or evaluating in `contextAfter`. A batch boundary must
not reset “this photo”, “also”, a list of tags, or an unfinished qualification.

Create one evidence item per distinct meaning, retaining attribution, negation,
scope, uncertainty and conditions. A segment can produce several items; an item
can quote several segments. Capture each tag and report destination separately.
Classifying a photo by a category alone does not prove a defect. Draft its finding
only from actual testimony. Reading a generic negative finding aloud is not
confirmation of that failure.

Checkpoint format (replace example IDs, quotes and targets with real values):

```json
{
  "format": "autobericht-checkpoint/1",
  "revision": 1,
  "batchId": "b0001",
  "coverage": {
    "t001:c0001:s00001": {"status": "captured", "itemIds": ["i1"], "reason": ""}
  },
  "items": [{
    "id": "i1", "kind": "interview", "state": "active",
    "text": "Full meaning of the interview point, including its qualifications.",
    "sources": [{"segmentId": "t001:c0001:s00001", "quote": "Exact words from that transcript segment"}],
    "photos": [], "chapters": ["ACTUAL_CHAPTER"],
    "destinations": [{
      "id": "d1", "status": "apply",
      "target": {"kind": "row", "chapterId": "ACTUAL_CHAPTER", "rowId": "ACTUAL_ROW", "field": "findingText"}
    }]
  }],
  "reviewed": false,
  "contextAfter": {"photoPaths": [], "chapterIds": ["ACTUAL_CHAPTER"], "topic": "Consultation during the interview"}
}
```

```sh
python3 SCRIPTS/visit_tool.py checkpoint /work/visit /work/checkpoint.json
```

Use the current `revision` from `show`/`status`. An exact retry is a no-op; a stale
different edit fails. Commit a batch with `reviewed:true` only after comparing
every segment with the captured items. Partial checkpoints are allowed. Every
segment must have one coverage disposition:

| Status | Required meaning |
|---|---|
| `captured` | `itemIds` link to every extracted meaning, with exact source quotes |
| `context` | `reason` explains silence, checklist reading, navigation or other non-report content |
| `duplicate` | `reason` and `duplicateOf` point to the handled original overlap segment |
| `unresolved` | `reason` states what cannot be interpreted yet |
| `pending` | Still unprocessed; blocks delivery |

Empty recognition also creates a pending review entry. Check the corresponding
audio before calling it silence. Retain overlap until the assistant explicitly
identifies duplicates; similar wording at different times may be a new issue or
a correction. Check every named photo and every tag against the full passage,
including references continued into the next batch.

Item `kind` is one of `observation`, `interview`, `assessment`, `recommendation`,
`positive`, `correction`, `instruction`, `question`, `context`, `system_feedback`.
Item `state` is `active`, `excluded`, `superseded` or `unresolved`. Nonactive items
need `reason`. Keep off-record and software feedback out of report destinations;
use excluded items with a reason and produce a separate feedback file if useful.

Without a Sidecar, capture the testimony and spoken identifiers in item text;
leave `photos`, `chapters` and `destinations` empty until identities can be
resolved. Without a guide, capture evidence but defer final prose. Do not invent
the missing project structure or substitute another author's style.

## Destinations, corrections and scope

An active item can have multiple destinations. Give each a unique ID and the
specific supported angle. A leadership interview point may inform organisation
and employee participation without duplicating the full paragraph or lowering
every associated score. Add recommendation destinations based on the applicable
library measures even if the consultant did not dictate the remedy; these are
proposals for review, not claimed agreements with the company.

| Target `kind` | Exact target fields beyond `kind` | Plan value |
|---|---|---|
| `row` | `chapterId`, `rowId`, `field` | Workstate text, level or flag |
| `chapter` | `chapterId`, `field` | `positivesText`, `positivesInclude`, `positivesDone` or chapter 0 `frontMatterText` |
| `photo_tag` | `path`, `group`, `value`, `operation` | `true`; operation is `add` or `remove` |
| `photo_notes` | `path` | Text to append, preserving existing notes |

Row fields: `findingText`, `recommendationText`, `selectedLevel`,
`includeFinding`, `includeRecommendation`, `done`, `priority`. For non-text row or
chapter fields, record the intended typed value in destination `expected`, for
example `"expected": 3` for a mostly implemented standard question. This prevents
the later writing pass silently changing the assessment. Do not score observations
or summaries. Use existing option **values** for photo tags and exact existing
paths. Each tag gets a destination, even when several concern the same photo.

Destination `status` is `pending`, `apply`, `already_present`, `excluded` or
`unresolved`. The latter three need `reason`. `already_present` means leave that
input unchanged: the plan must still name it and match its original value exactly.
An active item must have a destination or an explicit nonactive disposition before
delivery. All destination decisions remain in the record, including exclusions.

Add a late correction as a new item with its own source quote. Update the old
item to `superseded`, with `reason` and `replacedBy: ["NEW_ITEM_ID"]`. If only part
of an old multi-point item changed, create replacement items for its unaffected
parts too. Superseded destinations cannot be applied; replacement cycles fail.
Resolve corrections across recordings before composing the final text.

After extraction, use checkpoints without `batchId` to reconcile existing items:

```json
{
  "format": "autobericht-checkpoint/1", "revision": 4,
  "updates": [{"id": "i1", "state": "superseded", "reason": "Later explicit correction", "replacedBy": ["i9"]}]
}
```

Updates can change state/reason/replacements and merge `destinations` by ID.
Source quotes and evidence text remain immutable. To amend an interpretation,
append a corrected item rather than silently changing its history. Use the
source batch to update coverage links when adding items during the second pass.

If the consultant requested all 250 photos or specific chapters, record that
scope via `"scope":{"photos":["actual/path.jpg"],"chapters":["actual-id"]}` in a
checkpoint. Scope is additive and each identity must be accounted for, including
explicit exclusions/uncertainties. Do not assume the entire library was dictated
merely because its rows exist. Never reduce scope to conceal an omission.

## Second pass: assemble and reconcile

Sweep the complete transcript against the saved record, checking every distinct
statement, tag, chapter angle and correction. Inspect by photo and chapter as
well as by recording to catch cross-batch omissions:

```sh
python3 SCRIPTS/visit_tool.py show /work/visit --photo actual/path.jpg
python3 SCRIPTS/visit_tool.py show /work/visit --chapter actual-id
```

Then assemble prose from the current project's relevant library paragraphs and
personal guide using [dictation-and-writing.md](dictation-and-writing.md). Preserve
existing case content unless testimony explicitly changes it. Combine all active
evidence for a target before writing that field once. Review each final clause
against its sources and library conditions; technical references follow the
selected recommendations, while working source quotes stay outside the report.

Create an external plan:

```json
{
  "format": "autobericht-visit-plan/1",
  "revision": 5,
  "sourceSha256": "HASH_FROM_VISIT_JSON_SIDECAR",
  "review": {"transcriptAgainstRecord": true, "proseAgainstEvidenceAndStyle": true},
  "actions": [{"destinationIds": ["d1", "d7"], "value": "Final finding combining both supported aspects."}]
}
```

One action can cover several evidence destinations only if their target is
identical. Every active `apply`/`already_present` destination must occur exactly
once. Missing tags, a forgotten secondary chapter, conflicting add/remove actions,
stale input hashes and stale revisions fail. The two review flags attest to the
assistant's actual completed checks; the script cannot certify semantic fidelity.

Before publishing delivery, run `check` to generate the preview and inspect its
diagnostics without creating the final folder. Fix wording in the plan, then rerun:

```sh
python3 SCRIPTS/visit_tool.py check /work/visit /work/plan.json
python3 SCRIPTS/visit_tool.py finish /work/visit /work/plan.json
python3 SCRIPTS/visit_tool.py verify /work/visit /work/plan.json /work/visit/delivery/project_sidecar_draft.json
```

`finish` writes a new `delivery/` folder atomically: the complete Sidecar, matching
Markdown preview, saved plan and checks. It preserves customer answers, masters,
paths/numbers, unrelated fields and untouched content. Draft text and newly added
observation tags enable Include; changed rows remain Done=false unless explicit
consultant validation is recorded. Chapter positives follow the same review rule.
`finish` also verifies every declared destination value after automatic inclusion/review effects; conflicting preservation choices must be reconciled explicitly. `verify` compares the entire delivered Sidecar against the reconciled result.
When a checkout and Node are available, also run `verify_app.cjs --sidecar REPO
SIDECAR` for actual application normalisation. This does not require a separate
library upload and is distinct from an interactive local import/export test.

Unfinished batches, missing inputs or unaccounted requested scope block delivery.
Unresolved decisions also block by default. Use `--allow-unresolved` only to
deliver an explicitly partial draft with those decisions disclosed separately;
its `readyForReview` remains false. Never imply unread content was handled.

After delivery, keep the working folder for a follow-up. A changed final delivery
must go into a new visit copy, preserving the earlier version. The consultant
receives the Sidecar and readable preview first, with only real questions stated
briefly. They do not need to operate or read the internal JSON record.

## What the checks establish

The scripts check source duration/chunk coverage, segment dispositions, declared
destinations and exact file changes. They cannot detect words omitted or misheard
by the speech engine, nor prove that an extraction contains every meaning of a
sentence. Source quotes constrain fabrication but do not replace the second pass.
Check suspect recognition, negations, photo numbers and dialect passages against
audio when playback/transcription tools permit; otherwise expose the uncertainty.
Never report “nothing can be lost” or claim real speech testing from synthetic
accounting tests. Photos are not inspected by this workflow.


---

## Embedded resource: references/style-calibration.md

# Give every colleague the same depth of style work

Read this when creating or substantially revising a personal guide. Use the common numbered structure in [author-profile-template.md](../assets/author-profile-template.md). The structure and review standard are shared; the writing rules, vocabulary and examples belong to the individual. A colleague should receive a usable writing guide, not a few flattering adjectives or a renamed copy of another author's profile.

The outcome is prose that needs little editorial rewriting, with substantive review left to the consultant. Instructions alone cannot establish that outcome: check the guide against real writing and learn from actual corrections. For an ordinary visit with an established guide, use [report-authoring.md](report-authoring.md); do not repeat onboarding or require more uploads.

## Establish the evidence and variation

Use the source inventory and reading workflow in [onboarding.md](onboarding.md). Distinguish original authored prose, translations, accepted edits, untouched bootstrap and generated drafts. Sample across report functions and different reports for initial style inference, then account for the full supplied corpus. Repeated copies of one library paragraph are one writing example, not several independent confirmations.

Keep only the private notes needed to support important rules or resolve conflicting examples; reuse the source inventory instead of creating a second register. A current explicit instruction governs; an observed convention stays an inference until confirmed. An author need not personally approve every ordinary inference for useful work to proceed. Keep provenance out of report prose and avoid making these notes another required input for future visits.

Explain variations before harmonising them:

- A summary may be more discursive than a recommendation.
- An interview finding may need different attribution from a direct observation.
- A technical condition may justify a longer sentence.
- A translation may preserve foreign syntax without reflecting the author's target-language voice.
- Later reports or explicit corrections may supersede earlier preferences.

If two incompatible habits remain and the difference materially changes drafting, ask one focused preference question while continuing the clear work. Otherwise retain the context-dependent alternatives. Correct language errors without treating harmless variation as a defect.

## Write rules that can generate text

Populate every numbered section of the common template with applicable evidence, or a short statement that evidence is missing. Keep the same level of attention to findings, recommendations and other requested functions even when one colleague supplies fewer reports. A smaller corpus justifies a more provisional guide, not invented certainty or padded generic advice. Use the author's language for the finished guide.

For each important rule, capture **when it applies → what to write → an authored example → exceptions or limits**. Describe the sentence-level decision, not merely the desired impression. For example, determine whether this author opens a measure with an infinitive, “we recommend”, a named actor or another form; do not choose one for everyone. Distinguish usual sequence from mandatory structure.

Embed a few complementary examples directly in the guide. Use actual authored wording or explicitly approved corrections, anonymised without changing technical meaning. Keep proposed rewrites labelled as proposed. No invented frequencies, actions or diagnoses are justified by the need for a neat example.

Retain useful detail. Shorter is not automatically closer to the author. Equally, an elaborate guide must not cause the assistant to add an explanation, slogan or extra paragraph to every simple measure. The guide should explain when to stop.

## Check that the guide works

Check a newly built guide on a few representative passages, preferably in the actual draft already being prepared. This is ordinary internal editing, not a separate certification exercise. Use the comparison below when the style is uncertain or a substantial new guide needs a trial; do not manufacture extra tests when the current drafting and review already establish the relevant choices.

1. Where the corpus permits, set aside passages from a different report or topic before drawing the initial rules. Choose complementary functions: a finding with attribution or partial implementation, a short recommendation, a developed recommendation and a summary or positive if that function is available. If all sources have already influenced the guide or only a small corpus exists, label the trial a reconstruction or limited-coverage check, not an independent test.
2. Make neutral content briefs from the held-aside passages, retaining every relevant fact, actor, action, condition and qualification. These are reconstructed briefs, not transcripts. Draft from the brief and guide with the original wording set aside; do not merely copy the reference and call that validation. When original passages remain visible in the same context, acknowledge that limitation rather than claiming a blind test.
3. Compare the result with the authored reference for perspective, attribution, grammatical form, modality, vocabulary, order, rhythm and useful detail. Separately check meaning and unsupported additions. Different valid wording is not automatically a style failure. Classify each mismatch as a style issue, meaning/coverage error, technical uncertainty or acceptable variation; do not collapse them into a made-up percentage.
4. Tighten the rule that caused a real mismatch and repair the draft. Recheck affected functions; try another unused passage where available if the rule changed materially. Stop when no identified avoidable mismatch remains in the trial. Do not claim that a small trial proves all future prose will match.

Check paragraph assembly where the actual work combines library ideas: preserve their conditions, remove overlap and inspect the joins in the author's voice. Use a small additional example only if it resolves a real doubt; do not invent a technical scenario to fill a checklist.

Keep any useful comparison and unresolved choices with existing private working notes. The personal guide needs usable rules and examples, plus a brief qualification only where evidence is weak. If a real choice about voice remains, show a short sample to the author and ask about that choice alone. Do not require approval of obvious grammatical repairs or wait for a general endorsement before finishing the rest of the requested work.

## Apply the guide and learn from editing

On each new report, select and assemble the actual library wording before generating missing text. Review every changed passage against the applicable guide rules and examples, including transitions between reused and new sentences. Check the report as a whole for unintended shifts of voice while preserving legitimate differences between functions. Correct the Sidecar and regenerate its preview together.

When the author supplies edits, inspect what they actually changed. Learn a reusable style preference only when the edit or explanation supports that interpretation. A new company fact, technical correction or one-off instruction is not a global writing rule. Explicit reusable corrections take precedence over older inferred habits; update the rule and its example together so the next report does not demand the same rewrite.

Deliver one personal guide with a stable active filename. Keep the shared method, empty template and synthetic examples in the repository; personal reports, populated guides, libraries and correction records remain private. Reformatting an existing good guide should retain its specific rules and examples, not replace detailed work with empty headings. There is no need to rebuild an established profile solely because the shared structure gains a section.


---

## Embedded resource: references/transcription-runtime.md

# Obtain the transcript inside the available environment

The consultant supplies permitted audio; the assistant should handle transcription mechanics when the session allows it. The photos remain on the work computer throughout. Audio language and final report language are separate choices: someone may speak Swiss German and receive a French report in their established style.

## Capability and execution

Use an existing audio transcription tool when it can return full timestamped output; retain that output and import it through the maintained helper below. Otherwise inspect the actual code/shell runtime, Python, ffmpeg, package/model availability, permitted network access, disk, memory and execution limits. ChatGPT Work can expose code/shell execution, with separate network controls; availability is configuration-dependent. Do not assume an unrestricted workstation, GPU or installed speech model. [Work execution and network controls](https://learn.chatgpt.com/docs/enterprise/chatgpt-work-cloud-security)

Resolve `SCRIPTS` to `skill/source/scripts/` in the fetched repository or `scripts/` beside the extracted SKILL.md. Do not rebuild these helpers from scratch. First run:

```sh
python3 SCRIPTS/transcribe_audio.py --check
```

If the user has asked to process audio and task-environment installation is permitted, prepare an isolated environment, install a multilingual speech engine and download its model weights. Avoid system-wide installation or requesting administrator access for an optional route. Do not make the user run commands that the session can run itself. If the actual runtime blocks a dependency/download, report that specific limitation and choose an available alternative. Do not endlessly retry or call a separately billed API without authorization.

Open-source Whisper is one executable option. It needs Python dependencies, ffmpeg and downloaded model weights; larger models require more resources. Installing it does not require an OpenAI API key. Use a multilingual model rather than a model ending in `.en`. Adapt this illustrative recipe to the actual environment and capacity; it is not an instruction to install software just because the skill was attached. [Official Whisper setup](https://github.com/openai/whisper)

```sh
python3 -m venv /work/transcription-runtime
/work/transcription-runtime/bin/python -m pip install openai-whisper
/work/transcription-runtime/bin/python SCRIPTS/transcribe_audio.py /inputs/visit.mp3 /work/transcription --model turbo --language German
```

This is a Unix example; on Windows the environment executables are under `Scripts`. Choose an available Python version compatible with the current engine dependencies. Check ffmpeg/ffprobe separately and install them into the permitted task environment if needed. For French speech use `--language French`. For mixed speech use `--language auto` (the default); inspect language changes because engine auto-detection is not proof that every switch was recognised. One multilingual model covers these languages; separate French and German model downloads are not required. The command downloads weights if not cached. `turbo` is a starting choice, not a required resource size; use `--model` and `--device` for the available runtime. Record that choice.

The helper processes short input whole and splits long input into 20-minute audio chunks with 5-second overlap by default. Adjust `--minutes` and `--overlap` to actual limits. It retains original recording offsets, raw recognition JSON and a saved job after every chunk. An interruption marks the chunk failed; rerun the **same command and output folder** to continue only unfinished chunks. Changing the source/model/language requires a different folder. Completed recognition is hash checked and the original audio is preserved. Generated chunks use relative paths, so the job folder can be moved for resumption with the same recording. Keep an available copy of the original recording too.

Test a short representative excerpt when selecting an unfamiliar dialect/model/runtime; the assistant can extract it itself. Do not attach both the trial and the full recording as separate visit evidence. A successful runtime trial proves execution, not transcription accuracy.

For an existing engine output in Whisper-style `segments` JSON:

```sh
python3 SCRIPTS/transcribe_audio.py /inputs/visit.mp3 /work/transcription --from-json /inputs/recognition.json
```

Each segment must contain `start`, `end` in seconds relative to that audio file and its full `text`. This route needs ffprobe for duration, but no Whisper installation/model download. A summary or a fabricated timestamp list is not acceptable. If the native tool uses another documented timestamped shape, adapt only its field names/units while retaining the original output and timings; do not replace the visit processor. If only plain text is supplied, preserve it and report that audio-range verification is unavailable; obtain timestamped output or use an explicitly limited text-drafting route rather than invent timing/hash evidence.

The resulting `transcript.json` has format `autobericht-transcript/1`: `source` contains `file`, the audio `sha256` and `durationSeconds`; `chunks` contain unique `id`, original `start`/`end` and `status`; `segments` contain unique `id`, `chunkId`, original `start`/`end` and `text`. Optional recognition hints and timing-clipping flags remain available for review. Empty recognition is retained as an explicit review task when ingested, not certified silence. Attach this file using [structured-visit.md](structured-visit.md); leave raw engine outputs intact. Do not silently fix critical uncertain words in the raw transcript: record the resolved interpretation/correction in evidence or flag it for clarification.

## German, French and Swiss German

German and French are listed Whisper languages. Swiss German is not a separate language option in that list; `German` is a starting hint, not a guarantee of dialect accuracy. Our wrapper accepts `--language "Swiss German"`, `gsw` or `de-CH` as aliases and maps them explicitly to Whisper's `de`; it does not claim a separate dialect model. [Whisper language definitions](https://github.com/openai/whisper/blob/main/whisper/tokenizer.py)

For Swiss German, aim to preserve meaning in a Standard German transcript before drafting in the requested report language. Do not require phonetic dialect spelling. Check a representative passage for negations, partial implementation, specialist SST terms, photo numbers and corrections. If recognition is poor, try an available stronger or dialect-suitable engine, or ask only about the uncertain passages; do not disguise guessed speech as a clean transcript. For a first dialect trial, report quality as untested until there is actual audio evidence. Chunking addresses size and runtime, not dialect recognition accuracy.

Preserve language changes, speaker attribution, reading-aloud versus assessment, and original timing. Transcription is not report drafting. The final French/German wording comes from the author's library and profile after the content has been understood. For Whisper, `--task translate` means translation into English and is inappropriate as a shortcut to a French report. [Whisper usage](https://github.com/openai/whisper)

If audio itself must also remain on the work computer, use an authorized local transcription process and provide only the permitted transcript to Work. A local file path opened by a cloud-connected assistant is not evidence that its contents remain offline. No photo access is needed for any of these transcription routes.


---

## Embedded resource: scripts/audio_chunks.py

````python
#!/usr/bin/env python3
"""Split only when needed; keep original-time offsets. Requires ffmpeg/ffprobe."""
import argparse,hashlib,json,math,shutil,subprocess,sys
from pathlib import Path

def main():
 p=argparse.ArgumentParser(description=__doc__);p.add_argument('source');p.add_argument('output_dir');p.add_argument('--minutes',type=float,default=20);p.add_argument('--overlap',type=float,default=5);args=p.parse_args()
 if not shutil.which('ffmpeg') or not shutil.which('ffprobe'):raise ValueError('ffmpeg and ffprobe must be available')
 size=args.minutes*60
 if not math.isfinite(size) or not math.isfinite(args.overlap) or size<=0 or not 0<=args.overlap<size:raise ValueError('Require positive chunk length and 0 <= overlap < chunk length')
 src=Path(args.source).resolve();out=Path(args.output_dir)
 probe=subprocess.run(['ffprobe','-v','error','-show_entries','format=duration','-of','json',str(src)],capture_output=True,text=True,check=True)
 duration=float(json.loads(probe.stdout)['format']['duration'])
 if not math.isfinite(duration) or duration<=0:raise ValueError('Unknown/nonpositive duration')
 out.mkdir(parents=True,exist_ok=False)
 digest=hashlib.sha256()
 with src.open('rb') as f:
  for block in iter(lambda:f.read(1024*1024),b''):digest.update(block)
 manifest={'sourceFile':src.name,'sourceSha256':digest.hexdigest(),'sourceDurationSeconds':duration,'overlapSeconds':args.overlap,'complete':False,'chunks':[],'note':'Chunk transcript timestamps + sourceStartSeconds = original recording time. Deduplicate overlap; this script does not transcribe.'}
 mp=out/'audio_manifest.json'
 def save():mp.write_text(json.dumps(manifest,ensure_ascii=False,indent=2)+'\n')
 save();start=0.0;index=1
 while start<duration:
  end=min(start+size,duration);name=f'chunk_{index:04d}.mp3';target=out/name
  subprocess.run(['ffmpeg','-nostdin','-v','error','-n','-ss',str(start),'-i',str(src),'-t',str(end-start),'-map','0:a:0','-vn','-ac','1','-ar','16000','-c:a','libmp3lame','-b:a','64k','-map_metadata','-1',str(target)],check=True)
  if not target.stat().st_size:raise ValueError('Empty audio chunk')
  manifest['chunks'].append({'file':name,'sourceStartSeconds':round(start,6),'sourceEndSeconds':round(end,6),'bytes':target.stat().st_size,'transcriptionStatus':'not_started'});save()
  if end>=duration:break
  start=end-args.overlap;index+=1
 manifest['complete']=True;save();print(json.dumps({'manifest':str(mp),'chunks':len(manifest['chunks']),'sourceUnchanged':True}))
if __name__=='__main__':
 try:main()
 except (ValueError,OSError,KeyError,subprocess.CalledProcessError) as e:print('ERROR: '+str(e),file=sys.stderr);sys.exit(1)
````


---

## Embedded resource: scripts/build_distribution.py

````python
#!/usr/bin/env python3
"""Package this skill only; never include adjacent user libraries or projects."""
import argparse
import hashlib
import json
from pathlib import Path
import re
import zipfile


REPO_ROOT = Path(__file__).resolve().parents[3]
DISTRIBUTION = REPO_ROOT / 'skill'


def build(output):
    root = Path(__file__).resolve().parents[1]
    output = output.resolve()
    if output == root or root in output.parents:
        raise ValueError('Choose an output directory outside the skill source')
    files = sorted(p for p in root.rglob('*') if p.is_file()
                   and '__pycache__' not in p.parts and p.suffix != '.pyc')
    for p in files:
        if p.suffix == '.md':
            for target in re.findall(r'\]\(([^)]+)\)', p.read_text(encoding='utf-8')):
                if '://' not in target and not target.startswith('#'):
                    if not (p.parent / target.split('#')[0]).exists():
                        raise ValueError(f'Missing resource: {p.name}: {target}')
    output.mkdir(parents=True, exist_ok=True)
    parts = ['# AutoBericht — complete portable workflow\n\n'
             'Follow this workflow when the user asks. All skill resources are '
             'embedded below under their original relative filenames. Read '
             'SKILL.md first, then the relevant resources. Relative resource '
             'links refer to the corresponding embedded sections. Materialise '
             'helper code at the named paths only when execution is needed and '
             'available. The user supplies permitted project inputs separately. '
             'Site photos stay on the work computer.\n']
    ordered = [root / 'SKILL.md'] + [p for p in files if p != root / 'SKILL.md']
    for p in ordered:
        parts.append('\n\n---\n\n## Embedded resource: '
                     + p.relative_to(root).as_posix() + '\n\n')
        text = p.read_text(encoding='utf-8')
        if p.suffix == '.md':
            parts.append(text)
        else:
            lang = {'.py': 'python', '.cjs': 'javascript', '.yaml': 'yaml'}.get(p.suffix, 'text')
            parts.append('````' + lang + '\n' + text.rstrip() + '\n````\n')
    portable = output / 'AutoBericht_portable.md'
    portable.write_text(''.join(parts), encoding='utf-8', newline='\n')
    archive = output / 'autobericht-skill.zip'
    with zipfile.ZipFile(archive, 'w', zipfile.ZIP_DEFLATED) as z:
        for p in files:
            # Fixed metadata makes identical source produce identical ZIP bytes.
            info = zipfile.ZipInfo('autobericht/' + p.relative_to(root).as_posix(),
                                   date_time=(1980, 1, 1, 0, 0, 0))
            info.create_system = 3
            info.external_attr = 0o100644 << 16
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, p.read_bytes())
    with zipfile.ZipFile(archive) as z:
        if z.testzip() is not None:
            raise ValueError('Archive integrity check failed')
        for p in files:
            if z.read('autobericht/' + p.relative_to(root).as_posix()) != p.read_bytes():
                raise ValueError('Archive content mismatch')
    manifest = {p.name: {'bytes': p.stat().st_size,
                        'sha256': hashlib.sha256(p.read_bytes()).hexdigest()}
                for p in [portable, archive]}
    manifest_path = (REPO_ROOT / 'program/build/skill-manifest.json'
                     if output == DISTRIBUTION else output / 'package_manifest.json')
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(json.dumps(manifest, indent=2) + '\n', encoding='utf-8', newline='\n')
    print(json.dumps({'sourceFiles': len(files), 'artifacts': manifest}, indent=2))


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--output', type=Path, default=DISTRIBUTION,
                        help='Output directory (default: repo skill/)')
    build(parser.parse_args().output)
````


---

## Embedded resource: scripts/extract_docx.py

````python
#!/usr/bin/env python3
"""Extract DOCX paragraph/table boundaries and links; no OCR or anonymisation."""
import argparse,json,sys,zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
def extract(source):
 with zipfile.ZipFile(source) as z:
  if sum(x.file_size for x in z.infolist())>200*1024*1024:raise ValueError('DOCX exceeds extraction size allowance')
  rels={}
  if 'word/_rels/document.xml.rels' in z.namelist():
   for x in ET.fromstring(z.read('word/_rels/document.xml.rels')):rels[x.get('Id')]=x.get('Target')
  root=ET.fromstring(z.read('word/document.xml'));body=root.find(W+'body');blocks=[]
  def paragraph(el,where):
   t=''.join(n.text or '' if n.tag==W+'t' else '\t' if n.tag==W+'tab' else '\n' if n.tag in (W+'br',W+'cr') else '' for n in el.iter())
   links=[{'text':''.join(x.itertext()),'target':rels.get(x.get(R+'id')),'anchor':x.get(W+'anchor')} for x in el.iter(W+'hyperlink')]
   images=sum(1 for n in el.iter() if n.tag in (W+'drawing',W+'pict'))
   blocks.append({'location':where,'text':t,'links':links,'imageContainers':images})
  def walk(parent,where):
   for i,x in enumerate(parent,1):
    loc=where+'/'+str(i)
    if x.tag==W+'p':paragraph(x,loc)
    elif x.tag==W+'tbl':
     for ri,row in enumerate(x.findall(W+'tr'),1):
      for ci,cell in enumerate(row.findall(W+'tc'),1):walk(cell,loc+f'/table-row-{ri}/cell-{ci}')
    elif x.tag in (W+'sdt',W+'sdtContent'):walk(x,loc)
  if body is None:raise ValueError('Missing document body')
  walk(body,'body')
  return {'sourceFile':Path(source).name,'blocks':blocks,'limitations':['Main document body only; headers, footers, comments, tracked-deletion text and metadata require separate review.','Images are counted, not interpreted. Table cell relationships/layout may require visual inspection.','This output has not been anonymised.']}
def main():
 p=argparse.ArgumentParser(description=__doc__);p.add_argument('source');p.add_argument('output');a=p.parse_args();data=extract(a.source)
 with Path(a.output).open('x',encoding='utf-8') as f:json.dump(data,f,ensure_ascii=False,indent=2);f.write('\n')
 print(json.dumps({'blocks':len(data['blocks']),'output':a.output}))
if __name__=='__main__':
 try:main()
 except (ValueError,OSError,KeyError,zipfile.BadZipFile,ET.ParseError) as e:print('ERROR: '+str(e),file=sys.stderr);sys.exit(1)
````


---

## Embedded resource: scripts/library_tool.py

````python
#!/usr/bin/env python3
"""Append reviewed recommendation variants to an existing library copy."""
import argparse,copy,hashlib,json,re,sys
from pathlib import Path

def normal(text):return re.sub(r'\s+',' ',text).strip()
def merge(source,plan,sha):
 if plan.get('format')!='library-additions/1' or plan.get('sourceSha256')!=sha:raise ValueError('Wrong format or stale source hash')
 if set(plan)-{'format','sourceSha256','additions'}:raise ValueError('Unsupported plan field')
 if not isinstance(source.get('library'),dict):raise ValueError('Missing library')
 out=copy.deepcopy(source);applied=[];skipped=[]
 for item in plan.get('additions',[]):
  if set(item)!={'kind','key','text','reviewed','generalised'}:raise ValueError('Addition requires kind,key,text,reviewed,generalised')
  if item['reviewed'] is not True or item['generalised'] is not True:raise ValueError('Only reviewed, generalised text may be merged')
  if item['kind'] not in ('entry','observation'):raise ValueError('Unknown target kind')
  group='entries' if item['kind']=='entry' else 'observations';field='id' if group=='entries' else 'value'
  found=[x for x in out['library'].get(group,[]) if str(x.get(field))==str(item['key'])]
  if len(found)!=1:raise ValueError('Target must already exist uniquely')
  text=item['text']
  if not isinstance(text,str) or not text.strip():raise ValueError('Non-empty recommendation text required')
  current=found[0].get('recommendation','')
  if not isinstance(current,str):raise ValueError('Expected recommendation string')
  blocks=re.split(r'\n\s*---\s*\n',current)
  if normal(text) in {normal(x) for x in blocks}:
   skipped.append(item['key']);continue
  found[0]['recommendation']=(current.rstrip()+'\n\n---\n\n' if current.strip() else '')+text.strip()
  applied.append(item['key'])
 # Prove all data other than the targeted recommendation strings stayed intact.
 stripped=copy.deepcopy(out)
 for group in ('entries','observations'):
  for old,new in zip(source['library'].get(group,[]),stripped['library'].get(group,[])):
   if 'recommendation' in old:new['recommendation']=old['recommendation']
   else:new.pop('recommendation',None)
 if stripped!=source:raise ValueError('Non-recommendation library data changed')
 return out,{'valid':True,'applied':applied,'exactDuplicatesSkipped':skipped,'genericFindingsPreserved':True,'semanticReviewPerformedByScript':False}
def main():
 p=argparse.ArgumentParser(description=__doc__);p.add_argument('source');p.add_argument('plan');p.add_argument('output');args=p.parse_args()
 raw=Path(args.source).read_bytes();source=json.loads(raw.decode('utf-8-sig'));plan=json.loads(Path(args.plan).read_text(encoding='utf-8-sig'))
 out,report=merge(source,plan,hashlib.sha256(raw).hexdigest())
 with Path(args.output).open('x',encoding='utf-8') as f:json.dump(out,f,ensure_ascii=False,indent=2);f.write('\n')
 print(json.dumps(report,ensure_ascii=False,indent=2))
if __name__=='__main__':
 try:main()
 except (ValueError,OSError,TypeError,KeyError) as e:print('ERROR: '+str(e),file=sys.stderr);sys.exit(1)
````


---

## Embedded resource: scripts/report_preview.py

````python
#!/usr/bin/env python3
"""Render included draft rows/chapter text; keep diagnostics outside the preview.

No prose generation, style score, photo rendering, or app-export equivalence claim.
"""
import argparse
import json
import re
import sys
from pathlib import Path
import sidecar_tool as sc

LABELS = {
    'fr': ('Rapport', 'Constat', 'Recommandation'),
    'de': ('Bericht', 'Feststellung', 'Empfehlung'),
    'it': ('Rapporto', 'Constatazione', 'Raccomandazione'),
    'en': ('Report', 'Finding', 'Recommendation'),
}
# Review candidates, not a universal list of forbidden words. Never rewrite text
# automatically: explicit third-person reporting or a literal quotation can be valid.
PATTERNS = {
    'working_annotation': r'rep[eè]re\s+de\s+revue|source\s+de\s+la\s+dict[eé]e|review\s+(?:note|marker)|Pr[uü]fvermerk|nota\s+di\s+revisione',
    'processing_narration': r'selon\s+la\s+dict[eé]e|[eé]changes\s+dict[eé]s|according\s+to\s+the\s+transcript|laut\s+(?:dem\s+)?Transkript|secondo\s+la\s+trascrizione',
    'outside_narrator': r'le\s+consultant\s+(?:recommande|d[eé]crit|rel[eè]ve)|the\s+consultant\s+(?:recommends|describes)|der\s+Berater\s+empfiehlt|il\s+consulente\s+raccomanda',
}


def review_candidates(text, chapter_id, row_id, field):
    return [dict(chapterId=chapter_id, rowId=row_id, field=field,
                 kind=kind, excerpt=match.group(0))
            for kind, pattern in PATTERNS.items()
            for match in re.finditer(pattern, text, re.IGNORECASE)]


def heading(value, locale):
    if isinstance(value, dict):
        value = value.get(locale) or value.get(locale.split('-')[0]) or next(iter(value.values()), '')
    return ' '.join(str(value or '').split())


def ordered_rows(chapter):
    rows = chapter['rows']
    if str(chapter['id']) not in ('0', '4.8'):
        return rows
    by_id = {str(r.get('id')): r for r in rows if r.get('kind') != 'section'}
    result = []
    seen = set()
    for rid in chapter.get('meta', {}).get('order', []):
        rid = str(rid)
        if rid in by_id and rid not in seen:
            result.append(by_id[rid])
            seen.add(rid)
    result.extend(r for r in rows if str(r.get('id')) not in seen)
    return result


def render(doc):
    project = sc.project(doc)
    sc.row_map(doc)  # Reject ambiguous identities before writing a preview.
    locale = str(project.get('meta', {}).get('locale', ''))
    language = locale.split('-')[0].lower()
    if language not in LABELS:
        raise ValueError('Unsupported/missing report locale; render with the author\'s headings explicitly')
    title, finding_label, recommendation_label = LABELS[language]
    parts = ['# ' + title, '']
    report = {'rowsRendered': [], 'chapterTextRendered': [], 'reviewCandidates': [], 'chapterTextNotRendered': [],
              'validationLevel': 'Draft text preview and review candidates only; semantic/style review required',
              'photosRendered': False, 'appExportTested': False}
    for chapter in project['chapters']:
        cid = str(chapter['id'])
        content = []
        for field in ('frontMatterText', 'positivesText'):
            text = chapter.get('meta', {}).get(field, '')
            if text:
                included = (cid == '0' if field == 'frontMatterText'
                            else chapter.get('meta', {}).get('positivesInclude') is True)
                if included:
                    if not isinstance(text, str):
                        raise ValueError('Chapter text must be a string')
                    content.extend([text, ''])
                    report['chapterTextRendered'].append({'chapterId': cid, 'field': field})
                else:
                    report['chapterTextNotRendered'].append({'chapterId': cid, 'field': field})
                report['reviewCandidates'].extend(review_candidates(str(text), cid, None, field))
        for row in ordered_rows(chapter):
            if row.get('kind') == 'section':
                continue
            sc.check_ws(row)
            ws = row.get('workstate', {})
            if ws.get('includeFinding') is not True:
                continue
            rid = str(row['id'])
            # Do not silently replace absent case text with a generic library finding.
            if not isinstance(ws.get('findingText'), str):
                raise ValueError(f'Missing case findingText: {cid}/{rid}')
            finding = ws['findingText']
            recommendation = ''
            if ws.get('includeRecommendation', True):
                if not isinstance(ws.get('recommendationText'), str):
                    raise ValueError(f'Missing case recommendationText: {cid}/{rid}')
                recommendation = ws['recommendationText']
            if not finding.strip() and not recommendation.strip():
                raise ValueError(f'Included row has no report text: {cid}/{rid}')
            label = heading(row.get('titleOverride') or row.get('sectionLabel') or row.get('tag'), locale)
            content.extend(['### ' + rid + (' — ' + label if label else ''), ''])
            for field, label, text in [('findingText', finding_label, finding),
                                       ('recommendationText', recommendation_label, recommendation)]:
                if text.strip():
                    content.extend(['**' + label + '**', '', text, ''])
                    report['reviewCandidates'].extend(review_candidates(text, cid, rid, field))
            report['rowsRendered'].append({'chapterId': cid, 'rowId': rid})
        if content:
            label = heading(chapter.get('title'), locale)
            parts.extend(['## ' + cid + (' — ' + label if label else ''), ''] + content)
    return '\n'.join(parts), report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('sidecar')
    parser.add_argument('preview')
    args = parser.parse_args()
    doc, _ = sc.read(args.sidecar)
    text, report = render(doc)
    # Copy-only: never overwrite the Sidecar, an earlier preview or another file.
    with Path(args.preview).open('x', encoding='utf-8', newline='\n') as output:
        output.write(text)
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    try:
        main()
    except (ValueError, OSError, TypeError, KeyError) as error:
        print('ERROR: ' + str(error), file=sys.stderr)
        sys.exit(1)
````


---

## Embedded resource: scripts/sidecar_tool.py

````python
#!/usr/bin/env python3
"""Narrow copy-only editor for the nested AutoBericht sidecar; no AI or network."""
import argparse,copy,hashlib,json,sys
from pathlib import Path

WS_FIELDS={'findingText','recommendationText','selectedLevel','includeFinding','includeRecommendation','done','priority'}
DERIVED={'scoreTouched','autoScoreLevel','findingLibraryAction','libraryAction'}
GROUPS=('report','observations','training')
CHAPTER_FIELDS={'positivesText','positivesInclude','positivesDone','frontMatterText'}
CHAPTER_DERIVED={'positivesLibraryAction','frontMatterLibraryAction'}

def fail(message):raise ValueError(message)
def unique_pairs(pairs):
 d={}
 for k,v in pairs:
  if k in d:fail('Duplicate JSON key: '+k)
  d[k]=v
 return d
def read(path):
 data=Path(path).read_bytes()
 return json.loads(data.decode('utf-8-sig'),object_pairs_hook=unique_pairs),hashlib.sha256(data).hexdigest()
def write_new(path,doc):
 p=Path(path)
 with p.open('x',encoding='utf-8') as f:json.dump(doc,f,ensure_ascii=False,indent=2);f.write('\n')
def project(doc):
 p=doc.get('report',{}).get('project')
 if not isinstance(p,dict) or not isinstance(p.get('chapters'),list):fail('Expected report.project.chapters; legacy/unknown schema needs adaptation')
 return p
def row_map(doc):
 out={};chapters=set()
 for c in project(doc)['chapters']:
  cid=str(c.get('id',''))
  if not cid or cid in chapters:fail('Missing or duplicate chapter ID')
  chapters.add(cid)
  if not isinstance(c.get('rows'),list):fail('Chapter rows must be a list')
  for r in c['rows']:
   if r.get('kind')=='section':continue
   rid=str(r.get('id',''));key=(cid,rid)
   if not rid or key in out:fail('Missing or duplicate row ID within chapter')
   out[key]=r
 return out
def options(doc,group):
 opts=doc.get('photos',{}).get('photoTagOptions',{}).get(group,[])
 return {str(x.get('value','')) if isinstance(x,dict) else str(x) for x in opts}
def chapter_map(doc):
 row_map(doc)
 return {str(c['id']):c for c in project(doc)['chapters']}
def check_chapter(chapter):
 meta=chapter.get('meta',{})
 if not isinstance(meta,dict):fail('Chapter meta must be an object')
 for key in ('positivesText','frontMatterText'):
  if key in meta and not isinstance(meta[key],str):fail(key+' must be text')
 for key in ('positivesInclude','positivesDone'):
  if key in meta and type(meta[key]) is not bool:fail(key+' must be boolean')
def check_ws(row):
 ws=row.get('workstate',{})
 if not isinstance(ws,dict):fail('workstate must be an object')
 for key in ['includeFinding','includeRecommendation','done','scoreTouched']:
  if key in ws and type(ws[key]) is not bool:fail(key+' must be boolean')
 if 'selectedLevel' in ws and (type(ws['selectedLevel']) is not int or ws['selectedLevel'] not in range(1,5)):fail('selectedLevel must be an integer 1..4')
 if 'priority' in ws and (type(ws['priority']) is not int or ws['priority'] not in range(5)):fail('priority must be an integer 0..4')
 for key in ['findingText','recommendationText']:
  if key in ws and not isinstance(ws[key],str):fail(key+' must be a string')
def validate(before,after):
 oldrows=row_map(before);newrows=row_map(after)
 if oldrows.keys()!=newrows.keys():fail('Row identities changed')
 stripped=copy.deepcopy(after);strippedrows=row_map(stripped);changed=[]
 for key,new in newrows.items():
  old=oldrows[key];check_ws(new)
  if new==old:continue
  if old.get('kind')=='section':fail('Section rows cannot be edited')
  ow=old.get('workstate',{});nw=new.get('workstate',{})
  deltas={k for k in set(ow)|set(nw) if ow.get(k)!=nw.get(k) or (k in ow)!=(k in nw)}
  if deltas-(WS_FIELDS|DERIVED):fail('Unsupported workstate change: '+str(deltas))
  for k in ('findingLibraryAction','libraryAction'):
   if k in deltas and nw.get(k)!='off':fail('Draft editor cannot queue library actions')
  if 'selectedLevel' in deltas:
   if old.get('type') in ('field_observation','summary'):fail('No score for observation/summary')
   if nw.get('scoreTouched') is not True:fail('Changed assessment requires scoreTouched=true')
  copyrow=strippedrows[key]
  if 'workstate' in old:copyrow['workstate']=copy.deepcopy(ow)
  else:copyrow.pop('workstate',None)
  if copyrow!=old:fail('Row data outside workstate changed')
  changed.append({'chapterId':key[0],'rowId':key[1],'fields':sorted(deltas)})
 chapter_changes=[]
 oldchapters=chapter_map(before);newchapters=chapter_map(after);strippedchapters=chapter_map(stripped)
 for cid,chapter in newchapters.items():
  old=oldchapters[cid];om=old.get('meta',{});nm=chapter.get('meta',{})
  if om==nm:continue
  check_chapter(chapter)
  deltas={k for k in set(om)|set(nm) if om.get(k)!=nm.get(k) or (k in om)!=(k in nm)}
  if deltas-(CHAPTER_FIELDS|CHAPTER_DERIVED):fail('Unsupported chapter metadata change')
  if 'frontMatterText' in deltas and cid!='0':fail('Front matter belongs to chapter 0')
  for key in CHAPTER_DERIVED & deltas:
   if nm[key]!='off':fail('Draft editor cannot queue chapter library actions')
  if 'meta' in old:strippedchapters[cid]['meta']=copy.deepcopy(om)
  else:strippedchapters[cid].pop('meta',None)
  chapter_changes.append({'chapterId':cid,'fields':sorted(deltas)})
 oldphotos=before.get('photos',{}).get('photos',{})
 newphotos=after.get('photos',{}).get('photos',{})
 photo_changes=[]
 for path,photo in newphotos.items():
  old=oldphotos.get(path)
  if photo==old:continue
  if not isinstance(photo,dict):fail('Photo entry must be an object')
  for k in set(photo)|(set(old) if old else set()):
   if k not in ('tags','notes') and (old is None or photo.get(k)!=old.get(k)):fail('Unsupported photo field change')
  if old is None and set(photo)-{'tags','notes'}:fail('New photo entries may contain only tags and notes')
  if 'notes' in photo and not isinstance(photo['notes'],str):fail('Photo notes must be text')
  tags=photo.get('tags',{});oldtags=(old or {}).get('tags',{})
  if set(tags)-set(GROUPS):fail('Unknown photo tag group')
  for group in GROUPS:
   vals=tags.get(group,[])
   if not isinstance(vals,list) or any(not isinstance(v,str) for v in vals):fail('Photo tags must be string lists')
   if len(vals)!=len(set(vals)):fail('Duplicate photo tags')
   if set(vals)-set(oldtags.get(group,[]))-options(before,group):fail('Unknown new tag value in '+group)
  photo_changes.append(path)
 if set(oldphotos)-set(newphotos):fail('Photo records removed')
 if photo_changes:
  if 'photos' not in before:fail('Photo branch absent; initialize through app first')
  stripped['photos']['photos']=copy.deepcopy(oldphotos)
 if stripped!=before:fail('Unrelated sidecar data changed')
 return {'valid':True,'rowChanges':changed,'chapterChanges':chapter_changes,'photoChanges':photo_changes,'validationLevel':'JSON contract and preservation; not app/UI import'}
def apply(doc,plan,sha):
 if plan.get('format')!='autobericht-editor-patch/1':fail('Unknown patch format')
 if plan.get('sourceSha256')!=sha:fail('Source hash mismatch; regenerate against the latest sidecar')
 if set(plan)-{'format','sourceSha256','rows','photos','chapters'}:fail('Unsupported patch keys')
 out=copy.deepcopy(doc);rows=row_map(out);seen=set();explicit={}
 for edit in plan.get('rows',[]):
  if set(edit)!={'chapterId','rowId','changes'}:fail('Row edit keys must be chapterId,rowId,changes')
  key=(str(edit['chapterId']),str(edit['rowId']))
  if key in seen or key not in rows:fail('Duplicate or unknown row target '+str(key))
  seen.add(key);row=rows[key]
  if row.get('kind')=='section':fail('Cannot edit section row')
  changes=edit['changes']
  if not isinstance(changes,dict) or set(changes)-WS_FIELDS:fail('Unsupported row edit field')
  changes=copy.deepcopy(changes);explicit[key]=set(changes)
  if any(isinstance(changes.get(k),str) and changes[k].strip() for k in ('findingText','recommendationText')):
   changes.setdefault('includeFinding',True)
   changes.setdefault('includeRecommendation',True)
  ws=row.setdefault('workstate',{});material=any(ws.get(k)!=v for k,v in changes.items() if k!='done')
  if 'selectedLevel' in changes:
   if row.get('type') in ('field_observation','summary'):fail('No score for observation/summary')
   ws['scoreTouched']=True;ws['autoScoreLevel']=changes['selectedLevel']
  if 'findingText' in changes:ws['findingLibraryAction']='off'
  if 'recommendationText' in changes:ws['libraryAction']='off'
  ws.update(changes)
  if material and 'done' not in changes:ws['done']=False
  check_ws(row)
 seenchapters=set();chapters=chapter_map(out)
 for edit in plan.get('chapters',[]):
  if set(edit)!={'chapterId','changes'}:fail('Chapter edit keys must be chapterId,changes')
  cid=str(edit['chapterId']);changes=copy.deepcopy(edit['changes'])
  if cid not in chapters or cid in seenchapters:fail('Duplicate or unknown chapter')
  seenchapters.add(cid)
  if not isinstance(changes,dict) or set(changes)-CHAPTER_FIELDS:fail('Unsupported chapter field')
  if 'frontMatterText' in changes and cid!='0':fail('Front matter belongs to chapter 0')
  meta=chapters[cid].setdefault('meta',{})
  if 'positivesText' in changes:
   if isinstance(changes['positivesText'],str) and changes['positivesText'].strip():changes.setdefault('positivesInclude',True)
   changes['positivesLibraryAction']='off'
  if any(key in changes and meta.get(key)!=changes[key] for key in ('positivesText','positivesInclude')):changes.setdefault('positivesDone',False)
  if 'frontMatterText' in changes:changes['frontMatterLibraryAction']='off'
  meta.update(changes);check_chapter(chapters[cid])
 seenphotos=set()
 for edit in plan.get('photos',[]):
  allowed={'path','notes'}|{g+s for g in GROUPS for s in ('Add','Remove')}
  if set(edit)-allowed:fail('Unsupported photo edit key')
  path=edit.get('path')
  if not isinstance(path,str) or not path or path in seenphotos:fail('Missing or duplicate photo path')
  if path.startswith(('/', '\\')) or '..' in path.replace('\\','/').split('/'):fail('Photo path must be project-relative')
  seenphotos.add(path)
  if 'photos' not in out:fail('Initialize photo branch through app first')
  ph=out['photos'].setdefault('photos',{}).setdefault(path,{'notes':'','tags':{g:[] for g in GROUPS}})
  tags=ph.setdefault('tags',{})
  for g in GROUPS:
   if g+'Add' not in edit and g+'Remove' not in edit:continue
   adds=edit.get(g+'Add',[]);removes=edit.get(g+'Remove',[])
   if not isinstance(adds,list) or not isinstance(removes,list) or any(not isinstance(x,str) for x in adds+removes):fail('Tag changes must be string lists')
   if set(adds)&set(removes):fail('Same tag added and removed')
   if set(adds)-options(doc,g):fail('Unknown tag value in '+g)
   values=[x for x in tags.get(g,[]) if x not in removes]
   new_adds=set(adds)-set(tags.get(g,[]))
   tags[g]=list(dict.fromkeys(values+adds))
   if g=='observations':
    for tag in new_adds:
     aliases={tag}
     for option in out.get('photos',{}).get('photoTagOptions',{}).get('observations',[]):
      if isinstance(option,dict) and option.get('value')==tag:aliases.add(option.get('label',tag))
     matches=[(key,row) for key,row in rows.items() if row.get('type')=='field_observation' and (row.get('tag') in aliases or row.get('titleOverride') in aliases)]
     if len(matches)!=1:fail('Observation tag needs one existing report row; initialise/synchronise categories in the app first: '+tag)
     key,row=matches[0];ws=row.setdefault('workstate',{})
     for field,value in [('includeFinding',True),('includeRecommendation',True),('done',False)]:
      if field not in explicit.get(key,set()):ws[field]=value
  if 'notes' in edit:ph['notes']=edit['notes']
 validate(doc,out)
 return out

def main():
 parser=argparse.ArgumentParser(description=__doc__);sub=parser.add_subparsers(dest='command',required=True)
 p=sub.add_parser('inspect');p.add_argument('source')
 p=sub.add_parser('apply');p.add_argument('source');p.add_argument('plan');p.add_argument('output')
 p=sub.add_parser('validate');p.add_argument('source');p.add_argument('result')
 args=parser.parse_args();doc,sha=read(args.source)
 if args.command=='inspect':
  rows=row_map(doc)
  print(json.dumps({'sourceSha256':sha,'locale':project(doc).get('meta',{}).get('locale'),'rows':[{'chapterId':key[0],'rowId':key[1],**row} for key,row in rows.items()],'photoTagOptions':doc.get('photos',{}).get('photoTagOptions',{}),'photoPaths':list(doc.get('photos',{}).get('photos',{}))},ensure_ascii=False,indent=2))
 elif args.command=='apply':
  plan,_=read(args.plan);out=apply(doc,plan,sha);report=validate(doc,out);write_new(args.output,out);print(json.dumps(report,ensure_ascii=False,indent=2))
 else:
  result,_=read(args.result);print(json.dumps(validate(doc,result),ensure_ascii=False,indent=2))
if __name__=='__main__':
 try:main()
 except (ValueError,OSError,TypeError,KeyError) as e:print('ERROR: '+str(e),file=sys.stderr);sys.exit(1)
````


---

## Embedded resource: scripts/test_helpers.py

````python
#!/usr/bin/env python3
"""Synthetic behaviour checks for the portable helpers, without client data."""
import copy,hashlib,json,shutil,subprocess,sys,tempfile,unittest,zipfile
from pathlib import Path
import sidecar_tool as sc
import library_tool as lib
import extract_docx as dx

def fixture():
 return {'report':{'project':{'meta':{'locale':'fr-CH'},'chapters':[{'id':'1','rows':[{'id':'1.1','type':'standard','master':{'finding':'Generic','recommendation':'Base'},'customer':{'answer':1,'items':[{'id':'1.1','comment':'Customer statement','answer':1}]},'workstate':{'selectedLevel':4,'scoreTouched':False,'findingText':'Generic','recommendationText':'Base','done':True,'includeFinding':True,'libraryAction':'append'}}]},{'id':'4.8','rows':[{'id':'4.8.1','type':'field_observation','tag':'Rayonnages','master':{'finding':'Observation','recommendation':'Base observation'},'customer':{},'workstate':{'selectedLevel':1,'done':False}}]}]}},'photos':{'photoRoot':'photos','photoTagOptions':{'observations':[{'value':'Rayonnages','label':'Rayonnages'}],'report':['1.1'],'training':['Training']},'photos':{'photos/a.jpg':{'tags':{'report':['1.1'],'observations':[],'training':['Training']},'notes':'Keep me'}}},'spider':{'unrelated':[1,2]},'unknownFutureField':{'keep':True}}

class Helpers(unittest.TestCase):
 def test_drafted_text_and_observation_tags_include_without_marking_done(self):
  source=fixture();ws=source['report']['project']['chapters'][0]['rows'][0]['workstate'];ws.update(includeFinding=False,includeRecommendation=False)
  plan={'format':'autobericht-editor-patch/1','sourceSha256':'test','rows':[{'chapterId':'1','rowId':'1.1','changes':{'findingText':'According to the interviews, only part is implemented.'}}],'photos':[{'path':'photos/a.jpg','observationsAdd':['Rayonnages']}]}
  out=sc.apply(source,plan,'test')
  for row in sc.row_map(out).values():
   self.assertTrue(row['workstate']['includeFinding']);self.assertTrue(row['workstate']['includeRecommendation']);self.assertFalse(row['workstate']['done'])
  plan['rows'][0]['changes']['includeFinding']=False
  self.assertFalse(sc.row_map(sc.apply(source,plan,'test'))[('1','1.1')]['workstate']['includeFinding'])
  obs=sc.row_map(out)[('4.8','4.8.1')];obs['workstate']['includeFinding']=False;obs['workstate']['done']=True
  repeated=sc.apply(out,{**plan,'rows':[]},'test')
  self.assertFalse(sc.row_map(repeated)[('4.8','4.8.1')]['workstate']['includeFinding']);self.assertTrue(sc.row_map(repeated)[('4.8','4.8.1')]['workstate']['done'])
 def test_case_edit_preserves_source_and_review_gate(self):
  source=fixture();source['report']['project']['chapters'][0]['rows'].append({'kind':'section','title':'Section heading without row ID'});snapshot=copy.deepcopy(source)
  plan={'format':'autobericht-editor-patch/1','sourceSha256':'test','rows':[{'chapterId':'1','rowId':'1.1','changes':{'selectedLevel':2,'recommendationText':'A case-specific draft'}}],'photos':[{'path':'photos/a.jpg','observationsAdd':['Rayonnages']}]}
  out=sc.apply(source,plan,'test');self.assertEqual(source,snapshot)
  r=out['report']['project']['chapters'][0]['rows'][0]
  self.assertFalse(r['workstate']['done']);self.assertTrue(r['workstate']['scoreTouched']);self.assertEqual(r['workstate']['libraryAction'],'off')
  self.assertEqual(r['customer'],source['report']['project']['chapters'][0]['rows'][0]['customer'])
  self.assertEqual(r['master'],source['report']['project']['chapters'][0]['rows'][0]['master'])
  self.assertEqual(out['photos']['photos']['photos/a.jpg']['notes'],'Keep me');self.assertEqual(out['photos']['photos']['photos/a.jpg']['tags']['training'],['Training'])
  self.assertEqual(out['spider'],source['spider']);self.assertTrue(sc.validate(source,json.loads(json.dumps(out)))['valid'])
 def test_rejects_stale_unknown_invalid_and_unrelated_changes(self):
  source=fixture();base={'format':'autobericht-editor-patch/1','sourceSha256':'test','rows':[]}
  with self.assertRaises(ValueError):sc.apply(source,base,'different')
  for change in [{'selectedLevel':80},{'selectedLevel':True},{'priority':7},{'invented':1}]:
   p={**base,'rows':[{'chapterId':'1','rowId':'1.1','changes':change}]}
   with self.assertRaises(ValueError):sc.apply(source,p,'test')
  p={**base,'photos':[{'path':'photos/a.jpg','observationsAdd':['Unknown category']} ]}
  with self.assertRaises(ValueError):sc.apply(source,p,'test')
  p={**base,'rows':[{'chapterId':'4.8','rowId':'4.8.1','changes':{'selectedLevel':2}}]}
  with self.assertRaises(ValueError):sc.apply(source,p,'test')
  changed=copy.deepcopy(source);changed['report']['project']['chapters'][0]['rows'][0]['customer']['answer']=0
  with self.assertRaises(ValueError):sc.validate(source,changed)
  with self.assertRaises(ValueError):sc.row_map({'chapters':[]})
 def test_explicit_done_and_no_overwrite(self):
  source=fixture();plan={'format':'autobericht-editor-patch/1','sourceSha256':'test','rows':[{'chapterId':'1','rowId':'1.1','changes':{'findingText':'Reviewed new text','done':True}}]}
  out=sc.apply(source,plan,'test');self.assertTrue(out['report']['project']['chapters'][0]['rows'][0]['workstate']['done'])
  with tempfile.TemporaryDirectory() as temp:
   p=Path(temp)/'out.json';sc.write_new(p,out)
   with self.assertRaises(FileExistsError):sc.write_new(p,out)
 def test_library_addition_and_repeat(self):
  source={'schemaVersion':1,'structure':{'items':[]},'library':{'entries':[{'id':'1.1','finding':'Generic','recommendation':'First'}],'observations':[]},'tags':{'keep':True}}
  item={'kind':'entry','key':'1.1','text':'Second useful variant','reviewed':True,'generalised':True}
  plan={'format':'library-additions/1','sourceSha256':'test','additions':[item,item]}
  out,report=lib.merge(source,plan,'test');self.assertEqual(report['applied'],['1.1']);self.assertEqual(report['exactDuplicatesSkipped'],['1.1']);self.assertEqual(out['library']['entries'][0]['finding'],'Generic')
  self.assertEqual(source['library']['entries'][0]['recommendation'],'First')
  _,repeat=lib.merge(out,plan,'test');self.assertEqual(repeat['applied'],[])
  with self.assertRaises(ValueError):lib.merge(source,{**plan,'additions':[{**item,'reviewed':False}]},'test')
 def test_docx_table_and_hyperlink(self):
  xml='''<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:t>Introduction</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>Finding</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Recommendation </w:t></w:r><w:hyperlink r:id="rId1"><w:r><w:t>reference</w:t></w:r></w:hyperlink></w:p></w:tc></w:tr></w:tbl></w:body></w:document>'''
  with tempfile.TemporaryDirectory() as temp:
   p=Path(temp)/'synthetic.docx'
   with zipfile.ZipFile(p,'w') as z:
    z.writestr('word/document.xml',xml);z.writestr('word/_rels/document.xml.rels','<Relationships><Relationship Id="rId1" Target="https://example.org/reference"/></Relationships>')
   data=dx.extract(p);self.assertEqual([b['text'] for b in data['blocks']],['Introduction','Finding','Recommendation reference']);self.assertIn('/cell-2/',data['blocks'][2]['location']);self.assertEqual(data['blocks'][2]['links'][0]['target'],'https://example.org/reference')
 @unittest.skipUnless(shutil.which('ffmpeg') and shutil.which('ffprobe'),'ffmpeg/ffprobe unavailable')
 def test_audio_chunk_offsets_and_original(self):
  with tempfile.TemporaryDirectory() as temp:
   root=Path(temp);src=root/'synthetic.wav'
   subprocess.run(['ffmpeg','-v','error','-f','lavfi','-i','sine=frequency=400:duration=4','-c:a','pcm_s16le',str(src)],check=True)
   original=hashlib.sha256(src.read_bytes()).hexdigest()
   subprocess.run([sys.executable,str(Path(__file__).with_name('audio_chunks.py')),str(src),str(root/'chunks'),'--minutes','0.03','--overlap','0.2'],capture_output=True,text=True,check=True)
   m=json.loads((root/'chunks/audio_manifest.json').read_text());self.assertTrue(m['complete']);self.assertEqual(m['sourceSha256'],original);self.assertEqual(hashlib.sha256(src.read_bytes()).hexdigest(),original)
   self.assertEqual(m['chunks'][0]['sourceStartSeconds'],0);self.assertEqual(m['chunks'][-1]['sourceEndSeconds'],4)
   for a,b in zip(m['chunks'],m['chunks'][1:]):self.assertAlmostEqual(a['sourceEndSeconds']-b['sourceStartSeconds'],0.2)
if __name__=='__main__':unittest.main(verbosity=2)
````


---

## Embedded resource: scripts/test_report_preview.py

````python
"""Check draft-field fidelity, output separation, selection and copy-only behaviour."""
import copy
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import report_preview as preview
from test_helpers import fixture


class ReportPreview(unittest.TestCase):
    def test_unreviewed_included_text_is_preserved_without_private_context(self):
        source = fixture()
        row = source['report']['project']['chapters'][0]['rows'][0]
        row['workstate'].update(done=False, findingText='Selon nos discussions, les délais ne sont pas suivis.',
                               recommendationText='Nous recommandons de reprendre les actions ouvertes.\n\nPréserver ce détail utile.',
                               includeRecommendation=True)
        row['master']['finding'] = 'Le consultant recommande une formule à ne pas importer.'
        row['customer']['remark'] = 'Repère de revue : conserver dans les données sources.'
        source['photos']['photos']['photos/a.jpg']['notes'] = 'Unrelated photo note'
        snapshot = copy.deepcopy(source)
        text, report = preview.render(source)
        self.assertIn(row['workstate']['findingText'], text)
        self.assertIn(row['workstate']['recommendationText'], text)
        self.assertNotIn(row['master']['finding'], text)
        self.assertNotIn(row['customer']['remark'], text)
        self.assertNotIn('Unrelated photo note', text)
        self.assertEqual(report['reviewCandidates'], [])
        self.assertEqual(source, snapshot)
        self.assertFalse(row['workstate']['done'])

    def test_leakage_is_reported_separately_without_silent_rewriting(self):
        source = fixture()
        ws = source['report']['project']['chapters'][0]['rows'][0]['workstate']
        ws['findingText'] = 'Les échanges dictés montrent un écart.\n\nRepère de revue : 02:00.'
        ws['recommendationText'] = 'Le consultant recommande un contrôle.'
        text, report = preview.render(source)
        self.assertIn(ws['findingText'], text)
        self.assertIn(ws['recommendationText'], text)
        self.assertEqual({x['kind'] for x in report['reviewCandidates']},
                         {'processing_narration', 'working_annotation', 'outside_narrator'})
        self.assertNotIn('reviewCandidates', text)
        self.assertNotIn('validationLevel', text)

    def test_disabled_recommendation_and_excluded_rows_do_not_leak(self):
        source = fixture()
        ws = source['report']['project']['chapters'][0]['rows'][0]['workstate']
        ws.update(includeRecommendation=False, recommendationText='Repère de revue : hidden')
        hidden = source['report']['project']['chapters'][1]['rows'][0]
        hidden['workstate'].update(findingText='Do not include this observation', includeFinding=False)
        text, report = preview.render(source)
        self.assertNotIn('hidden', text)
        self.assertNotIn('Do not include this observation', text)
        self.assertEqual(len(report['rowsRendered']), 1)
        self.assertEqual(report['reviewCandidates'], [])

    def test_observation_order_and_unrendered_chapter_content_are_explicit(self):
        source = fixture()
        chapter = source['report']['project']['chapters'][1]
        first = chapter['rows'][0]
        first['workstate'].update(includeFinding=True, findingText='Premier constat.', includeRecommendation=False)
        second = copy.deepcopy(first)
        second['id'] = '4.8.2'
        second['workstate']['findingText'] = 'Second constat.'
        chapter['rows'].append(second)
        chapter['meta'] = {'order': ['4.8.2', '4.8.1'], 'positivesText': 'Texte de chapitre existant.'}
        text, report = preview.render(source)
        self.assertLess(text.index('Second constat.'), text.index('Premier constat.'))
        self.assertEqual(report['chapterTextNotRendered'], [{'chapterId': '4.8', 'field': 'positivesText'}])

    def test_missing_case_text_fails_instead_of_falling_back_to_seed(self):
        source = fixture()
        del source['report']['project']['chapters'][0]['rows'][0]['workstate']['findingText']
        with self.assertRaisesRegex(ValueError, 'Missing case findingText'):
            preview.render(source)

    def test_cli_writes_preview_and_separate_diagnostics_without_overwrite(self):
        with tempfile.TemporaryDirectory() as temp:
            source = Path(temp) / 'sidecar.json'
            target = Path(temp) / 'report.md'
            source.write_text(json.dumps(fixture()))
            before = source.read_bytes()
            cmd = [sys.executable, str(Path(preview.__file__)), str(source), str(target)]
            result = subprocess.run(cmd, capture_output=True, text=True, check=True)
            self.assertEqual(len(json.loads(result.stdout)['rowsRendered']), 1)
            self.assertNotIn('validationLevel', target.read_text())
            self.assertEqual(source.read_bytes(), before)
            existing = target.read_bytes()
            repeat = subprocess.run(cmd, capture_output=True, text=True)
            self.assertNotEqual(repeat.returncode, 0)
            self.assertEqual(target.read_bytes(), existing)


if __name__ == '__main__':
    unittest.main(verbosity=2)
````


---

## Embedded resource: scripts/test_visit_tool.py

````python
"""Synthetic visit accounting: many photos, all chapters, corrections and faults."""
import copy
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest

import sidecar_tool as sc
import visit_tool as vt
import transcribe_audio as ta
from test_helpers import fixture


def target_row(chapter, field):
    return dict(kind='row', chapterId=str(chapter), rowId=f'{chapter}.1', field=field)


def destination(did, target, expected=None):
    d = dict(id=did, target=target, status='apply')
    if expected is not None:
        d['expected'] = expected
    return d


def corpus(photo_count=250):
    source = fixture()
    base = copy.deepcopy(source['report']['project']['chapters'][0]['rows'][0])
    for cid in ['0'] + [str(i) for i in range(2, 15)]:
        row = copy.deepcopy(base); row['id'] = cid + '.1'
        source['report']['project']['chapters'].append(dict(id=cid, rows=[row]))
    photos = {f'photos/p{i:03d}.jpg': dict(photoNumber=i, notes='Existing note',
               tags={'report': [], 'observations': [], 'training': ['Training']}) for i in range(1, photo_count+1)}
    source['photos']['photos'] = photos
    texts = [f'Photo {i}. Rayonnages, chapitre 1.1, Training. Le passage est encombré.' for i in range(1, photo_count+1)]
    texts += [f'Chapitre {i}. Selon nos discussions, une partie est en place. Je recommande de compléter. Niveau deux.' for i in range(1, 15)]
    texts += ['Les collaborateurs sont consultés. Un point positif à conserver au chapitre deux.',
              'Contexte de la visite, introduction du rapport.',
              'Les décisions sont centralisées, les collaborateurs participent peu. Cela concerne la direction et la participation.',
              'Correction chapitre un : tout est en place. Retirer le constat précédent et conserver cette évaluation corrigée.']
    transcript = dict(format='autobericht-transcript/1', source=dict(file='synthetic.mp3', sha256='a'*64, durationSeconds=len(texts)*4),
                      chunks=[dict(id='c1', start=0, end=len(texts)*4, status='transcribed')],
                      segments=[dict(id=f's{i+1}', chunkId='c1', start=i*4, end=(i+1)*4, text=s) for i, s in enumerate(texts)])
    return source, transcript


def create(root, photo_count=250, attach_inputs=True):
    source, transcript = corpus(photo_count)
    sc.write_new(root/'source.json', source); sc.write_new(root/'transcript.json', transcript)
    (root/'style.md').write_text('Nous recommandons de… Conserver les nuances.', encoding='utf-8')
    work = root/'visit'
    vt.init(work)
    vt.attach(work, [root/'transcript.json'], root/'source.json' if attach_inputs else None,
              root/'style.md' if attach_inputs else None)
    return work, source


def fill(work, source):
    doc, _, _ = vt.load(work)
    corrections = []
    first = True
    for batch in doc['batches']:
        current, segments, _ = vt.load(work)
        patch = dict(format='autobericht-checkpoint/1', revision=current['revision'], batchId=batch['id'],
                     coverage={}, items=[], updates=[], reviewed=True, contextAfter={'topic': 'continued visit'})
        for sid in batch['segments']:
            text = segments[sid]['text']; iid = 'i-' + sid
            item = dict(id=iid, kind='observation', state='active', text=text,
                        sources=[dict(segmentId=sid, quote=text)], photos=[], chapters=[], destinations=[])
            if text.startswith('Photo '):
                number = int(text.split('.')[0].split()[1]); path = f'photos/p{number:03d}.jpg'
                item['photos'] = [path]; item['chapters'] = ['4.8']
                for group, value in [('observations', 'Rayonnages'), ('report', '1.1'), ('training', 'Training')]:
                    item['destinations'].append(destination(iid+'-'+group, dict(kind='photo_tag', path=path, group=group, value=value, operation='add')))
                if first:
                    for field in ('findingText', 'recommendationText'):
                        item['destinations'].append(destination(iid+'-'+field,
                             dict(kind='row', chapterId='4.8', rowId='4.8.1', field=field)))
                    first = False
            elif text.startswith('Chapitre '):
                chapter = text.split('.')[0].split()[1]; item['chapters'] = [chapter]
                for field in ('findingText', 'recommendationText', 'selectedLevel'):
                    item['destinations'].append(destination(iid+'-'+field, target_row(chapter, field), 2 if field == 'selectedLevel' else None))
                if chapter == '1':
                    corrections.append(iid)
            elif text.startswith('Les collaborateurs'):
                item['kind'] = 'positive'; item['chapters'] = ['2']
                item['destinations'] = [destination(iid+'-positive', dict(kind='chapter', chapterId='2', field='positivesText'))]
            elif text.startswith('Contexte'):
                item['kind'] = 'context'; item['chapters'] = ['0']
                item['destinations'] = [destination(iid+'-front', dict(kind='chapter', chapterId='0', field='frontMatterText'))]
            elif text.startswith('Les décisions'):
                item['kind'] = 'interview'; item['chapters'] = ['2', '8']
                item['destinations'] = [destination(iid+'-'+cid, target_row(cid, 'findingText')) for cid in ['2', '8']]
            else:
                item['kind'] = 'correction'; item['chapters'] = ['1']
                item['destinations'] = [destination(iid+'-score', target_row('1', 'selectedLevel'), 4),
                                        destination(iid+'-exclude', target_row('1', 'includeFinding'), False)]
                patch['updates'] = [dict(id=old, state='superseded', reason='Later explicit correction', replacedBy=[iid]) for old in corrections]
            patch['items'].append(item)
            patch['coverage'][sid] = dict(status='captured', itemIds=[iid], reason='')
        patch['scope'] = dict(photos=list(source['photos']['photos']), chapters=[str(i) for i in range(15)] + ['4.8'])
        vt.checkpoint(work, patch)
        revision = vt.load(work)[0]['revision']
        vt.checkpoint(work, patch)
        assert vt.load(work)[0]['revision'] == revision, 'A checkpoint retry changed the ledger'
    return plan_for(work) if vt.load(work)[0]['sidecar'] else None


def plan_for(work):
    doc, _, _ = vt.load(work)
    groups = {}
    for item in doc['items']:
        if item['state'] != 'active': continue
        for d in item['destinations']:
            if d['status'] not in ('apply', 'already_present'): continue
            key = vt.canonical(d['target'])
            action = groups.setdefault(key, {'destinationIds': [], 'value':
                 d.get('expected', True if d['target']['kind'] == 'photo_tag' else
                       'Texte de visite conservé, avec sa nuance et sa recommandation.')})
            action['destinationIds'].append(d['id'])
    return dict(format='autobericht-visit-plan/1', revision=doc['revision'], sourceSha256=doc['sidecar']['sha256'],
                review=dict(transcriptAgainstRecord=True, proseAgainstEvidenceAndStyle=True), actions=list(groups.values()))


class Visit(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(); self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def test_250_photos_all_chapters_cross_topic_correction_and_exact_output(self):
        work, source = create(self.root)
        original = copy.deepcopy(source); plan = fill(work, source)
        checks = vt.finish(work, plan)
        self.assertTrue(checks['readyForReview'])
        result, _ = sc.read(work/'delivery/project_sidecar_draft.json')
        for path, photo in result['photos']['photos'].items():
            self.assertEqual(photo['tags'], {'report': ['1.1'], 'observations': ['Rayonnages'], 'training': ['Training']})
            self.assertEqual(photo['photoNumber'], original['photos']['photos'][path]['photoNumber'])
            self.assertEqual(photo['notes'], 'Existing note')
        self.assertEqual(sc.row_map(result)[('1', '1.1')]['workstate']['selectedLevel'], 4)
        self.assertFalse(sc.row_map(result)[('1', '1.1')]['workstate']['includeFinding'])
        self.assertFalse(sc.row_map(result)[('2', '2.1')]['workstate']['done'])
        self.assertTrue(sc.chapter_map(result)['2']['meta']['positivesInclude'])
        self.assertFalse(sc.chapter_map(result)['2']['meta']['positivesDone'])
        self.assertIn('chapterTextRendered', (work/'delivery/preview_checks.json').read_text())
        self.assertEqual(source, original)
        self.assertEqual(vt.finish(work, plan), checks)
        self.assertTrue(vt.finish(work, plan, verify=work/'delivery/project_sidecar_draft.json')['readyForReview'])
        result['photos']['photos']['photos/p250.jpg']['tags']['report'] = []
        sc.write_new(self.root/'lost-tag.json', result)
        with self.assertRaisesRegex(ValueError, 'differs'):
            vt.finish(work, plan, verify=self.root/'lost-tag.json')

    def test_missing_input_can_be_attached_after_capture(self):
        work, source = create(self.root, 1, attach_inputs=False)
        self.assertEqual(vt.status(work)['missingInputs'], ['project Sidecar', 'personal style guide'])
        fill(work, source)
        self.assertFalse(vt.status(work)['pendingSegments'])
        vt.attach(work, sidecar=self.root/'source.json', style_guide=self.root/'style.md')
        plan = plan_for(work)
        self.assertTrue(vt.finish(work, plan)['readyForReview'])

    def test_already_present_does_not_activate_or_unapprove_existing_prose(self):
        source, transcript = corpus(0)
        ws = sc.row_map(source)[('1', '1.1')]['workstate']
        ws.update(includeFinding=False, done=True)
        transcript['segments'] = [transcript['segments'][0]]
        sc.write_new(self.root/'source.json', source); sc.write_new(self.root/'transcript.json', transcript)
        (self.root/'style.md').write_text('Style')
        work = self.root/'visit'; vt.init(work)
        vt.attach(work, [self.root/'transcript.json'], self.root/'source.json', self.root/'style.md')
        doc, segments, _ = vt.load(work); sid = next(iter(segments))
        dest = destination('d', target_row('1', 'findingText'))
        dest.update(status='already_present', reason='Keep the existing text and review choice')
        item = dict(id='i', kind='instruction', state='active', text='Keep existing wording',
                    sources=[dict(segmentId=sid, quote=segments[sid]['text'])], destinations=[dest])
        vt.checkpoint(work, dict(format='autobericht-checkpoint/1', revision=doc['revision'], batchId='b0001',
             coverage={sid: dict(status='captured', itemIds=['i'])}, items=[item], reviewed=True))
        plan = plan_for(work); plan['actions'][0]['value'] = ws['findingText']
        result, _ = vt.compile_plan(work, plan)
        self.assertEqual(result, source)
        plan['actions'][0]['value'] = 'Different'
        with self.assertRaisesRegex(ValueError, 'already-present'):
            vt.compile_plan(work, plan)

    def test_batch_order_scope_gaps_and_correction_cycle_block_completion(self):
        work, source = create(self.root, 65)
        doc, _, _ = vt.load(work)
        with self.assertRaisesRegex(ValueError, 'batches in order'):
            vt.checkpoint(work, dict(format='autobericht-checkpoint/1', revision=doc['revision'], batchId='b0002'))
        fill(work, source)
        doc, _, _ = vt.load(work)
        corrected = next(i for i in doc['items'] if i['state'] == 'superseded')
        replacement = corrected['replacedBy'][0]
        with self.assertRaisesRegex(ValueError, 'Correction cycle'):
            vt.checkpoint(work, dict(format='autobericht-checkpoint/1', revision=doc['revision'], updates=[
                dict(id=replacement, state='superseded', reason='Bad cycle', replacedBy=[corrected['id']])]))
        photo_items = [i for i in doc['items'] if i.get('photos') == ['photos/p065.jpg']]
        # Even an explicit omission needs a reason and must remain visible.
        vt.checkpoint(work, dict(format='autobericht-checkpoint/1', revision=doc['revision'],
            updates=[dict(id=i['id'], state='unresolved', reason='Unclear number') for i in photo_items]))
        with self.assertRaisesRegex(ValueError, 'Unresolved evidence'):
            vt.compile_plan(work, plan_for(work))
        doc, _, _ = vt.load(work)
        with self.assertRaisesRegex(ValueError, 'Unknown scope photo'):
            vt.checkpoint(work, dict(format='autobericht-checkpoint/1', revision=doc['revision'],
                scope={'photos': ['photos/missing.jpg']}))

    def test_automatic_tag_inclusion_cannot_override_a_declared_preservation_choice(self):
        work, source = create(self.root,1,attach_inputs=False)
        sc.row_map(source)[('4.8','4.8.1')]['workstate']['includeFinding']=False
        vt.atomic(self.root/'source.json',source)
        vt.attach(work,sidecar=self.root/'source.json',style_guide=self.root/'style.md')
        fill(work,source);doc,_,_=vt.load(work)
        item=doc['items'][0]
        keep=destination('keep-inclusion',dict(kind='row',chapterId='4.8',rowId='4.8.1',field='includeFinding'),False)
        keep.update(status='already_present',reason='Retain the existing exclusion')
        vt.checkpoint(work,dict(format='autobericht-checkpoint/1',revision=doc['revision'],
            updates=[dict(id=item['id'],destinations=[keep])]))
        with self.assertRaisesRegex(ValueError,'Automatic effects conflict'):
            vt.compile_plan(work,plan_for(work))
        # An explicit edit makes this choice take precedence over tag activation.
        keep['status']='apply';doc,_,_=vt.load(work)
        vt.checkpoint(work,dict(format='autobericht-checkpoint/1',revision=doc['revision'],
            updates=[dict(id=item['id'],destinations=[keep])]))
        result,_=vt.compile_plan(work,plan_for(work))
        self.assertFalse(sc.row_map(result)[('4.8','4.8.1')]['workstate']['includeFinding'])

    def test_missing_second_tag_or_secondary_chapter_binding_fails(self):
        work, source = create(self.root, 2); plan = fill(work, source)
        for choose in [lambda a: 'report' in a['destinationIds'][0], lambda a: len(a['destinationIds']) > 1]:
            broken = copy.deepcopy(plan); action = next(a for a in broken['actions'] if choose(a))
            if len(action['destinationIds']) > 1: action['destinationIds'].pop()
            else: broken['actions'].remove(action)
            with self.assertRaisesRegex(ValueError, 'Unapplied destinations'):
                vt.finish(work, broken)
        self.assertFalse((work/'delivery').exists())

    def test_cli_check_delivery_and_verification_work_from_another_directory(self):
        work, source = create(self.root, 2); plan = fill(work, source)
        plan_path = self.root/'edit plan.json'; sc.write_new(plan_path, plan)
        helper = str(Path(__file__).with_name('visit_tool.py').resolve())
        def cli(*args):
            result = subprocess.run([sys.executable,helper,*map(str,args)],cwd=self.root,
                                    capture_output=True,text=True)
            self.assertEqual(result.returncode,0,result.stderr)
            return json.loads(result.stdout)
        check = cli('check',work,plan_path)
        self.assertTrue(check['checks']['readyForReview'])
        self.assertIn('Texte de visite',check['preview'])
        self.assertFalse((work/'delivery').exists())
        cli('finish',work,plan_path)
        output = work/'delivery/project_sidecar_draft.json'
        self.assertTrue(cli('verify',work,plan_path,output)['readyForReview'])
        self.assertEqual(cli('show',work,'--chapter','2')['revision'],plan['revision'])

    def test_stale_checkpoint_plan_and_changed_inputs_are_rejected(self):
        work, source = create(self.root, 1)
        with self.assertRaisesRegex(ValueError, 'Stale checkpoint'):
            vt.checkpoint(work, dict(format='autobericht-checkpoint/1', revision=0))
        plan = fill(work, source); plan['revision'] -= 1
        with self.assertRaisesRegex(ValueError, 'Stale'):
            vt.finish(work, plan)
        (work/'inputs/sidecar.json').write_text('{}')
        with self.assertRaisesRegex(ValueError, 'input changed'):
            vt.status(work)

    def test_unfinished_ranges_transcript_quotes_and_unknown_photos_fail(self):
        work, source = create(self.root, 1)
        d, segments, _ = vt.load(work)
        with self.assertRaisesRegex(ValueError, 'Unfinished'):
            vt.finish(work, dict(format='autobericht-visit-plan/1', revision=d['revision'], sourceSha256=d['sidecar']['sha256']))
        sid = next(iter(segments))
        item = dict(id='x', kind='observation', state='active', text='Full evidence',
                    sources=[dict(segmentId=sid, quote='Not in the transcript')], destinations=[], photos=[], chapters=[])
        patch = dict(format='autobericht-checkpoint/1', revision=d['revision'], batchId='b0001',
                     coverage={sid: dict(status='captured', itemIds=['x'])}, items=[item])
        with self.assertRaisesRegex(ValueError, 'quote absent'):
            vt.checkpoint(work, patch)
        item['sources'][0]['quote'] = segments[sid]['text']; item['photos'] = ['photos/not-real.jpg']
        with self.assertRaisesRegex(ValueError, 'Unknown item photo'):
            vt.checkpoint(work, patch)
        self.assertEqual(vt.load(work)[0]['revision'], d['revision'])

    def test_unresolved_is_never_silently_complete_and_scope_cannot_disappear(self):
        work, source = create(self.root, 1); plan = fill(work, source)
        doc, _, _ = vt.load(work); item = next(i for i in doc['items'] if i['state'] == 'active')
        vt.checkpoint(work, dict(format='autobericht-checkpoint/1', revision=doc['revision'],
                     updates=[dict(id=item['id'], state='unresolved', reason='Unclear negation')]))
        plan = plan_for(work)
        with self.assertRaisesRegex(ValueError, 'Unresolved evidence'):
            vt.finish(work, plan)
        checks = vt.finish(work, plan, allow_unresolved=True)
        self.assertFalse(checks['readyForReview']); self.assertIn(item['id'], checks['unresolved'])

    def test_empty_recognition_requires_explicit_review(self):
        source, transcript = corpus(0); transcript['segments'] = []
        sc.write_new(self.root/'empty.json', transcript); work = self.root/'visit'; vt.init(work)
        vt.attach(work, [self.root/'empty.json'])
        self.assertEqual(len(vt.status(work)['pendingSegments']), 1)

    @unittest.skipUnless(shutil.which('ffmpeg') and shutil.which('ffprobe'), 'ffmpeg unavailable')
    def test_transcription_resume_preserves_completed_chunks_and_offsets(self):
        audio = self.root/'audio.wav'
        subprocess.run(['ffmpeg', '-v', 'error', '-f', 'lavfi', '-i', 'sine=duration=4', str(audio)], check=True)
        original = vt.digest(audio); calls = []
        class InterruptedEngine:
            def transcribe(self, file, **kwargs):
                calls.append(file)
                if len(calls) == 2: raise RuntimeError('interrupted')
                return {'segments': [{'start': 0, 'end': .1, 'text': 'Photo une, deux catégories.'}]}
        with self.assertRaisesRegex(RuntimeError, 'interrupted'):
            ta.run(audio, self.root/'recognition', language='French', minutes=.03, overlap=.2, engine_factory=InterruptedEngine)
        first = vt.digest(self.root/'recognition/c0001.raw.json')
        class ResumeEngine:
            def transcribe(self, file, **kwargs):
                calls.append(file)
                return {'segments': [{'start': 0, 'end': .1, 'text': 'Correction du chapitre.'}]}
        ta.run(audio, self.root/'recognition', language='French', minutes=.03, overlap=.2, engine_factory=ResumeEngine)
        self.assertEqual(len(calls), 4); self.assertEqual(vt.digest(audio), original)
        self.assertEqual(vt.digest(self.root/'recognition/c0001.raw.json'), first)
        transcript = json.loads((self.root/'recognition/transcript.json').read_text())
        self.assertEqual(transcript['segments'][1]['start'], 1.6)
        self.assertEqual(transcript['chunks'][-1]['end'], 4)
        with self.assertRaisesRegex(ValueError, 'Resume inputs'):
            ta.run(audio, self.root/'recognition', language='German', minutes=.03, overlap=.2)
        # A native timestamped transcript can take the same route without ML.
        sc.write_new(self.root/'native.json', {'segments':[{'start':0,'end':4,'text':'Une observation.'}]})
        cli = subprocess.run([sys.executable,str(Path(__file__).with_name('transcribe_audio.py').resolve()),
                str(audio),str(self.root/'imported'), '--from-json',str(self.root/'native.json')],
                cwd=self.root,capture_output=True,text=True)
        self.assertEqual(cli.returncode,0,cli.stderr)
        imported=json.loads((self.root/'imported/transcript.json').read_text())
        self.assertEqual(imported['segments'][0]['text'],'Une observation.')
        self.assertEqual(imported['source']['sha256'],original)

    def test_chapter_edits_preserve_other_metadata_and_review_state(self):
        source, _ = corpus(1); chapter = sc.chapter_map(source)['2']
        chapter['meta'] = dict(order=['2.1'], positivesText='Old', positivesInclude=False, positivesDone=True, customFuture='keep')
        result = sc.apply(source, dict(format='autobericht-editor-patch/1', sourceSha256='test',
                          chapters=[dict(chapterId='2', changes={'positivesText': 'New positive'})]), 'test')
        self.assertEqual(sc.chapter_map(result)['2']['meta']['customFuture'], 'keep')
        self.assertFalse(sc.chapter_map(result)['2']['meta']['positivesDone'])
        self.assertTrue(sc.chapter_map(result)['2']['meta']['positivesInclude'])
        self.assertTrue(sc.validate(source, result)['valid'])
        toggled=sc.apply(source,dict(format='autobericht-editor-patch/1',sourceSha256='test',
                         chapters=[dict(chapterId='2',changes={'positivesInclude':True})]),'test')
        self.assertFalse(sc.chapter_map(toggled)['2']['meta']['positivesDone'])

    @unittest.skipUnless(shutil.which('node') and (Path(__file__).resolve().parents[3]/'program/mini/shared/seeds.js').exists(),
                         'Actual application checkout and Node required')
    def test_actual_app_import_preserves_reconciled_rows_chapters_and_photos_in_three_locales(self):
        repo = Path(__file__).resolve().parents[3]
        for locale in ('de', 'fr', 'it'):
            with self.subTest(locale=locale):
                root = self.root/locale; root.mkdir()
                source_path = root/'source.json'
                setup = r'''
const fs=require('node:fs');const path=require('node:path');
const [repo,locale,out]=process.argv.slice(1);
const {loadBrowserScripts}=require(path.join(repo,'program/tests/helpers.js'));
const ctx=loadBrowserScripts(['mini/shared/dependencies.js','mini/shared/state.js','mini/shared/normalize.js','mini/shared/seeds.js']);
const kb=JSON.parse(fs.readFileSync(path.join(repo,'program/data/seed/knowledge_base_'+locale+'.json'),'utf8'));
const project=ctx.AutoBerichtSeeds.buildProjectFromKnowledgeBase(kb);
ctx.AutoBerichtNormalize.normalizeProject(project);
const doc={report:{project},photos:{photoTagOptions:kb.tags,photos:{'photos/p001.jpg':{photoNumber:1,notes:'Keep',tags:{observations:[],report:[],training:[]}}}},futureField:{preserve:true}};
ctx.AutoBerichtNormalize.syncObservationChapterRows(project,doc);
const standard=project.chapters.flatMap(c=>c.rows).find(r=>r.kind!=='section'&&r.type==='standard');
standard.customer={...standard.customer,answer:1,comment:'Original self-assessment, synthetic'};
ctx.AutoBerichtNormalize.normalizeProject(project);
fs.writeFileSync(out,JSON.stringify(doc,null,2));
'''
                subprocess.run(['node','-e',setup,str(repo),locale,str(source_path)],check=True,capture_output=True,text=True)
                source, _ = sc.read(source_path)
                standard = next((key, row) for key,row in sc.row_map(source).items() if row.get('type')=='standard')
                obs = next((key, row) for key,row in sc.row_map(source).items() if row.get('type')=='field_observation')
                opt = next(o for o in source['photos']['photoTagOptions']['observations']
                           if (o.get('value') if isinstance(o,dict) else o)==obs[1]['tag'])
                tag = opt['value'] if isinstance(opt,dict) else opt
                transcript = dict(format='autobericht-transcript/1',source=dict(file='synthetic.mp3',sha256='b'*64,durationSeconds=5),
                    chunks=[dict(id='c1',start=0,end=5,status='transcribed')],segments=[dict(id='s1',chunkId='c1',start=0,end=5,text='Synthetic photo, chapter, positive and introduction evidence.')])
                sc.write_new(root/'transcript.json',transcript);(root/'style.md').write_text('Synthetic style '+locale)
                work=root/'visit';vt.init(work);vt.attach(work,[root/'transcript.json'],source_path,root/'style.md')
                doc,segments,_=vt.load(work);sid=next(iter(segments));destinations=[]
                for (cid,rid),row in (standard,obs):
                    for field in ('findingText','recommendationText'):
                        destinations.append(destination(f'{cid}/{rid}/{field}',dict(kind='row',chapterId=cid,rowId=rid,field=field)))
                cid,rid=standard[0]
                destinations += [destination('score',dict(kind='row',chapterId=cid,rowId=rid,field='selectedLevel'),3),
                    destination('tag',dict(kind='photo_tag',path='photos/p001.jpg',group='observations',value=tag,operation='add')),
                    destination('positive',dict(kind='chapter',chapterId=cid,field='positivesText')),
                    destination('front',dict(kind='chapter',chapterId='0',field='frontMatterText'))]
                item=dict(id='i1',kind='assessment',state='active',text=segments[sid]['text'],sources=[dict(segmentId=sid,quote=segments[sid]['text'])],destinations=destinations)
                vt.checkpoint(work,dict(format='autobericht-checkpoint/1',revision=doc['revision'],batchId='b0001',
                    coverage={sid:dict(status='captured',itemIds=['i1'])},items=[item],reviewed=True))
                plan=plan_for(work);vt.finish(work,plan)
                output=work/'delivery/project_sidecar_draft.json'
                checker=Path(__file__).with_name('verify_app.cjs')
                for check_path in (source_path,output):
                    result=subprocess.run(['node',str(checker),'--sidecar',str(repo),str(check_path)],capture_output=True,text=True)
                    self.assertEqual(result.returncode,0,result.stdout+result.stderr)
                    self.assertGreater(json.loads(result.stdout)['sidecarRowsChecked'],100)
                self.assertEqual(sc.read(source_path)[0],source)


if __name__ == '__main__':
    unittest.main(verbosity=2)
````


---

## Embedded resource: scripts/transcribe_audio.py

````python
#!/usr/bin/env python3
"""Resume multilingual Whisper transcription and retain original audio timestamps.

Use --check before setup. Whisper/ffmpeg are runtime dependencies, not vendored
models. --from-json imports existing Whisper-style timestamped output without ML.
"""
import argparse
import importlib.util
import json
import math
from pathlib import Path
import shutil
import subprocess
import sys

from visit_tool import atomic, digest, require, validate_transcript


def capabilities():
    return {'python': sys.executable, 'ffmpeg': shutil.which('ffmpeg'),
            'ffprobe': shutil.which('ffprobe'), 'whisperInstalled': importlib.util.find_spec('whisper') is not None,
            'languages': 'One multilingual model supports German/French; Swiss German needs an actual quality check',
            'setup': 'If needed, install openai-whisper in an isolated environment; model weights download on first use'}


def language_hint(value):
    value = value.strip().lower()
    aliases = {'auto': None, 'german': 'de', 'de': 'de', 'de-ch': 'de', 'swiss german': 'de',
               'gsw': 'de', 'french': 'fr', 'fr': 'fr', 'fr-ch': 'fr',
               'italian': 'it', 'it': 'it', 'it-ch': 'it'}
    require(value in aliases, 'Use auto, German, French, Italian or Swiss German; auto for mixed speech')
    return aliases[value]


def probe(source):
    result = subprocess.run(['ffprobe', '-v', 'error', '-show_entries', 'format=duration',
                             '-of', 'json', str(source)], capture_output=True, text=True, check=True)
    duration = float(json.loads(result.stdout)['format']['duration'])
    require(math.isfinite(duration) and duration > 0, 'Audio duration must be positive')
    return duration


def normalize_chunk(raw, chunk):
    require(isinstance(raw.get('segments'), list), 'Transcription needs segments with timestamps; a summary is insufficient')
    output = []
    for index, segment in enumerate(raw['segments']):
        start, end = float(segment['start']), float(segment['end'])
        require(math.isfinite(start) and math.isfinite(end) and 0 <= start <= end, 'Invalid transcript timestamps')
        require(isinstance(segment.get('text'), str), 'Transcript segment text missing')
        output.append(dict(id=f'{chunk["id"]}:s{index+1:05d}', chunkId=chunk['id'],
                           start=min(chunk['end'], chunk['start'] + start),
                           end=min(chunk['end'], chunk['start'] + end), text=segment['text'],
                           timingClipped=chunk['start'] + end > chunk['end'],
                           recognitionHints={k: segment[k] for k in ('avg_logprob', 'no_speech_prob', 'compression_ratio') if k in segment}))
    return output


def run(source, output, model='turbo', language='auto', minutes=20, overlap=5, device=None,
        from_json=None, engine_factory=None):
    source = Path(source).resolve()
    output = Path(output).resolve()
    require(not any((p / '.git').exists() for p in [output, *output.parents]), 'Keep recordings/transcripts outside the repository checkout')
    require(math.isfinite(minutes) and minutes > 0 and math.isfinite(overlap) and 0 <= overlap < minutes * 60, 'Invalid chunk length/overlap')
    require(not model.endswith('.en'), 'Use a multilingual model for this workflow')
    hint = language_hint(language)
    sha = digest(source)
    duration = probe(source)
    config = dict(model=model if not from_json else 'provided-transcript', language=hint,
                  chunkMinutes=minutes, overlapSeconds=overlap, device=device,
                  providedJsonSha256=digest(from_json) if from_json else None)
    state_path = output / 'transcription.json'
    if state_path.exists():
        state = json.loads(state_path.read_text(encoding='utf-8'))
        require(state['source']['sha256'] == sha and state['config'] == config,
                'Resume inputs/model/language changed; use another transcription output folder')
    else:
        require(not output.exists() or not any(output.iterdir()), 'Output folder contains unrelated files')
        output.mkdir(parents=True, exist_ok=True)
        state = dict(format='autobericht-transcription-job/1', source=dict(file=source.name, sha256=sha, durationSeconds=duration),
                     config=config, chunks=[])
        atomic(state_path, state)
    if not state['chunks']:
        if from_json or duration <= minutes * 60:
            state['chunks'] = [dict(id='c0001', file=None, start=0, end=duration, status='pending')]
        else:
            chunk_dir = output / 'audio-chunks'
            manifest_path = chunk_dir / 'audio_manifest.json'
            manifest = json.loads(manifest_path.read_text()) if manifest_path.exists() else None
            if not manifest or not manifest.get('complete'):
                if chunk_dir.exists():
                    shutil.rmtree(chunk_dir)  # Only generated chunks in this verified job directory.
                subprocess.run([sys.executable, str(Path(__file__).with_name('audio_chunks.py')),
                                str(source), str(chunk_dir), '--minutes', str(minutes), '--overlap', str(overlap)],
                               check=True, stdout=subprocess.DEVNULL)
                manifest = json.loads(manifest_path.read_text())
            require(manifest['sourceSha256'] == sha, 'Audio chunk manifest belongs to another source')
            state['chunks'] = [dict(id=f'c{i+1:04d}', file='audio-chunks/' + c['file'],
                                    audioSha256=digest(chunk_dir / c['file']),
                                    start=c['sourceStartSeconds'], end=c['sourceEndSeconds'], status='pending')
                               for i, c in enumerate(manifest['chunks'])]
        atomic(state_path, state)
    engine = None
    for chunk in state['chunks']:
        raw_path = output / (chunk['id'] + '.raw.json')
        if chunk['status'] == 'transcribed':
            require(digest(raw_path) == chunk['rawSha256'], 'Saved recognition output changed')
            continue
        try:
            audio_path = output / chunk['file'] if chunk['file'] else source
            require(digest(audio_path) == chunk.get('audioSha256', sha), 'Audio chunk changed after preparation')
            if from_json:
                raw = json.loads(Path(from_json).read_text(encoding='utf-8-sig'))
            else:
                if engine is None:
                    if engine_factory:
                        engine = engine_factory()
                    else:
                        try:
                            import whisper
                        except ImportError as error:
                            raise ValueError('Whisper is not installed. Run --check and follow the isolated runtime setup in transcription-runtime.md') from error
                        engine = whisper.load_model(model, device=device)
                raw = engine.transcribe(str(audio_path), language=hint, task='transcribe', verbose=False,
                                        fp16=str(getattr(engine, 'device', 'cpu')).startswith('cuda'))
            normalize_chunk(raw, chunk)
            atomic(raw_path, raw)
            chunk.update(status='transcribed', rawSha256=digest(raw_path))
            chunk.pop('error', None)
            atomic(state_path, state)
            print(json.dumps({'chunk': chunk['id'], 'status': 'transcribed', 'endSeconds': chunk['end']}), file=sys.stderr)
        except Exception as error:
            chunk.update(status='failed', error=str(error))
            atomic(state_path, state)
            raise
    transcript = dict(format='autobericht-transcript/1', source=state['source'],
                      chunks=[{k: c[k] for k in ('id', 'start', 'end', 'status')} for c in state['chunks']], segments=[])
    for chunk in state['chunks']:
        raw_path = output / (chunk['id'] + '.raw.json')
        require(digest(raw_path) == chunk['rawSha256'], 'Recognition output changed during processing')
        transcript['segments'].extend(normalize_chunk(json.loads(raw_path.read_text(encoding='utf-8')), chunk))
    validate_transcript(transcript)
    require(digest(source) == sha, 'Source audio changed while transcribing')
    atomic(output / 'transcript.json', transcript)
    return {'transcript': str(output / 'transcript.json'), 'chunks': len(state['chunks']),
            'segments': len(transcript['segments']), 'audioUnchanged': True,
            'recognitionAccuracyVerified': False}


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('source', nargs='?'); p.add_argument('output', nargs='?')
    p.add_argument('--check', action='store_true'); p.add_argument('--model', default='turbo')
    p.add_argument('--language', default='auto'); p.add_argument('--minutes', type=float, default=20)
    p.add_argument('--overlap', type=float, default=5); p.add_argument('--device')
    p.add_argument('--from-json', help='Import existing Whisper-style JSON with segments/start/end/text')
    args = p.parse_args()
    if args.check:
        result = capabilities()
    else:
        require(args.source and args.output, 'Supply the recording and a private output folder')
        result = run(args.source, args.output, args.model, args.language, args.minutes, args.overlap,
                     args.device, args.from_json)
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    try:
        main()
    except (ValueError, OSError, KeyError, TypeError, subprocess.CalledProcessError) as error:
        print('ERROR: ' + str(error), file=sys.stderr)
        sys.exit(1)
````


---

## Embedded resource: scripts/verify_app.cjs

````javascript
#!/usr/bin/env node
// Optional validation against a supplied AutoBericht checkout. No network.
const fs=require('node:fs');const path=require('node:path');const vm=require('node:vm');const assert=require('node:assert/strict');
const args=process.argv.slice(2);const sidecarOnly=args[0]==='--sidecar';
const [repo,libraryPath,sidecarPath]=sidecarOnly?[args[1],null,args[2]]:args;
if(!repo||!(libraryPath||sidecarPath)){console.error('Usage: node verify_app.cjs REPO LIBRARY_JSON [SIDECAR_JSON]\n   or: node verify_app.cjs --sidecar REPO SIDECAR_JSON');process.exit(2);}
const hooks={};const ctx={console,structuredClone,TextEncoder,TextDecoder,URL,setTimeout,clearTimeout,__AUTO_BERICHT_TEST__:hooks,document:{getElementById(){return null;},addEventListener(){},visibilityState:'visible'},addEventListener(){},AutoReportDebug:{logLine(){}},AutoBerichtI18n:{t:(k,f)=>f||k,tf:(k,f)=>f||k,setLocale(){},resolveSpellcheckLang:l=>l||'fr-CH'},AutoBerichtFsHandle:{saveHandle:async()=>{},loadHandle:async()=>null,requestHandlePermission:async()=>false}};ctx.window=ctx;ctx.globalThis=ctx;vm.createContext(ctx);
for(const file of ['dependencies.js','state.js','normalize.js','seeds.js','report-rows.js']){const p=path.join(repo,'program/mini/shared',file);vm.runInContext(fs.readFileSync(p,'utf8'),ctx,{filename:p});}
const missingRecommendations=[];
if(libraryPath){
const makerPath=path.join(repo,'program/mini/librarymaker.js');vm.runInContext(fs.readFileSync(makerPath,'utf8'),ctx,{filename:makerPath});
const library=JSON.parse(fs.readFileSync(libraryPath,'utf8'));ctx.AutoBerichtSeeds.validateKnowledgeBase(library);
const maker=hooks.librarymaker?.normalizeKnowledgeBaseForMaker;assert.equal(typeof maker,'function','LibraryMaker validation hook unavailable in this revision');
const normal=maker(library);
for(const group of ['entries','observations']){const key=group==='entries'?'id':'value';for(const item of library.library[group]||[]){const actual=normal.library[group].find(x=>x[key]===item[key]);assert(actual);assert.equal(actual.finding,item.finding||'');assert.equal(actual.recommendation,item.recommendation||'');}}
const project=ctx.AutoBerichtSeeds.buildProjectFromKnowledgeBase(library);const text=JSON.stringify(project);
// The importer addresses standard entries by collapsedId/groupId, not every raw
// questionnaire sub-item ID. A schema-valid library can therefore lose text at
// project creation. Report coverage separately and fail rather than hiding loss.
for(const item of [...(library.library.entries||[]),...(library.library.observations||[])]){if(item.recommendation&&!text.includes(JSON.stringify(item.recommendation).slice(1,-1)))missingRecommendations.push(item.id||item.value);}
}
let checked=0;
if(sidecarPath){
 const sidecar=JSON.parse(fs.readFileSync(sidecarPath,'utf8'));assert(sidecar.report?.project?.chapters,'Expected nested sidecar');
 const copy=JSON.parse(JSON.stringify(sidecar));ctx.AutoBerichtNormalize.normalizeProject(copy.report.project);ctx.AutoBerichtNormalize.syncObservationChapterRows(copy.report.project,copy);
 for(const c of sidecar.report.project.chapters){
 const chapter=copy.report.project.chapters.find(x=>String(x.id)===String(c.id));assert(chapter,`Chapter lost: ${c.id}`);
 for(const key of ['positivesText','positivesInclude','positivesDone','frontMatterText']){if(Object.hasOwn(c.meta||{},key))assert.equal(chapter.meta[key],c.meta[key],`Changed chapter ${c.id}/${key}`);}
 for(const row of c.rows||[]){if(row.kind==='section')continue;const actual=chapter.rows.find(x=>x.kind!=='section'&&x.id===row.id);assert(actual,`Row lost after normalisation: ${row.id}`);assert.deepEqual(actual.customer,row.customer);
  for(const key of ['findingText','recommendationText','selectedLevel','includeFinding','includeRecommendation','done']){if(Object.hasOwn(row.workstate||{},key))assert.equal(actual.workstate[key],row.workstate[key],`Changed ${row.id}/${key}`);}
  if(row.type==='field_observation'||row.type==='summary')assert.equal(ctx.AutoBerichtState.calculateScore(actual),null);checked++;
 }}
 assert.deepEqual(copy.photos,sidecar.photos);
}
console.log(JSON.stringify({librarySchema:libraryPath?'passed':'not requested',libraryMaker:libraryPath?'passed':'not requested',projectImport:libraryPath?'passed':'not requested',recommendationCoverage:libraryPath?(missingRecommendations.length?'failed':'passed'):'not requested',missingRecommendations,sidecarRowsChecked:checked,interactiveImportTested:false},null,2));
if(missingRecommendations.length)process.exitCode=1;
````


---

## Embedded resource: scripts/visit_tool.py

````python
#!/usr/bin/env python3
"""Checkpoint transcript evidence and reconcile every declared destination to a Sidecar.

Standard library only. The assistant extracts/interprets speech and writes prose;
this tool checks accounting, identities and exact application, not semantic truth.
"""
import argparse
import copy
import hashlib
import json
import math
import os
from pathlib import Path
import shutil
import sys
import tempfile

import sidecar_tool as sc
import report_preview

FORMAT = 'autobericht-visit/1'
KINDS = {'observation', 'interview', 'assessment', 'recommendation', 'positive',
         'correction', 'instruction', 'question', 'context', 'system_feedback'}
STATES = {'active', 'excluded', 'superseded', 'unresolved'}
DEST_STATES = {'pending', 'apply', 'already_present', 'excluded', 'unresolved'}


def require(ok, message):
    if not ok:
        raise ValueError(message)


def digest(path):
    h = hashlib.sha256()
    with Path(path).open('rb') as source:
        for block in iter(lambda: source.read(1024 * 1024), b''):
            h.update(block)
    return h.hexdigest()


def canonical(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(',', ':'))


def atomic(path, value):
    path = Path(path)
    fd, name = tempfile.mkstemp(prefix=path.name + '.', dir=path.parent)
    try:
        with os.fdopen(fd, 'w', encoding='utf-8') as out:
            json.dump(value, out, ensure_ascii=False, indent=2)
            out.write('\n')
            out.flush()
            os.fsync(out.fileno())
        os.replace(name, path)
    finally:
        if os.path.exists(name):
            os.unlink(name)


def validate_transcript(doc):
    require(doc.get('format') == 'autobericht-transcript/1', 'Expected autobericht-transcript/1')
    source = doc['source']
    duration = source['durationSeconds']
    require(isinstance(duration, (int, float)) and math.isfinite(duration) and duration > 0,
            'Transcript needs a positive source duration')
    require(len(source['sha256']) == 64, 'Transcript needs its audio SHA-256')
    chunks = {}
    end = 0
    for chunk in doc['chunks']:
        require(chunk['id'] not in chunks, 'Duplicate transcript chunk ID')
        require(0 <= chunk['start'] < chunk['end'] <= duration + .1, 'Invalid chunk interval')
        require(chunk['start'] <= end + .1, 'Uncovered audio interval before ' + chunk['id'])
        require(chunk['status'] in ('transcribed', 'pending', 'failed'), 'Invalid chunk status')
        chunks[chunk['id']] = chunk
        end = max(end, chunk['end'])
    require(end >= duration - .1, 'Transcript chunk inventory does not reach the end of the audio')
    segments = set()
    for segment in doc['segments']:
        require(segment['id'] not in segments, 'Duplicate transcript segment ID')
        segments.add(segment['id'])
        chunk = chunks[segment['chunkId']]
        require(chunk['status'] == 'transcribed', 'Segments in an untranscribed chunk')
        require(chunk['start'] - .1 <= segment['start'] <= segment['end'] <= chunk['end'] + .1,
                'Segment outside its source chunk')
        require(isinstance(segment['text'], str), 'Segment text must be a string')
    return doc


def save(work, doc, previous):
    current, _ = sc.read(work / 'visit.json')
    require(current['revision'] == previous, 'Stale checkpoint; reload visit.json')
    history = work / 'history'
    history.mkdir(exist_ok=True)
    snapshot = history / f'{previous:06d}.json'
    if snapshot.exists():
        require(sc.read(snapshot)[0] == current, 'History does not match current revision')
    else:
        sc.write_new(snapshot, current)
    doc['revision'] = previous + 1
    atomic(work / 'visit.json', doc)


def load(work):
    work = Path(work)
    doc, _ = sc.read(work / 'visit.json')
    require(doc.get('format') == FORMAT, 'Unknown visit workspace format')
    segments = {}
    chunks = []
    for entry in doc['transcripts']:
        path = work / entry['file']
        require(digest(path) == entry['sha256'], 'Transcript changed after ingestion: ' + entry['file'])
        transcript = validate_transcript(sc.read(path)[0])
        for chunk in transcript['chunks']:
            chunks.append(dict(chunk, id=entry['id'] + ':' + chunk['id']))
            values = [s for s in transcript['segments'] if s['chunkId'] == chunk['id']]
            # Empty recognition is an explicit review item, never invisible coverage.
            if not values:
                values = [dict(id='empty-' + chunk['id'], chunkId=chunk['id'],
                               start=chunk['start'], end=chunk['end'], text='')]
            for segment in values:
                sid = entry['id'] + ':' + segment['id']
                segments[sid] = dict(segment, id=sid, recording=transcript['source']['file'],
                                     sourceSha256=transcript['source']['sha256'])
    for entry in (doc.get('sidecar'), doc.get('styleGuide')):
        if entry:
            require(digest(work / entry['file']) == entry['sha256'], 'An attached input changed; reconcile a new visit copy')
    return doc, segments, chunks


def init(work):
    work = Path(work).resolve()
    require(not any((p / '.git').exists() for p in [work, *work.parents]),
            'Keep private visit work outside the repository checkout')
    work.mkdir(parents=True, exist_ok=False)
    sc.write_new(work / 'visit.json', dict(format=FORMAT, revision=0, transcripts=[],
                 sidecar=None, styleGuide=None, batches=[], coverage={}, items=[],
                 scope={'photos': [], 'chapters': []}, receipts=[]))


def attach(work, transcript_paths=(), sidecar=None, style_guide=None):
    work = Path(work)
    doc, _, _ = load(work)
    previous = doc['revision']
    (work / 'inputs').mkdir(exist_ok=True)
    for key, path, filename in [('sidecar', sidecar, 'sidecar.json'),
                                 ('styleGuide', style_guide, 'style-guide' + (Path(style_guide).suffix if style_guide else ''))]:
        if not path:
            continue
        sha = digest(path)
        if doc[key]:
            require(doc[key]['sha256'] == sha, key + ' already attached; do not overwrite a different input')
            continue
        if key == 'sidecar':
            sc.row_map(sc.read(path)[0])
        target = work / 'inputs' / filename
        shutil.copyfile(path, target)
        doc[key] = {'file': target.relative_to(work).as_posix(), 'sha256': sha}
    for path in transcript_paths:
        sha = digest(path)
        if any(t['sha256'] == sha for t in doc['transcripts']):
            continue
        transcript = validate_transcript(sc.read(path)[0])
        require(all(c['status'] == 'transcribed' for c in transcript['chunks']),
                'Finish/resume transcription before attaching it to the visit')
        require(not any(t['sourceSha256'] == transcript['source']['sha256'] for t in doc['transcripts']),
                'The same recording is already attached with another transcript')
        tid = f't{len(doc["transcripts"]) + 1:03d}'
        target = work / 'inputs' / (tid + '.json')
        shutil.copyfile(path, target)
        doc['transcripts'].append(dict(id=tid, file=target.relative_to(work).as_posix(),
                                       sha256=sha, sourceSha256=transcript['source']['sha256']))
        batch = []
        words = 0
        for chunk in transcript['chunks']:
            values = [s for s in transcript['segments'] if s['chunkId'] == chunk['id']]
            if not values:
                values = [dict(id='empty-' + chunk['id'], text='')]
            for segment in values:
                sid = tid + ':' + segment['id']
                doc['coverage'][sid] = {'status': 'pending', 'itemIds': [], 'reason': ''}
                batch.append(sid)
                words += len(segment['text'].split())
                if words >= 1400 or len(batch) >= 60:
                    doc['batches'].append(dict(id=f'b{len(doc["batches"])+1:04d}', segments=batch,
                                               reviewed=False, contextAfter={}))
                    batch, words = [], 0
        if batch:
            doc['batches'].append(dict(id=f'b{len(doc["batches"])+1:04d}', segments=batch,
                                       reviewed=False, contextAfter={}))
    if canonical(doc) != canonical(load(work)[0]):
        save(work, doc, previous)
    return status(work)


def inspect_target(target, source=None):
    kind = target.get('kind')
    keys = {'row': {'kind', 'chapterId', 'rowId', 'field'},
            'chapter': {'kind', 'chapterId', 'field'},
            'photo_tag': {'kind', 'path', 'group', 'value', 'operation'},
            'photo_notes': {'kind', 'path'}}
    require(kind in keys and set(target) == keys[kind], 'Invalid destination target: ' + str(target))
    if kind == 'row':
        require(target['field'] in sc.WS_FIELDS, 'Unknown row destination field')
        if source:
            require((target['chapterId'], target['rowId']) in sc.row_map(source), 'Unknown destination row')
    elif kind == 'chapter':
        require(target['field'] in sc.CHAPTER_FIELDS, 'Unknown chapter destination field')
        require(target['field'] != 'frontMatterText' or target['chapterId'] == '0', 'Front matter belongs to chapter 0')
        if source:
            require(target['chapterId'] in sc.chapter_map(source), 'Unknown destination chapter')
    else:
        if source:
            require(target['path'] in source.get('photos', {}).get('photos', {}), 'Unknown photo path: ' + target['path'])
        if kind == 'photo_tag':
            require(target['group'] in sc.GROUPS and target['operation'] in ('add', 'remove'), 'Invalid tag assignment')
            if source:
                old = source['photos']['photos'][target['path']].get('tags', {}).get(target['group'], [])
                require(target['value'] in sc.options(source, target['group']) or
                        (target['operation'] == 'remove' and target['value'] in old), 'Unknown photo tag')


def validate_items(doc, segments, source=None):
    if source:
        require(set(doc['scope']['photos']) <= set(source.get('photos', {}).get('photos', {})), 'Unknown scope photo')
        require(set(doc['scope']['chapters']) <= set(sc.chapter_map(source)), 'Unknown scope chapter')
    items = {}
    destinations = {}
    for item in doc['items']:
        require(isinstance(item.get('id'), str) and item['id'] and item['id'] not in items, 'Missing/duplicate item ID')
        items[item['id']] = item
        require(item.get('kind') in KINDS and item.get('state') in STATES, 'Unknown item kind/state')
        require(isinstance(item.get('text'), str) and item['text'].strip(), 'Item needs its full meaning')
        require(item.get('sources'), 'Item needs transcript evidence')
        for ref in item['sources']:
            require(ref['segmentId'] in segments, 'Unknown evidence segment')
            require(isinstance(ref.get('quote'), str) and ref['quote'].strip() and
                    ref['quote'] in segments[ref['segmentId']]['text'], 'Evidence quote absent from transcript')
        for key in ('photos', 'chapters'):
            require(isinstance(item.get(key, []), list), key + ' must be a list')
        if source:
            require(set(item.get('photos', [])) <= set(source.get('photos', {}).get('photos', {})), 'Unknown item photo')
            require(set(item.get('chapters', [])) <= set(sc.chapter_map(source)), 'Unknown item chapter')
        if item['state'] != 'active':
            require(item.get('reason'), 'Excluded, superseded or unresolved item needs a reason')
        for dest in item.get('destinations', []):
            did = dest.get('id')
            require(isinstance(did, str) and did and did not in destinations, 'Missing/duplicate destination ID')
            require(dest.get('status') in DEST_STATES, 'Invalid destination status')
            inspect_target(dest['target'], source)
            if dest['status'] in ('excluded', 'unresolved', 'already_present'):
                require(dest.get('reason'), 'Destination needs a reason')
            target = dest['target']
            if target['kind'] in ('row', 'chapter') and not target['field'].endswith('Text'):
                require('expected' in dest, 'Record the intended assessment/flag value in the ledger')
            destinations[did] = (item, dest)
    for item in items.values():
        if item['state'] == 'superseded':
            require(item.get('replacedBy') and all(i in items and i != item['id'] for i in item['replacedBy']),
                    'Correction must identify its replacement items')
    def walk(iid, trail):
        require(iid not in trail, 'Correction cycle')
        for other in items[iid].get('replacedBy', []) if items[iid]['state'] == 'superseded' else []:
            walk(other, trail | {iid})
    for iid in items:
        walk(iid, set())
    require(set(doc['coverage']) == set(segments), 'Transcript coverage inventory changed')
    for sid, record in doc['coverage'].items():
        require(record['status'] in ('pending', 'captured', 'context', 'duplicate', 'unresolved'), 'Invalid coverage status')
        if record['status'] == 'captured':
            require(record.get('itemIds'), 'Captured segment needs item IDs')
            for iid in record['itemIds']:
                require(iid in items and any(r['segmentId'] == sid for r in items[iid]['sources']), 'Broken segment-to-item link')
        elif record['status'] != 'pending':
            require(record.get('reason'), 'Unmapped segment needs a reason')
            require(not record.get('itemIds'), 'Only captured coverage links to items')
            if record['status'] == 'duplicate':
                other = record.get('duplicateOf')
                require(other in segments and other != sid and doc['coverage'][other]['status'] in ('captured', 'context'),
                        'Overlap duplicate needs a handled original segment')
    for item in items.values():
        for ref in item['sources']:
            require(item['id'] in doc['coverage'][ref['segmentId']].get('itemIds', []), 'Evidence item missing from segment coverage')
    return items, destinations


def checkpoint(work, patch):
    work = Path(work)
    doc, segments, _ = load(work)
    require(patch.get('format') == 'autobericht-checkpoint/1', 'Unknown checkpoint format')
    require(set(patch) <= {'format', 'revision', 'batchId', 'coverage', 'items', 'updates',
                           'reviewed', 'contextAfter', 'scope'}, 'Unknown checkpoint fields')
    receipt = hashlib.sha256(canonical(patch).encode()).hexdigest()
    if receipt in doc['receipts']:
        return status(work)  # An exact retry never duplicates facts/tags/corrections.
    require(patch['revision'] == doc['revision'], 'Stale checkpoint; reload the current revision')
    previous = doc['revision']
    batch = next((b for b in doc['batches'] if b['id'] == patch.get('batchId')), None)
    if patch.get('batchId'):
        require(batch is not None, 'Unknown batch')
        index = doc['batches'].index(batch)
        require(all(b['reviewed'] for b in doc['batches'][:index]), 'Process batches in order; retain context at boundaries')
    require(not patch.get('coverage') or batch is not None, 'Coverage updates need a batch ID')
    for sid, record in patch.get('coverage', {}).items():
        require(sid in batch['segments'], 'Coverage outside the selected batch')
        doc['coverage'][sid] = record
    olditems = {i['id']: i for i in doc['items']}
    for item in patch.get('items', []):
        require(item['id'] not in olditems, 'Use an update or correction for an existing item')
        saved = copy.deepcopy(item)
        doc['items'].append(saved)
        olditems[item['id']] = saved
    for update in patch.get('updates', []):
        require(set(update) <= {'id', 'state', 'reason', 'replacedBy', 'destinations'}, 'Evidence text/identity is immutable; append a correction')
        require(update['id'] in olditems, 'Unknown item update')
        item = olditems[update['id']]
        if 'destinations' in update:
            byid = {d['id']: d for d in item.get('destinations', [])}
            for dest in update['destinations']:
                if dest['id'] in byid:
                    old = byid[dest['id']]
                    require(old['target'] == dest['target'] and old.get('expected') == dest.get('expected'),
                            'Destination meaning changed; supersede the evidence item explicitly')
                byid[dest['id']] = dest
            item['destinations'] = list(byid.values())
        item.update({k: copy.deepcopy(v) for k, v in update.items() if k not in ('id', 'destinations')})
    if batch:
        batch['reviewed'] = patch.get('reviewed', False) is True
        batch['contextAfter'] = patch.get('contextAfter', batch['contextAfter'])
        require(isinstance(batch['contextAfter'], dict), 'Context must be an object')
        if batch['reviewed']:
            require(all(doc['coverage'][s]['status'] != 'pending' for s in batch['segments']), 'Batch still has unprocessed segments')
    for key, values in patch.get('scope', {}).items():
        require(key in ('photos', 'chapters') and isinstance(values, list), 'Invalid scope')
        doc['scope'][key] = list(dict.fromkeys(doc['scope'][key] + values))
    source = sc.read(work / doc['sidecar']['file'])[0] if doc['sidecar'] else None
    validate_items(doc, segments, source)
    doc['receipts'].append(receipt)
    save(work, doc, previous)
    return status(work)


def status(work):
    doc, segments, chunks = load(work)
    items = doc['items']
    pending = [s for s, c in doc['coverage'].items() if c['status'] == 'pending']
    unresolved = [s for s, c in doc['coverage'].items() if c['status'] == 'unresolved']
    missing = [name for name, present in [('recordings/transcripts', doc['transcripts']),
               ('project Sidecar', doc['sidecar']), ('personal style guide', doc['styleGuide'])] if not present]
    photos = {p for i in items for p in i.get('photos', [])}
    chapters = {p for i in items for p in i.get('chapters', [])}
    for item in items:
        for dest in item.get('destinations', []):
            target = dest['target']
            if 'path' in target:
                photos.add(target['path'])
            if 'chapterId' in target:
                chapters.add(target['chapterId'])
    return dict(revision=doc['revision'], missingInputs=missing, segments=len(segments),
                batches=len(doc['batches']), nextBatch=next((b['id'] for b in doc['batches'] if not b['reviewed']), None),
                pendingSegments=pending, unresolvedSegments=unresolved,
                unresolvedItems=[i['id'] for i in items if i['state'] == 'unresolved'],
                activeItemsWithoutDestinations=[i['id'] for i in items if i['state'] == 'active' and not i.get('destinations')],
                pendingDestinations=[d['id'] for i in items if i['state'] == 'active'
                                     for d in i.get('destinations', []) if d['status'] == 'pending'],
                unresolvedDestinations=[d['id'] for i in items if i['state'] == 'active'
                                        for d in i.get('destinations', []) if d['status'] == 'unresolved'],
                failedRanges=[c['id'] for c in chunks if c['status'] != 'transcribed'],
                evidenceItems=len(items), photosAddressed=sorted(photos), chaptersAddressed=sorted(chapters),
                expectedPhotosNotAddressed=sorted(set(doc['scope']['photos']) - photos),
                expectedChaptersNotAddressed=sorted(set(doc['scope']['chapters']) - chapters))


def target_value(source, target, proposed):
    kind = target['kind']
    if kind == 'row':
        return sc.row_map(source)[(target['chapterId'], target['rowId'])].get('workstate', {}).get(target['field'])
    if kind == 'chapter':
        return sc.chapter_map(source)[target['chapterId']].get('meta', {}).get(target['field'])
    photo = source['photos']['photos'][target['path']]
    if kind == 'photo_tag':
        present = target['value'] in photo.get('tags', {}).get(target['group'], [])
        return present if target['operation'] == 'add' else not present
    return proposed if proposed in photo.get('notes', '') else None


def compile_plan(work, plan, allow_unresolved=False):
    work = Path(work)
    doc, segments, _ = load(work)
    progress = status(work)
    require(not progress['missingInputs'], 'Missing inputs: ' + ', '.join(progress['missingInputs']))
    require(plan.get('format') == 'autobericht-visit-plan/1' and plan.get('revision') == doc['revision'], 'Stale/unknown visit plan')
    require(plan.get('sourceSha256') == doc['sidecar']['sha256'], 'Plan targets a different Sidecar')
    require(not progress['pendingSegments'] and not progress['nextBatch'] and not progress['failedRanges'], 'Unfinished transcript coverage')
    require(not progress['expectedPhotosNotAddressed'] and not progress['expectedChaptersNotAddressed'], 'Requested photos/chapters are not all accounted for')
    require(plan.get('review', {}).get('transcriptAgainstRecord') is True and
            plan.get('review', {}).get('proseAgainstEvidenceAndStyle') is True,
            'Perform and record the transcript/record and prose/evidence/style reviews')
    source, sha = sc.read(work / doc['sidecar']['file'])
    items, destinations = validate_items(doc, segments, source)
    unresolved = list(progress['unresolvedSegments'])
    required = {}
    for item in items.values():
        if item['state'] == 'unresolved':
            unresolved.append(item['id'])
        if item['state'] != 'active':
            continue
        require(item.get('destinations'), 'Active item has no disposition/destination: ' + item['id'])
        for dest in item['destinations']:
            require(dest['status'] != 'pending', 'Unfinished destination: ' + dest['id'])
            if dest['status'] == 'unresolved':
                unresolved.append(dest['id'])
            if dest['status'] in ('apply', 'already_present'):
                required[dest['id']] = dest
    require(allow_unresolved or not unresolved, 'Unresolved evidence: ' + ', '.join(unresolved) + '; --allow-unresolved delivers a clearly partial draft')
    patch = dict(format='autobericht-editor-patch/1', sourceSha256=sha, rows=[], chapters=[], photos=[])
    rows, chapters, photos, used, addresses = {}, {}, {}, set(), set()
    for action in plan['actions']:
        ids = action['destinationIds']
        require(ids and len(ids) == len(set(ids)) and not set(ids) & used, 'Missing/duplicate action destinations')
        require(set(ids) <= set(required), 'Action refers to unresolved/excluded/superseded/unknown destination')
        target = required[ids[0]]['target']
        require(all(required[d]['target'] == target for d in ids), 'One action must have exactly one target')
        address = canonical({k: v for k, v in target.items() if k != 'operation'})
        require(address not in addresses, 'Conflicting/duplicate actions for the same target')
        addresses.add(address)
        value = action['value']
        for did in ids:
            if 'expected' in required[did]:
                require(type(value) is type(required[did]['expected']) and value == required[did]['expected'], 'Assessment/flag differs from the recorded intention')
        used.update(ids)
        kind = target['kind']
        # Validate no-op decisions before compiling; reapplying unchanged prose
        # would otherwise switch Include on or reset review/library flags.
        if any(required[d]['status'] == 'already_present' for d in ids):
            actual = target_value(source, target, value)
            require(type(actual) is type(value) and actual == value, 'Claimed already-present content is absent')
        if all(required[d]['status'] == 'already_present' for d in ids):
            continue
        if kind in ('row', 'chapter'):
            key = (target['chapterId'], target['rowId']) if kind == 'row' else target['chapterId']
            container = rows if kind == 'row' else chapters
            container.setdefault(key, {})[target['field']] = value
        else:
            change = photos.setdefault(target['path'], {'path': target['path']})
            if kind == 'photo_tag':
                require(value is True, 'Photo tag action value must be true; operation is in the target')
                key = target['group'] + ('Add' if target['operation'] == 'add' else 'Remove')
                change.setdefault(key, []).append(target['value'])
            else:
                require(isinstance(value, str), 'Photo notes addition must be text')
                old = source['photos']['photos'][target['path']].get('notes', '')
                change['notes'] = old if value in old else '\n\n'.join(s for s in (old, value) if s)
    require(used == set(required), 'Unapplied destinations: ' + ', '.join(sorted(set(required) - used)))
    patch['rows'] = [dict(chapterId=c, rowId=r, changes=v) for (c, r), v in rows.items()]
    patch['chapters'] = [dict(chapterId=c, changes=v) for c, v in chapters.items()]
    patch['photos'] = list(photos.values())
    result = sc.apply(source, patch, sha)
    for action in plan['actions']:
        did = action['destinationIds'][0]
        value = action['value']
        actual = target_value(result, required[did]['target'], value)
        require(type(actual) is type(value) and actual == value,
                'Automatic effects conflict with declared destination: ' + did + '; reconcile the explicit choice')
    checks = sc.validate(source, result)
    checks.update(readyForReview=not unresolved, unresolved=unresolved,
                  accountedDestinations=len(used), declaredScope=doc['scope'],
                  review='Semantic/style reviews declared by the assistant, not certified by this script',
                  transcriptionAccuracyTested=False)
    return result, checks


def finish(work, plan, allow_unresolved=False, verify=None):
    work = Path(work)
    expected, checks = compile_plan(work, plan, allow_unresolved)
    if verify:
        actual, _ = sc.read(verify)
        require(actual == expected, 'Output differs from reconciled plan; a change is missing or unexpected')
        return checks
    preview, diagnostics = report_preview.render(expected)
    output = work / 'delivery'
    if output.exists():
        require(sc.read(output / 'project_sidecar_draft.json')[0] == expected and
                (output / 'report_draft.md').read_text(encoding='utf-8') == preview and
                sc.read(output / 'checks.json')[0] == checks,
                'Delivery already exists with other content; retain it and use a new visit copy')
        return checks
    staged = Path(tempfile.mkdtemp(prefix='.delivery-', dir=work))
    try:
        sc.write_new(staged / 'project_sidecar_draft.json', expected)
        (staged / 'report_draft.md').write_text(preview, encoding='utf-8')
        sc.write_new(staged / 'checks.json', checks)
        sc.write_new(staged / 'preview_checks.json', diagnostics)
        sc.write_new(staged / 'plan.json', plan)
        require(sc.read(staged / 'project_sidecar_draft.json')[0] == expected, 'Saved Sidecar verification failed')
        os.rename(staged, output)
    finally:
        if staged.exists():
            shutil.rmtree(staged)
    return checks


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest='command', required=True)
    for name in ('init', 'attach'):
        p = sub.add_parser(name)
        p.add_argument('work')
        p.add_argument('--transcript', action='append', default=[])
        p.add_argument('--sidecar')
        p.add_argument('--style-guide')
    p = sub.add_parser('status'); p.add_argument('work')
    p = sub.add_parser('show'); p.add_argument('work'); p.add_argument('--batch'); p.add_argument('--photo'); p.add_argument('--chapter')
    p = sub.add_parser('checkpoint'); p.add_argument('work'); p.add_argument('patch')
    for name in ('check', 'finish', 'verify'):
        p = sub.add_parser(name); p.add_argument('work'); p.add_argument('plan')
        p.add_argument('--allow-unresolved', action='store_true')
        if name == 'verify': p.add_argument('sidecar')
    args = parser.parse_args()
    if args.command in ('init', 'attach'):
        if args.command == 'init': init(args.work)
        result = attach(args.work, args.transcript, args.sidecar, args.style_guide)
    elif args.command == 'status':
        result = status(args.work)
    elif args.command == 'checkpoint':
        result = checkpoint(args.work, sc.read(args.patch)[0])
    elif args.command == 'check':
        expected, checks = compile_plan(args.work, sc.read(args.plan)[0], args.allow_unresolved)
        preview, diagnostics = report_preview.render(expected)
        result = dict(checks=checks, previewDiagnostics=diagnostics, preview=preview)
    elif args.command in ('finish', 'verify'):
        result = finish(args.work, sc.read(args.plan)[0], args.allow_unresolved, getattr(args, 'sidecar', None))
    else:
        doc, segments, _ = load(args.work)
        if args.batch:
            batch = next(b for b in doc['batches'] if b['id'] == args.batch)
            index = doc['batches'].index(batch)
            result = dict(revision=doc['revision'], batch=batch, segments=[segments[s] for s in batch['segments']],
                          contextBefore=doc['batches'][index - 1]['contextAfter'] if index else {})
        else:
            result = dict(revision=doc['revision'], items=[i for i in doc['items'] if
                (not args.photo or args.photo in i.get('photos', []) or any(d['target'].get('path') == args.photo for d in i.get('destinations', []))) and
                (not args.chapter or args.chapter in i.get('chapters', []) or any(d['target'].get('chapterId') == args.chapter for d in i.get('destinations', [])))])
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    try:
        main()
    except (ValueError, OSError, KeyError, TypeError, StopIteration) as error:
        print('ERROR: ' + str(error), file=sys.stderr)
        sys.exit(1)
````
