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
