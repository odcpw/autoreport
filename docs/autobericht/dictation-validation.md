# Validation

## Structured dictation pipeline — 13 September 2026

The repository and fallback ZIP now carry the same executable transcription and
visit-reconciliation helpers. These checks cover processing behaviour, not speech
recognition or the author's approval of generated prose.

- 27 source helper tests pass. A synthetic transcript accounts for 250 photos,
  three tag assignments per photo, all synthetic chapter destinations, chapter
  positives and introduction, a cross-chapter interview point and a late correction.
- The same suite runs from the extracted ZIP outside the checkout: 26 pass and the
  actual-app test is skipped because the app is deliberately absent. The packaged
  skill passes structural validation. Source/ZIP contents are checked by the builder.
- Omitting one tag or one secondary chapter binding fails reconciliation. Missing
  transcript batches, stale plans/checkpoints, changed attached inputs, invalid
  identities, unsupported source quotes and correction cycles are rejected.
  Unresolved evidence blocks normal delivery; an explicitly partial delivery is
  marked as such. Exact retries do not duplicate work.
- A missing Sidecar/style guide can be attached after evidence capture. Already
  present content is checked without changing existing Include/Done choices. Final
  values are checked after automatic tag activation, so an implicit inclusion
  change cannot override a declared preservation choice unnoticed.
  The CLI prepares and verifies delivery when called from another working folder.
- Actual application normalisation passes on German, French and Italian Sidecars
  built from the current bundled structures. Reconciled row text, levels, Include/
  Done flags, chapter positives/front matter and photo metadata survive the check.
  The originals and unrelated branches stay intact. This checks existing Sidecar
  behaviour; it does not certify every seed recommendation's library import mapping.
- An interrupted transcription job resumes the unfinished chunks while preserving
  completed raw output and original timing. That test uses a generated tone and
  an injected test engine, not real speech. The native timestamped-JSON import path
  also runs without a speech model. German/French/Swiss German recognition quality
  and model installation in the intended Work workspace still need a real recording.

The scripts prove neither that the recogniser heard every word nor that the
assistant extracted every meaning. The skill therefore requires a full transcript
versus evidence-record sweep and a separate prose versus evidence/style review.
The report remains a draft for professional review, with Done left unticked.


## Authoring workflow — 9 September 2026

- Skill structure passed the skill-creator validator, both from source and from the extracted skill ZIP.
- All 12 portable helper tests passed from source and from the extracted ZIP. The six new preview checks cover exact draft wording with Done false, process-language diagnostics kept separately, inclusion flags, observation order and explicit chapter-content omissions, refusal to substitute missing case text with library defaults, and source/output preservation.
- The distribution builder verified every archived resource against the source. The portable Markdown document and skill ZIP were rebuilt together; their hashes are recorded in `program/build/skill-manifest.json`.
- CI now runs the helper tests as well as checking that generated distribution files match the skill source.
- Two independent synthetic report tasks exercised contrasting confirmed profiles: French first-person recommendations and German impersonal recommendations. Both retained useful library detail, applied later corrections, separated software feedback and unresolved questions, preserved scores/source branches and produced previews matching the Sidecar fields.
- Review of the first French run caught an unsupported generic diagnosis: overdue actions had become a claim of missing follow-up. The authoring rule and synthetic example were corrected, then the same input was rerun in a fresh context. The new finding stated only the supported delay and kept the positive photo correction without a recommendation. This is a bounded regression exercise, not a percentage of style fidelity.
- Native app normalisation was also exercised on the initial synthetic inputs/outputs. It changed an untouched fixture row's automatic score and filled missing defaults even for the original input. The checks reported that limitation separately and did not write those changes into the returned Sidecars. This was not a successful full import/export certification.

These checks establish file behaviour and package consistency. They do not certify an author's style, factual accuracy, photo rendering or interactive Word export. The authoring workflow therefore also requires a semantic review of every changed client-facing passage against the supplied author evidence.

## Earlier integration baseline — 6 September 2026

- Skill structure: passed the skill-creator validator.
- Six helper tests passed: sidecar preservation and review state; rejected stale hashes/unknown fields/invalid levels or tags; explicit Done and output-overwrite protection; reviewed library additions and duplicate handling; Word table/hyperlink extraction; audio splitting with time offsets and original-file preservation.
- Actual AutoBericht code at revision `6d6e32b5f9533103e006512514f42ca0776142e7`: the author's rebuilt v3 library passed schema validation, LibraryMaker normalisation, project construction and recommendation coverage. That personal library was a local validation input only and is not distributed here.
- A synthetic edited sidecar built using the app was normalised through the real modules: 351 non-section rows checked, customer data and the checked workstate fields preserved; observation/summary scores remained null and photo metadata stayed unchanged. Separate copy-preservation checks cover unrelated fields.
- Negative coverage check: the repo's original French seed has 11 recommendation entries under sub-item IDs whose exact text does not reach a constructed project. The checker reports these and exits unsuccessfully. This is the app's collapsed-question lookup behaviour; it did not affect the rebuilt v3 library. No app or seed changes were made.

These are programmatic checks, not an interactive browser import/export test. The audio test used a short synthetic sound to verify splitting, not speech-recognition accuracy. No real MP3-to-final-sidecar run or colleague ChatGPT installation has been tested yet. The next practical test is to provide the permitted recording, Sidecar with its embedded library, and style guide while photos remain on the work computer in the intended session, try the full recording, then chunk if required and compare the resulting draft with the consultant's review.

The package contains no personal report corpus, client sidecar, author's library or private author profile. All examples are synthetic. The shared source is versioned in the repository; private validation inputs are excluded. The photo boundary and multilingual runtime instructions are documentation changes; actual German/French/Swiss German recognition remains to be tested with speech.
