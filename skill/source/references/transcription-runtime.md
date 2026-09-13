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
