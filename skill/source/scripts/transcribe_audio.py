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
