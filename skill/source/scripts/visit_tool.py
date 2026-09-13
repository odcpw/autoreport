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
