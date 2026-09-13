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
