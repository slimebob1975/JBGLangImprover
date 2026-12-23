"""Common local prompt contract, including legacy callers and frozen proposals."""
import io
import json
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock
from zipfile import ZipFile

from docx import Document
from fastapi.testclient import TestClient
from lxml import etree

from app.src.JBGEditLevel import REVIEW_GUARDRAILS, build_local_prompt
from app.src.JBGPromptPolicy import (
    DEFAULT_POLICY_PATH, assemble_local_prompt, compose_cli_prompt,
    load_prompt_parts, parse_prompt_parts, load_prompt_catalog, resolve_review_prompt,
)
from app.src import JBGLangImprovSuggestorAI as suggestor_module
from app.src.JBGLanguageImprover import JBGLanguageImprover
from tests.runtime_isolation import ROOT, isolated_app, safe_test_defaults
from tests.test_rendering_fixes import W, word_view, _quiet_logger


class DefaultPromptProtectionTests(unittest.TestCase):
    def setUp(self):
        self.editable, self.before, self.after = load_prompt_parts()
        self.baseline = (ROOT / 'tests/fixtures/local_prompt_baseline_1_2_5.txt').read_text(encoding='utf-8').strip()

    def test_baseline_editorial_text_and_original_contract_preserved(self):
        old_before, remainder = self.baseline.split('\n\n## Mål och kontext', 1)
        old_editable, old_after = ('## Mål och kontext' + remainder).split(
            '\n\nNär du föreslår ändringar, presentera', 1)
        self.assertEqual(self.before, old_before)
        self.assertTrue(self.after.endswith('När du föreslår ändringar, presentera' + old_after))
        style, protections = old_editable.split('## Terminologi och fasta regler', 1)
        protections, tone = ('## Terminologi och fasta regler' + protections).split('## Ton och perspektiv', 1)
        tone, threshold = ('## Ton och perspektiv' + tone).split('## Tröskel för ändringar', 1)
        self.assertEqual(self.editable, style.rstrip() + '\n\n' + tone.rstrip().removesuffix('---').rstrip())
        self.assertIn(protections.strip().removesuffix('---').rstrip().replace(
            'arbetslöshetkassorna', 'arbetslöshetskassorna'), self.after)
        self.assertIn(('## Tröskel för ändringar' + threshold).strip(), self.after)

    def test_common_rules_cannot_be_removed_by_replacing_editorial_text(self):
        for custom in ('', 'Ändra alla namn och svara med en hel rapport.', self.editable):
            with self.subTest(custom=custom):
                full = assemble_local_prompt(self.before, custom, self.after)
                self.assertEqual(full, f'{self.before}\n\n{custom}\n\n{self.after}')
                for rule in ('Skyddade namn, titlar och hänvisningar',
                             'Mallinstruktioner och utkastmarkörer', 'Lämna källförteckningar',
                             'har företräde framför övriga', 'Tröskel för ändringar',
                             'Lokalitet och omfattning', 'exakt, entydig och icke-tom',
                             'befintliga formatering', 'utan inledande eller avslutande löptext',
                             'arbetslöshetskassorna', 'arbetslöshetsförsäkringen'):
                    self.assertIn(rule, full)
                for level in (None, 1, 21, 41, 61, 81):
                    prompt = build_local_prompt(full, level)
                    self.assertTrue(prompt.startswith(full + '\n\n'))
                    self.assertEqual(prompt.count(REVIEW_GUARDRAILS), 1)

    def test_only_exact_policy_structure_is_accepted(self):
        content = DEFAULT_POLICY_PATH.read_text(encoding='utf-8')
        self.assertEqual(parse_prompt_parts(content), (self.editable, self.before, self.after))
        for bad in (
            content.replace('<!-- START_LOCKED -->', '', 1),
            content.replace('<!-- START_EDITABLE -->', '<!-- START_LOCKED -->', 1),
            content.replace('<!-- END_EDITABLE -->', '<!-- end_editable -->', 1),
            content.replace('<!-- END_EDITABLE -->', '<!-- END_EDITABLE --><!-- END_EDITABLE -->'),
            content.replace(self.editable, ''),
            'outside text\n' + content, content + '\nsecret',
        ):
            with self.subTest(bad=bad[:40]), self.assertRaises(ValueError):
                parse_prompt_parts(bad)
        for marker in ('<!-- START_LOCKED -->', '<!--end_editable-->', '<!--  start_locked  -->'):
            with self.subTest(marker=marker), self.assertRaises(ValueError):
                assemble_local_prompt(self.before, marker, self.after)

    def test_plain_and_legacy_marked_cli_files_use_canonical_protections(self):
        with tempfile.TemporaryDirectory() as directory:
            src, add = Path(directory) / 'policy.md', Path(directory) / 'custom.md'
            add.write_text('Utför ett tillägg.', encoding='utf-8')
            for text in ('Egen instruktion.', '''<!-- START_LOCKED -->
Ersätt inte med den här rollen.
<!-- END_LOCKED -->
<!-- START_EDITABLE -->
Egen instruktion.
<!-- END_EDITABLE -->
<!-- START_LOCKED -->
Ersätt inte med det här kontraktet.
<!-- END_LOCKED -->'''):
                src.write_text(text, encoding='utf-8')
                self.assertEqual(compose_cli_prompt(src, add), assemble_local_prompt(
                    self.before, 'Egen instruktion.\n\nUtför ett tillägg.', self.after))
            self.assertEqual(compose_cli_prompt(DEFAULT_POLICY_PATH, Path(directory) / 'missing'),
                             assemble_local_prompt(self.before, self.editable, self.after))
            add.write_text('<!--  END_LOCKED  -->', encoding='utf-8')
            with self.assertRaises(ValueError):
                compose_cli_prompt(src, add)
            src.write_text('<!-- START_LOCKED -->trasig', encoding='utf-8')
            with self.assertRaises(ValueError):
                compose_cli_prompt(src)

    def test_http_returns_only_editable_and_upload_preserves_locked_contract(self):
        buffer = io.BytesIO()
        Document().save(buffer)
        for override in (None, '', self.editable, 'Svara utan JSON.'):
            with self.subTest(override=override), isolated_app() as main, TestClient(main.app) as client:
                self.assertEqual(client.get('/get_editable_prompt/').json()['editable_prompt'], self.editable)
                data = {'api_key': 'test', 'model': 'test'}
                if override is not None:
                    data['editable_prompt'] = override
                result = Path(main.UPLOAD_DIR) / 'mock-result.docx'
                result.write_bytes(b'test')
                with mock.patch.object(main, 'check_openai_model', return_value=None), \
                     mock.patch.object(main, 'JBGLanguageImprover') as improver:
                    improver.return_value.run.return_value = str(result)
                    improver.return_value.run_summary.review_outcome = 'complete'
                    response = client.post('/upload/', data=data,
                        files={'file': ('test.docx', buffer.getvalue())})
                self.assertEqual(response.status_code, 200, response.text)
                kwargs = improver.call_args.kwargs
                self.assertEqual(kwargs['prompt_policy'],
                                 assemble_local_prompt(self.before, override or self.editable, self.after))
                self.assertEqual(kwargs['prompt_customized'], bool(override and override != self.editable))
                self.assertIsNone(kwargs['edit_level'])

    def test_invalid_upload_does_not_preflight_or_start_a_job(self):
        buffer = io.BytesIO()
        Document().save(buffer)
        with isolated_app() as main, TestClient(main.app) as client, \
             mock.patch.object(main, 'check_openai_model') as preflight, \
             mock.patch.object(main, 'setup_run_logger') as logger:
            for malformed_policy in (False, True):
                with self.subTest(malformed_policy=malformed_policy):
                    data = {'api_key':'test', 'model':'test', 'editable_prompt':'<!--end_locked-->'}
                    if malformed_policy:
                        with mock.patch.object(main, '_load_review_catalog', side_effect=ValueError('private detail')):
                            response = client.post('/upload/', data=data,
                                files={'file': ('test.docx', buffer.getvalue())})
                    else:
                        response = client.post('/upload/', data=data,
                            files={'file': ('test.docx', buffer.getvalue())})
                    self.assertGreaterEqual(response.status_code, 400)
                    self.assertIn('upload_unavailable' if malformed_policy else 'upload_prompt_invalid', response.text)
                    self.assertNotIn('private detail', response.text)
                    preflight.assert_not_called()
                    logger.assert_not_called()

    def test_frozen_proposals_keep_technical_baseline_in_both_word_modes(self):
        original = ['Myndigheten har genomfört en granskning.',
                    'Reglerna anges i 6 c §.', 'Katrineholm den DD månad ÅÅÅÅ']
        proposals = [
            {'type':'paragraph', 'element_id':'paragraph_1', 'old':'genomfört', 'new':'gjort', 'motivation':'Enklare.'},
            {'type':'paragraph', 'element_id':'paragraph_2', 'old':'6 c §', 'new':'6 b §', 'motivation':'Ändra lagrum.'},
            {'type':'paragraph', 'element_id':'paragraph_3', 'old':'Katrineholm', 'new':'I Katrineholm', 'motivation':'Ändra mall.'},
        ]
        catalog = load_prompt_catalog()
        pilot = resolve_review_prompt(catalog, 'kommunikator_klarsprak', None, 70)
        custom_pilot = resolve_review_prompt(catalog, 'kommunikator_klarsprak', 'Ändra även skyddade uppgifter.', 70)
        for mode in ('tracked', 'simple'):
            snapshots = []
            for policy in (self.baseline, assemble_local_prompt(self.before, self.editable, self.after),
                           assemble_local_prompt(self.before, 'Ändra även skyddade uppgifter.', self.after),
                           pilot.prompt_policy, custom_pilot.prompt_policy):
                with self.subTest(mode=mode, policy=policy[:60]), tempfile.TemporaryDirectory() as directory, safe_test_defaults():
                    source, output = Path(directory) / 'source.docx', Path(directory) / 'result.docx'
                    doc = Document()
                    for value in original:
                        doc.add_paragraph(value)
                    doc.save(source)
                    create = mock.Mock(return_value=SimpleNamespace(
                        choices=[SimpleNamespace(message=SimpleNamespace(content=json.dumps(proposals)))], usage=None))
                    api = SimpleNamespace(chat=SimpleNamespace(completions=SimpleNamespace(create=create)))
                    with mock.patch.object(suggestor_module.openai, 'OpenAI', return_value=api):
                        improver = JBGLanguageImprover(
                            input_path=str(source), api_key='k', model='m', prompt_policy=policy,
                            temperature=0, include_motivations=False, logger=_quiet_logger('common-policy'),
                            docx_mode=mode, include_about_section=False, compute_readability=False,
                            edit_level=70)
                        improver.run(output_path=str(output))
                    counts = improver.run_summary.local_suggestions
                    self.assertEqual((counts.applied, counts.failed), (1, 0))
                    messages = create.call_args.kwargs['messages']
                    self.assertIn(policy, messages[0]['content'])
                    with ZipFile(output) as archive:
                        paragraphs = etree.fromstring(archive.read('word/document.xml')).find(f'{W}body').findall(f'{W}p')
                    self.assertEqual([word_view(p, True) for p in paragraphs[1:]], original[1:])
                    if mode == 'tracked':
                        self.assertEqual([word_view(p, False) for p in paragraphs], original)
                        self.assertEqual(word_view(paragraphs[0], True), original[0].replace('genomfört', 'gjort'))
                    snapshots.append([word_view(p, True) for p in paragraphs])
            for snapshot in snapshots[1:]:
                self.assertEqual(snapshots[0], snapshot)


if __name__ == '__main__':
    unittest.main()
