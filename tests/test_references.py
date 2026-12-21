import json
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from docx import Document
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from build_docx import build
from format_docx import format_document
from validate_docx import validate


def entry(text):
    start = text.index('Journal')
    return dict(role='reference', text=text, spans=[dict(start=start, end=start + 10, italic=True)])


class ReferenceTests(unittest.TestCase):
    def setUp(self):
        (ROOT / '_local').mkdir(exist_ok=True)
        folder = TemporaryDirectory(dir=ROOT / '_local')
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)

    def prepare(self, blocks, **kwargs):
        content, src, plan, out = [self.root / name for name in
                                   ('data.json', 'src.docx', 'plan.json', 'out.docx')]
        content.write_text(json.dumps(dict(blocks=blocks)), encoding='utf8')
        build(content, src, plan, **kwargs)
        out.write_bytes(format_document(src, plan, mode='partial')[0])
        return out, json.loads(plan.read_text(encoding='utf8'))

    def test_reference_indent_matches_school_sample_in_style_and_paragraph(self):
        out, plan = self.prepare([entry('Brown, A. (2020). Test. Journal, 1(3), 2-4.')])
        doc = Document(out)
        p = doc.paragraphs[0]
        for node in [p._p, p.style.element]:
            ind = node.pPr.ind
            self.assertIsNone(ind.get(qn('w:leftChars')))
            for key, value in [('left', '420'), ('hanging', '420'), ('hangingChars', '200')]:
                self.assertEqual(ind.get(qn('w:' + key)), value)
        self.assertTrue(validate(out, plan, mode='partial')['structural_pass'])
        p._p.pPr.ind.set(qn('w:leftChars'), '200')
        doc.save(out)
        self.assertIn('INDENT', [e['rule'] for e in validate(out, plan, mode='partial')['errors']])

    def test_build_references_and_keep_italics(self):
        raw = 'Díaz, E. (2020). A ﬁnding, 1990–2000. Journal, 1(3), 2–4.'
        other = 'Brown, B. (2021). Study. Journal, 1(1), 3-7.'
        out, plan = self.prepare([dict(role='body', text=raw), entry(raw), entry(other)])
        body, first, last = Document(out).paragraphs
        self.assertEqual(body.text, raw)
        self.assertEqual(first.text, other)
        self.assertEqual(last.text, raw.replace('ﬁ', 'fi').replace('2–4', '2-4'))
        self.assertEqual(''.join(r.text for r in last.runs if r.italic), 'Journal, 1')
        self.assertTrue(validate(out, plan, mode='partial')['structural_pass'])

    def test_detect_damage_in_final_document_in_physical_order(self):
        raw = 'Brown, A. (2020). Test. Journal, 1(3), 2-4.'
        out, plan = self.prepare([entry(raw), entry(raw.replace('Brown', 'Cook'))])
        doc = Document(out)
        for r in doc.paragraphs[0].runs:
            r.text = str()
        doc.paragraphs[0].runs[0].text = 'Diaz, A. (2020). Test. 2–4. Journal, 1(3), https://doi.org/10.1234/a b'
        doc.save(out)
        plan['paragraphs'] = dict(reversed(plan['paragraphs'].items()))
        rules = {e['rule'] for e in validate(out, plan, mode='partial')['errors']}
        self.assertTrue({'REFERENCE_ORDER', 'REFERENCE_LINK', 'REFERENCE_PAGES'} <= rules, rules)

    def test_ai_review_requires_independent_text_and_each_reference(self):
        out, plan = self.prepare([entry('Brown, A. (2020). Test. Journal, 1(3), 2-4.')])
        report = validate(out, plan, mode='partial')
        review = dict(docx_sha256=report['docx_sha256'], rendered_pdf_sha256='1' * 64,
                      reviewer='test', checks=dict.fromkeys(report['pending_reviews'], True))

        def pending():
            return validate(out, plan, review=review, mode='partial')['pending_reviews']

        self.assertIn('ai_text_review', pending())
        review['ai_text_review'] = dict(summary='Read manuscript and reference list', unresolved=[], references={})
        self.assertIn('ai_text_review', pending())
        review['ai_text_review']['references']['p00000'] = 'Source p. 1, Brown 2020, Journal 1, pages 2-4'
        self.assertNotIn('ai_text_review', pending())
        review['ai_text_review']['unresolved'].append('Check year')
        self.assertIn('ai_text_review', pending())

    def test_sort_by_authors_before_year_and_keep_groups_separate(self):
        from reference_rules import prepare_references
        items = ['De Vries, S. (2019). Paper.', 'Department of Education. (2021). Work.',
                 'Ávila, B., & Wilson, J. (2017). Text.', 'Avila, B., & Cook, D. (2020). Text.',
                 'Avila, B. (2021b). The Zebra.', 'Avila, B. (2021a). A Book.',
                 '李某. (2019). 题名.', 'Ames, B. (2015). Separate list.']
        blocks = [dict(role='reference', text=t) for t in items]
        result = list(prepare_references(blocks, set()))
        self.assertEqual(result, [blocks[i] for i in (5, 4, 3, 2, 1, 0, 6, 7)])

    def test_visual_review_includes_blank_pages_and_matches_final_pdf(self):
        try:
            import fitz
        except ImportError:
            self.skipTest('PDF verification uses the optional PyMuPDF dependency')
        from render_office import render_pages
        from validate_docx import digest
        out, plan = self.prepare([dict(role='body', text='Page one')])
        pdf = self.root / 'rendered.pdf'
        with fitz.open() as document:
            document.new_page().insert_text((60, 60), 'Page one')
            document.new_page()
            document.save(str(pdf))
        self.assertEqual(render_pages(pdf), 2)
        self.assertEqual(len(list((self.root / 'pages').glob('*.png'))), 2)
        review = dict(docx_sha256=digest(out), rendered_pdf_sha256=digest(pdf), reviewer='test',
                      checks=dict(all_pages_visual=True), ai_visual_review={'1': 'Page one with text'})

        def report():
            return validate(out, plan, review=review, mode='partial', rendered_pdf=pdf)

        self.assertIn('ai_visual_review', report()['pending_reviews'])
        self.assertEqual(report()['checks']['unreviewed_pages'], [2])
        review['ai_visual_review']['2'] = 'Blank second page'
        self.assertNotIn('ai_visual_review', report()['pending_reviews'])
        review['rendered_pdf_sha256'] = '0' * 64
        self.assertIn('REVIEW_BINDING', [e['rule'] for e in report()['errors']])

    def test_pdf_targets_restore_only_unique_links(self):
        url = 'https://doi.org/10.1234/s00221-016-4728-z'
        raw = 'Ames, A. (2020). Test. Journal, 1(3), 1-2. ' + url.replace('1-0', '1 0')
        with patch('build_docx.pdf_links', return_value={url}):
            out, plan = self.prepare([entry(raw)], source_pdf=self.root / 'source.pdf')
        self.assertTrue(Document(out).paragraphs[0].text.endswith(url))
        self.assertTrue(validate(out, plan, mode='partial')['structural_pass'])
        from reference_rules import matching_link
        self.assertIsNone(matching_link(raw.split()[-2] + ' ' + raw.split()[-1], {url, url.replace('1-0', '10')}))
        self.assertIsNone(matching_link(url + ' note', {url}))
