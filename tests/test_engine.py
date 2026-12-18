"""Behavioral tests use isolated artifacts under the skill's _local directory."""
import hashlib
import json
import os
import shutil
import sys
import unittest
from unittest import mock
import uuid
import zipfile
import struct
import zlib
from pathlib import Path
from types import SimpleNamespace
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from docx_common import NS, paragraph_text, paragraphs, read_docx, sha256_file
from format_docx import format_document, preserve_unformatted, clean_footer, prepare_sections
from inventory_docx import inventory
from validate_docx import validate
from build_docx import build
import update_skill
from update_skill import version_tuple
from site_check import validate_credentials
from make_cover import extract_logo, make_blocks
from render_office import pad_before_body, restore_media_bytes
from ensure_sources import ensure_sources


def create_fixture(folder, full=False, form=False, declarations=False):
    d = Document()
    role_by_text = {}

    def p(text, role):
        para = d.add_paragraph(text)
        role_by_text[text] = role
        return para

    if full:
        p("论文格式示例", "cover_title")
        p("姓名：示例作者", "cover_meta")
        p("2026年10月", "cover_date")
        if declarations:
            p("北京师范大学本科生毕业论文（设计）诚信承诺书", "integrity_statement")
            p("声明正文仅用于测试分页保护。", "cover_other")
            p("北京师范大学本科生毕业论文（设计）使用授权书", "authorization_statement")
        p("论文格式示例中文题目", "abstract_title_cn")
        p("摘  要", "abstract_label_cn")
        p("本段仅为排版验证用文本，不代表真实研究。", "abstract_body_cn")
        p("关键词：排版，验证，心理学", "keywords_cn")
        p("A Formatting Example", "abstract_title_en")
        p("ABSTRACT", "abstract_label_en")
        p("This text is a formatting fixture for testing document preservation.", "abstract_body_en")
        p("KEY WORDS: Formatting, Validation, Psychology", "keywords_en")
        p("目  录", "toc_title")
        toc = d.add_paragraph()
        role_by_text[""] = "toc1"
        r = toc.add_run()
        begin = OxmlElement("w:fldChar"); begin.set(qn("w:fldCharType"), "begin")
        ins = OxmlElement("w:instrText"); ins.text = ' TOC \\o "1-3" \\h \\z \\u '
        separate = OxmlElement("w:fldChar"); separate.set(qn("w:fldCharType"), "separate")
        end = OxmlElement("w:fldChar"); end.set(qn("w:fldCharType"), "end")
        for node in (begin, ins, separate, end): r._r.append(node)
    p("1  前言", "heading1")
    body = p("需要保留原文及统计结果：M = 12.34，SD = 3.45。", "body")
    body.clear()
    body.add_run("需要保留原文及统计结果：")
    body.add_run("M").italic = True
    body.add_run(" = 12.34，")
    body.add_run("SD").italic = True
    body.add_run(" = 3.45。")
    # Symbol runs are invisible to python-docx paragraph.text; they must survive.
    sym = OxmlElement("w:sym"); sym.set(qn("w:font"), "Symbol"); sym.set(qn("w:char"), "00B1")
    body.add_run()._r.append(sym)
    p("1.1 研究方法", "heading2")
    p("普通正文含中文、English，以及数字2026。", "body")
    math = d.add_paragraph()
    om = OxmlElement("m:oMath")
    mr = OxmlElement("m:r"); mt = OxmlElement("m:t"); mt.text = "x²"
    mr.append(mt); om.append(mr); math._p.append(om)
    role_by_text["x²"] = "formula"
    image_path = folder / "fixture.png"
    def chunk(kind, data):
        return struct.pack('!I', len(data)) + kind + data + struct.pack('!I', zlib.crc32(kind + data) & 0xffffffff)
    image_path.write_bytes(b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('!2I5B',160,100,8,2,0,0,0))
                           + chunk(b'IDAT', zlib.compress((b'\x00' + b'\xff' * 480) * 100)) + chunk(b'IEND', b''))
    image = d.add_paragraph(); image.add_run().add_picture(str(image_path), width=Cm(2))
    p("图1 排版测试图", "figure_caption")
    p("表1 格式测试数据", "table_caption")
    table = d.add_table(rows=3, cols=2)
    for row, values in zip(table.rows, (("变量", "结果"), ("均值", "12.34"), ("标准差", "3.45"))):
        for cell, value in zip(row.cells, values): cell.text = value
    p("注：* p < 0.05，** p < 0.01。", "table_note")
    p("参考文献", "reference_heading")
    ref_text = "示例作者. (2021). 排版演示. 示例期刊, 12(1), 1-2."
    p(ref_text, "reference")
    if full:
        p("附录  A", "appendix_heading_single")
        p("本附录仅用于测试格式。", "appendix_body")
        p("致  谢", "ack_heading")
        p("感谢参与排版测试的同学。", "ack_body")
    path = folder / "input.docx"; d.save(path)
    parts = read_docx(path); root = etree.fromstring(parts["word/document.xml"])
    plan = {"profile": "bnu-psychology-2021", "input_sha256": sha256_file(path), "paragraphs": {}, "tables": {"t00000": {"kind": "form" if form else "data", "header_rows": 1}}}
    for i, para in enumerate(paragraphs(root)):
        text = paragraph_text(para)
        inside = next(para.iterancestors(qn("w:tc")), None) is not None
        role = "table_cell" if inside else role_by_text.get(text)
        if para.findall(".//w:drawing", NS): role = "image"
        if role:
            plan["paragraphs"]["p{:05d}".format(i)] = {"role": role}
        if role == 'table_note':
            import re
            plan['paragraphs']['p{:05d}'.format(i)]['spans'] = [
                {'start': m.start(), 'end': m.end(), 'italic': True}
                for m in re.finditer(r'p(?=\s*<)', text)]
    rid = next(pid for pid, item in plan["paragraphs"].items() if item["role"] == "reference")
    start = ref_text.index("示例期刊")
    plan["paragraphs"][rid]["spans"] = [{"start": start, "end": start + len("示例期刊, 12"), "italic": True}]
    pp = folder / "plan.json"; pp.write_text(json.dumps(plan, ensure_ascii=False), encoding="utf-8")
    return path, pp, plan


class EngineTests(unittest.TestCase):
    def setUp(self):
        self.folder = ROOT / "_local/tests" / uuid.uuid4().hex
        self.folder.mkdir(parents=True)
        self.addCleanup(shutil.rmtree, self.folder, ignore_errors=True)

    def formatted(self, full=False, form=False, declarations=False):
        src, plan_path, plan = create_fixture(self.folder, full, form, declarations)
        data, changes = format_document(src, plan_path)
        out = self.folder / "formatted.docx"; out.write_bytes(data)
        return src, out, plan, changes

    def test_text_math_image_symbol_and_significance_stars_survive(self):
        src, out, plan, changes = self.formatted()
        self.assertTrue(changes["content_preserved"])
        self.assertTrue(changes["unchanged_parts_byte_identical"])
        report = validate(out, plan, src, mode="partial")
        self.assertTrue(report["structural_pass"], report["errors"])
        self.assertFalse(report["ready_to_submit"])
        self.assertIn("** p < 0.01", Document(out).paragraphs[-3].text)

    def test_three_line_table_checker_detects_cell_border_overrides(self):
        src, out, plan, _ = self.formatted()
        for name, row, edge, width, expected_pass in (
            ('thin_top', 0, 'top', '4', False),
            ('thin_bottom', 2, 'bottom', '4', False),
            ('thick_header_from_data_row', 1, 'top', '8', False),
            ('matching_header_from_data_row', 1, 'top', '4', True),
            ('extra_horizontal', 1, 'bottom', '4', False),
            ('extra_vertical', 1, 'right', '8', False),
            ('extra_diagonal', 2, 'tl2br', '8', False),
        ):
            with self.subTest(case=name):
                parts = read_docx(out)
                root = etree.fromstring(parts['word/document.xml'])
                rows = root.findall('.//w:tbl/w:tr', NS)
                border = rows[row].find('w:tc/w:tcPr/w:tcBorders/w:' + edge, NS)
                border.set(qn('w:val'), 'single')
                border.set(qn('w:sz'), width)
                parts['word/document.xml'] = etree.tostring(root)
                variant = self.folder / (name + '.docx')
                with zipfile.ZipFile(variant, 'x') as package:
                    for part, data in parts.items():
                        package.writestr(part, data)
                report = validate(variant, plan, src, mode='partial')
                self.assertEqual(report['structural_pass'], expected_pass, report['errors'])
                if not expected_pass:
                    lines = [error for error in report['errors'] if error['rule'] == 'TABLE_LINE']
                    self.assertEqual([error['location'] for error in lines], [f't00000:r{row + 1}c1'])

    def test_three_line_table_clears_conflicting_row_and_cell_properties(self):
        src, out, plan, _ = self.formatted()
        doc = Document(out)
        table = doc.tables[0]._tbl
        row = table.find('w:tr', NS)
        exception = etree.Element(qn('w:tblPrEx'))
        row.insert(0, exception)
        etree.SubElement(exception, qn('w:shd')).set(qn('w:fill'), 'EEEEEE')
        for parent in (table.find('w:tblPr', NS), exception, row.find('w:trPr', NS)):
            etree.SubElement(parent, qn('w:tblCellSpacing')).set(qn('w:w'), '20')
        for parent, name in ((exception, 'w:tblBorders'), (table.find('w:tblPr', NS), 'w:tblBorders'),
                             (row.find('w:tc/w:tcPr', NS), 'w:tcBorders')):
            border = etree.SubElement(etree.SubElement(parent, qn(name)), qn('w:bottom'))
            border.set(qn('w:val'), 'single')
            border.set(qn('w:sz'), '12')
        dirty = self.folder / 'conflicts.docx'
        doc.save(dirty)
        errors = validate(dirty, plan, src, mode='partial')['errors']
        locations = {e['location'] for e in errors if e['rule'] == 'TABLE_LINE'}
        self.assertTrue({'t00000', 't00000:r1', 't00000:r1c1'} <= locations, errors)
        # Use the unformatted source for the repair pass.
        original = Document(src)
        original.tables[0]._tbl.getparent().replace(original.tables[0]._tbl, table)
        for marker in table.xpath('.//w:bookmarkStart | .//w:bookmarkEnd'):
            marker.getparent().remove(marker)
        dirty = self.folder / 'before-repair.docx'
        original.save(dirty)
        plan['input_sha256'] = sha256_file(dirty)
        pp = self.folder / 'conflicts.json'
        pp.write_text(json.dumps(plan), encoding='utf-8')
        fixed = self.folder / 'repaired.docx'
        fixed.write_bytes(format_document(dirty, pp)[0])
        result = validate(fixed, plan, dirty, mode='partial')
        self.assertTrue(result['structural_pass'], result['errors'])
        table = Document(fixed).tables[0]._tbl
        self.assertIsNotNone(table.find('w:tr/w:tblPrEx/w:shd', NS))
        self.assertIsNone(table.find('w:tr/w:tblPrEx/w:tblBorders', NS))
        self.assertEqual(len(table.findall('w:tblPr/w:tblBorders', NS)), 1)
        self.assertEqual(table.findall('.//w:tblCellSpacing', NS), [])

    def test_wps_can_repeat_table_borders_on_rows_but_not_change_widths(self):
        src, out, plan, _ = self.formatted()
        doc = Document(out)
        table = doc.tables[0]._tbl
        exception = etree.Element(qn('w:tblPrEx'))
        table.findall('w:tr', NS)[1].insert(0, exception)
        borders = etree.fromstring(etree.tostring(table.find('w:tblPr/w:tblBorders', NS)))
        exception.append(borders)
        path = self.folder / 'wps.docx'
        doc.save(path)
        report = validate(path, plan, src, mode='partial')
        self.assertTrue(report['structural_pass'], report['errors'])
        borders.find('w:bottom', NS).set(qn('w:sz'), '12')
        path = self.folder / 'wps-conflict.docx'
        doc.save(path)
        report = validate(path, plan, src, mode='partial')
        self.assertEqual([e['location'] for e in report['errors'] if e['rule'] == 'TABLE_LINE'],
                         ['t00000:r2'])

    def test_three_line_table_requires_a_body_row(self):
        src, out, plan, _ = self.formatted()
        plan['tables']['t00000']['header_rows'] = 3
        pp = self.folder / 'only-headers.json'
        pp.write_text(json.dumps(plan), encoding='utf-8')
        with self.assertRaisesRegex(ValueError, 'header_rows'):
            format_document(src, pp)
        report = validate(out, plan, src, mode='partial')
        self.assertIn('TABLE_HEADER', {e['rule'] for e in report['errors']})

    def test_three_line_table_rejects_zero_spacing_and_missing_shared_rule(self):
        src, out, plan, _ = self.formatted()
        doc = Document(out)
        table = doc.tables[0]._tbl
        spacing = etree.SubElement(table.find('w:tblPr', NS), qn('w:tblCellSpacing'))
        spacing.set(qn('w:type'), 'dxa')
        spacing.set(qn('w:w'), '0')
        first_data = table.findall('w:tr', NS)[1]
        first_data.find('w:tc/w:tcPr/w:tcBorders/w:top', NS).set(qn('w:val'), 'nil')
        path = self.folder / 'shared.docx'
        doc.save(path)
        errors = validate(path, plan, src, mode='partial')['errors']
        self.assertEqual({e['location'] for e in errors if e['rule'] == 'TABLE_LINE'},
                         {'t00000', 't00000:r2c1'})

    def test_three_line_table_formats_content_control_rows_and_cells(self):
        src, plan_path, plan = create_fixture(self.folder)
        parts = read_docx(src)
        root = etree.fromstring(parts['word/document.xml'])

        def wrap_in_content_control(node):
            wrapper = etree.Element(qn('w:sdt'))
            etree.SubElement(wrapper, qn('w:sdtPr'))
            content = etree.SubElement(wrapper, qn('w:sdtContent'))
            node.getparent().replace(node, wrapper)
            content.append(node)

        for ri, row in enumerate(root.findall('.//w:tbl/w:tr', NS)):
            for cell in row.findall('w:tc', NS):
                borders = etree.SubElement(cell.find('w:tcPr', NS), qn('w:tcBorders'))
                side = 'top' if ri == 0 else 'bottom'
                edge = etree.SubElement(borders, qn('w:' + side))
                edge.set(qn('w:val'), 'single')
                edge.set(qn('w:sz'), '8')
                wrap_in_content_control(cell)
            wrap_in_content_control(row)
        parts['word/document.xml'] = etree.tostring(root)
        wrapped = self.folder / 'wrapped.docx'
        with zipfile.ZipFile(wrapped, 'x') as package:
            for name, content in parts.items():
                package.writestr(name, content)
        plan['tables']['t00000']['header_rows'] = 2
        plan['input_sha256'] = sha256_file(wrapped)
        plan_path.write_text(json.dumps(plan, ensure_ascii=False), encoding='utf-8')

        data, changes = format_document(wrapped, plan_path)
        self.assertTrue(changes['content_preserved'])
        inventory_table = inventory(wrapped)['tables'][0]
        self.assertEqual((inventory_table['rows'], inventory_table['max_cells']), (3, 2))
        out = self.folder / 'wrapped-formatted.docx'
        out.write_bytes(data)
        result = etree.fromstring(read_docx(out)['word/document.xml'])
        rows = result.findall('.//w:tbl/w:sdt/w:sdtContent/w:tr', NS)
        self.assertEqual(len(rows), 3)
        tops = rows[2].findall('w:sdt/w:sdtContent/w:tc/w:tcPr/w:tcBorders/w:top', NS)
        self.assertEqual([(edge.get(qn('w:val')), edge.get(qn('w:sz'))) for edge in tops],
                         [('single', '4')] * 2)
        for row, (side, width) in zip(rows, (('top', '8'), ('bottom', '4'), ('bottom', '8'))):
            edges = row.findall('w:sdt/w:sdtContent/w:tc/w:tcPr/w:tcBorders/w:' + side, NS)
            self.assertEqual([(edge.get(qn('w:val')), edge.get(qn('w:sz'))) for edge in edges],
                             [('single', width)] * 2)
        report = validate(out, plan, wrapped, mode='partial')
        self.assertTrue(report['structural_pass'], report['errors'])

    def test_quotes_are_curly_with_context_specific_fonts(self):
        src, pp, plan = create_fixture(self.folder, full=True)
        parts = read_docx(src)
        root = etree.fromstring(parts["word/document.xml"])
        paragraph = next(p for p in paragraphs(root) if paragraph_text(p) == "普通正文含中文、English，以及数字2026。")
        paragraph.find(".//w:t", NS).text = "中文\"引用\"与English \"quoted\"和don't。"
        parts["word/document.xml"] = etree.tostring(root)
        with zipfile.ZipFile(src, "w") as package:
            for name, data in parts.items():
                package.writestr(name, data)
        plan["input_sha256"] = sha256_file(src)
        pp.write_text(json.dumps(plan, ensure_ascii=False), encoding="utf-8")
        data, changes = format_document(src, pp)
        out = self.folder / "curly-quotes.docx"
        out.write_bytes(data)
        self.assertEqual(changes["quote_changes"]["converted_double"], 4)
        self.assertEqual(changes["quote_changes"]["converted_single"], 1)
        self.assertEqual(changes["quote_changes"]["cn_quotes"], 2)
        self.assertEqual(changes["quote_changes"]["en_quotes"], 3)
        result = etree.fromstring(read_docx(out)["word/document.xml"])
        paragraph = next(p for p in paragraphs(result) if "中文“引用”" in paragraph_text(p))
        self.assertEqual(paragraph_text(paragraph), "中文“引用”与English “quoted”和don’t。")
        spaced_text = next(t for t in paragraph.findall(".//w:t", NS) if t.text == "与English ")
        self.assertEqual(spaced_text.get("{http://www.w3.org/XML/1998/namespace}space"), "preserve")
        quote_runs = [r for r in paragraph.findall("w:r", NS)
                      if "".join(r.xpath("./w:t/text()", namespaces=NS)) in ("“", "”", "’")]
        self.assertEqual(len(quote_runs), 5)
        for index, run in enumerate(quote_runs):
            fonts = run.find("w:rPr/w:rFonts", NS)
            expected = "宋体" if index < 2 else "Times New Roman"
            for key in ("ascii", "hAnsi", "eastAsia"):
                self.assertEqual(fonts.get(qn("w:" + key)), expected)
        instructions = "".join(result.xpath(".//w:instrText/text()", namespaces=NS))
        self.assertIn('"1-3"', instructions)
        report = validate(out, plan, src)
        self.assertTrue(report["structural_pass"], report["errors"])
        self.assertTrue(report["checks"]["content_preserved"])
        self.assertTrue(report["checks"]["quotes_curly_and_fonts"])
        damaged_parts = read_docx(out)
        damaged_root = etree.fromstring(damaged_parts["word/document.xml"])
        damaged_paragraph = next(p for p in paragraphs(damaged_root) if "中文“引用”" in paragraph_text(p))
        damaged_paragraph.find(".//w:t", NS).text = '中文"引用”与English “quoted”和don’t。'
        damaged_parts["word/document.xml"] = etree.tostring(damaged_root)
        damaged = self.folder / "straight-quote.docx"
        with zipfile.ZipFile(damaged, "w") as package:
            for name, content in damaged_parts.items():
                package.writestr(name, content)
        damaged_report = validate(damaged, plan, src)
        self.assertIn("QUOTE_STRAIGHT", {item["rule"] for item in damaged_report["errors"]})

    def test_missing_major_components_have_kind_reminders(self):
        src, out, plan, changes = self.formatted()
        reminders = changes["component_reminders"]
        labels = {item["component"] for item in reminders}
        self.assertIn("中文摘要", labels)
        self.assertIn("致谢", labels)
        self.assertNotIn("附录", labels)
        self.assertTrue(all("请" in item["message"] or "记得" in item["message"] for item in reminders))
        _, partial_changes = format_document(src, self.folder / "plan.json", mode="partial")
        self.assertEqual(partial_changes["component_reminders"], [])

    def test_complete_thesis_structure_passes_but_requires_render(self):
        src, out, plan, changes = self.formatted(full=True)
        report = validate(out, plan, src)
        self.assertTrue(report["structural_pass"], report["errors"])
        self.assertFalse(report["ready_to_submit"])
        self.assertIn("physical_odd_pages", report["pending_reviews"])
        settings = read_docx(out)['word/settings.xml']
        self.assertIn(b'doNotCompressPictures', settings)

    def test_declarations_and_unformatted_copy_are_preserved(self):
        src, out, plan, _ = self.formatted(full=True, declarations=True)
        preserved = preserve_unformatted(src, self.folder / 'formatted-output.docx')
        self.assertEqual(preserved.read_bytes(), src.read_bytes())
        second = preserve_unformatted(src, self.folder / 'formatted-output.docx')
        self.assertNotEqual(preserved, second)
        report = validate(out, plan, src)
        self.assertTrue(report['structural_pass'], report['errors'])
        parts = read_docx(out)
        root = etree.fromstring(parts['word/document.xml'])
        authorization = next(p for p in paragraphs(root) if paragraph_text(p) == '北京师范大学本科生毕业论文（设计）使用授权书')
        prop = authorization.find('w:pPr', NS)
        if prop is None:
            prop = OxmlElement('w:pPr')
            authorization.insert(0, prop)
        prop.append(OxmlElement('w:pageBreakBefore'))
        damaged = self.folder / 'split-declarations.docx'
        parts['word/document.xml'] = etree.tostring(root)
        with zipfile.ZipFile(damaged, 'w') as z:
            for name, data in parts.items():
                z.writestr(name, data)
        report = validate(damaged, plan, src)
        self.assertIn('DECLARATION_SPLIT', {e['rule'] for e in report['errors']}, report['errors'])

    def test_front_layout_survives_misclassified_cover_role(self):
        src, pp, plan = create_fixture(self.folder, full=True)
        parts = read_docx(src)
        root = etree.fromstring(parts['word/document.xml'])
        cover = next(p for p in paragraphs(root) if paragraph_text(p) == '姓名：示例作者')
        prop = OxmlElement('w:pPr')
        spacing = OxmlElement('w:spacing')
        spacing.set(qn('w:line'), '321')
        spacing.set(qn('w:lineRule'), 'exact')
        prop.append(spacing)
        cover.insert(0, prop)
        run_prop = OxmlElement('w:rPr')
        size = OxmlElement('w:sz')
        size.set(qn('w:val'), '26')
        run_prop.append(size)
        cover.find('w:r', NS).insert(0, run_prop)
        margin = root.find('w:body/w:sectPr/w:pgMar', NS)
        margin.set(qn('w:top'), '999')
        parts['word/document.xml'] = etree.tostring(root)
        with zipfile.ZipFile(src, 'w') as z:
            for name, data in parts.items():
                z.writestr(name, data)
        cover_pid = next(pid for pid, item in plan['paragraphs'].items() if item['role'] == 'cover_meta')
        plan['paragraphs'][cover_pid]['role'] = 'body'
        plan['input_sha256'] = sha256_file(src)
        pp.write_text(json.dumps(plan, ensure_ascii=False), encoding='utf-8')
        data, changes = format_document(src, pp)
        out = self.folder / 'cover-preserved.docx'
        out.write_bytes(data)
        result = etree.fromstring(read_docx(out)['word/document.xml'])
        preserved = next(p for p in paragraphs(result) if paragraph_text(p) == '姓名：示例作者')
        self.assertEqual(preserved.find('w:pPr/w:spacing', NS).get(qn('w:line')), '321')
        self.assertEqual(preserved.find('w:r/w:rPr/w:sz', NS).get(qn('w:val')), '26')
        sections = result.xpath('.//w:sectPr', namespaces=NS)
        self.assertEqual(sections[0].find('w:pgMar', NS).get(qn('w:top')), '999')
        self.assertEqual(sections[-1].find('w:pgMar', NS).get(qn('w:top')), '1417')
        self.assertGreater(changes['preserved_front_paragraphs'], 0)
        report = validate(out, plan, src)
        self.assertTrue(report['structural_pass'], report['errors'])

    def test_form_is_not_converted_to_research_table(self):
        src, out, plan, changes = self.formatted(form=True)
        report = validate(out, plan, src, mode="partial")
        self.assertTrue(report["structural_pass"], report["errors"])
        self.assertIn("form_cell", changes["effective_roles"].values())

    def test_stale_plan_and_missing_roles_fail_before_write(self):
        src, pp, plan = create_fixture(self.folder)
        before = sha256_file(src)
        plan["input_sha256"] = "0" * 64
        pp.write_text(json.dumps(plan), encoding="utf-8")
        with self.assertRaises(ValueError): format_document(src, pp)
        self.assertEqual(before, sha256_file(src))
        plan["input_sha256"] = before
        plan["paragraphs"].pop(next(iter(plan["paragraphs"])))
        pp.write_text(json.dumps(plan), encoding="utf-8")
        with self.assertRaises(ValueError): format_document(src, pp)

    def test_independent_checker_catches_corrupted_margin_and_text(self):
        src, out, plan, _ = self.formatted()
        parts = read_docx(out); root = etree.fromstring(parts["word/document.xml"])
        root.find(".//w:pgMar", NS).set(qn("w:top"), "1")
        root.find(".//w:t", NS).text = "被错误覆盖的原文"
        parts["word/document.xml"] = etree.tostring(root)
        damaged = self.folder / "damaged.docx"
        with zipfile.ZipFile(damaged, "w") as z:
            for name, b in parts.items(): z.writestr(name, b)
        report = validate(damaged, plan, src, mode="partial")
        rules = {e["rule"] for e in report["errors"]}
        self.assertIn("MARGIN", rules)
        self.assertIn("PRESERVATION", rules)

    def test_old_review_cannot_approve_changed_document(self):
        src, out, plan, _ = self.formatted(full=True)
        review = {"docx_sha256": "0" * 64, "rendered_pdf_sha256": "1" * 64, "reviewer": "test", "checks": {}}
        report = validate(out, plan, src, review)
        self.assertFalse(report["ready_to_submit"])
        self.assertIn("REVIEW_BINDING", {e["rule"] for e in report["errors"]})

    def test_checker_rejects_nonitalic_statistical_variable(self):
        src, out, plan, _ = self.formatted()
        parts = read_docx(out); root = etree.fromstring(parts["word/document.xml"])
        run = next(r for r in root.findall('.//w:r', NS) if ''.join(r.xpath('./w:t/text()', namespaces=NS)) == 'M')
        run.find('w:rPr/w:i', NS).set(qn('w:val'), '0')
        parts['word/document.xml'] = etree.tostring(root)
        damaged = self.folder / 'upright-statistic.docx'
        with zipfile.ZipFile(damaged, 'w') as z:
            for name, data in parts.items(): z.writestr(name, data)
        report = validate(damaged, plan, src, mode='partial')
        self.assertIn('STAT_ITALICS', {e['rule'] for e in report['errors']})

    def test_structured_builder_uses_same_formatter_and_refuses_overwrite(self):
        content = self.folder / 'content.json'
        content.write_text(json.dumps({'blocks': [
            {'role': 'heading1', 'text': '1  Introduction'},
            {'role': 'body', 'text': 'Verified content for a partial formatting test.'}]}), encoding='utf-8')
        src, pp = self.folder / 'built.docx', self.folder / 'built-plan.json'
        build(content, src, pp)
        data, _ = format_document(src, pp)
        out = self.folder / 'built-formatted.docx'; out.write_bytes(data)
        report = validate(out, json.loads(pp.read_text(encoding='utf-8')), src, mode='partial')
        self.assertTrue(report['structural_pass'], report['errors'])
        with self.assertRaises(ValueError): build(content, src, pp)

    def test_native_toc_cache_can_replace_its_internal_bookmark(self):
        src, out, plan, _ = self.formatted(full=True)
        parts = read_docx(out); root = etree.fromstring(parts['word/document.xml'])
        toc = next(p for p in paragraphs(root) if p.find('w:pPr/w:pStyle', NS) is not None
                   and p.find('w:pPr/w:pStyle', NS).get(qn('w:val')) == 'TOC1')
        for mark in list(toc.findall('w:bookmarkStart', NS)) + list(toc.findall('w:bookmarkEnd', NS)):
            toc.remove(mark)
        run = toc.find('w:r', NS)
        end = run.find('w:fldChar[@w:fldCharType="end"]', NS)
        text = etree.Element(qn('w:t')); text.text = '1  前言'
        run.insert(run.index(end), text)
        parts['word/document.xml'] = etree.tostring(root)
        native = self.folder / 'toc-updated.docx'
        with zipfile.ZipFile(native, 'w') as z:
            for name, data in parts.items(): z.writestr(name, data)
        report = validate(native, plan, src)
        self.assertTrue(report['structural_pass'], report['errors'])
        self.assertTrue(report['checks']['content_preserved'])

    def test_site_reported_format_rules_are_checked(self):
        src, out, plan, _ = self.formatted(full=True)
        parts = read_docx(out)
        root = etree.fromstring(parts['word/document.xml'])
        for text in ('摘  要', 'ABSTRACT', '目  录'):
            para = next(p for p in paragraphs(root) if paragraph_text(p) == text)
            spacing = para.find('w:pPr/w:spacing', NS)
            spacing.set(qn('w:beforeLines'), '100')
            spacing.set(qn('w:afterLines'), '100')
        for text in ('参考文献', '注：* p < 0.05，** p < 0.01。'):
            para = next(p for p in paragraphs(root) if paragraph_text(p) == text)
            para.find('w:pPr/w:jc', NS).set(qn('w:val'), 'left')
        root.find('.//w:tblPr/w:jc', NS).set(qn('w:val'), 'left')
        caption = next(p for p in paragraphs(root) if paragraph_text(p) == '图1 排版测试图')
        caption.find('.//w:t', NS).text = '图1　排版测试图'
        for grid in root.findall('.//w:tblGrid/w:gridCol', NS):
            grid.set(qn('w:w'), '5000')
        extent = root.find('.//wp:extent', NS)
        extent.set('cx', str(165 * 36000))
        parts['word/document.xml'] = etree.tostring(root)
        damaged = self.folder / 'damaged-site-rules.docx'
        with zipfile.ZipFile(damaged, 'w') as z:
            for name, data in parts.items():
                z.writestr(name, data)
        report = validate(damaged, plan, src)
        rules = {e['rule'] for e in report['errors']}
        self.assertIn('SPACE', rules)
        self.assertIn('ALIGN', rules)
        self.assertIn('TABLE_ALIGN', rules)
        self.assertIn('TABLE_WIDTH', rules)
        self.assertIn('IMAGE_WIDTH', rules)
        self.assertIn('CAPTION_NUMBER', rules)

    def test_oversized_images_and_tables_are_scaled_without_changing_content(self):
        src, pp, plan = create_fixture(self.folder)
        parts = read_docx(src)
        root = etree.fromstring(parts['word/document.xml'])
        extent = root.find('.//wp:extent', NS)
        old_cy = int(extent.get('cy'))
        extent.set('cx', str(165 * 36000))
        extent.set('cy', str(round(old_cy * 1.5)))
        for grid in root.findall('.//w:tblGrid/w:gridCol', NS):
            grid.set(qn('w:w'), '4800')
        parts['word/document.xml'] = etree.tostring(root)
        with zipfile.ZipFile(src, 'w') as z:
            for name, data in parts.items():
                z.writestr(name, data)
        plan['input_sha256'] = sha256_file(src)
        pp.write_text(json.dumps(plan), encoding='utf-8')
        data, changes = format_document(src, pp)
        out = self.folder / 'scaled.docx'
        out.write_bytes(data)
        self.assertEqual(changes['resized_images'], 1)
        self.assertTrue(changes['content_preserved'])
        report = validate(out, plan, src, mode='partial')
        self.assertTrue(report['structural_pass'], report['errors'])

    def test_detector_cover_and_appendix_roles(self):
        content = self.folder / 'cover-content.json'
        content.write_text(json.dumps({'blocks': [
            {'role': 'cover_main_title', 'text': '本科生毕业论文(设计)'},
            {'role': 'cover_label', 'text': '毕业论文（设计）题目：'},
            {'role': 'cover_title', 'text': '双语儿童感数能力的发展'},
            {'role': 'cover_meta', 'text': '部   院  系：心理学部'},
            {'role': 'blank', 'text': ''},
            {'role': 'cover_date', 'text': '2026年11月25日'},
            {'role': 'appendix_heading_single', 'text': '附录  A'},
            {'role': 'appendix_body', 'text': '真实补充材料说明。'}
        ]}), encoding='utf-8')
        src, pp = self.folder / 'cover-source.docx', self.folder / 'cover-plan.json'
        build(content, src, pp)
        data, _ = format_document(src, pp)
        out = self.folder / 'cover-formatted.docx'
        out.write_bytes(data)
        report = validate(out, json.loads(pp.read_text(encoding='utf-8')), src, mode='partial')
        self.assertTrue(report['structural_pass'], report['errors'])

    def test_update_and_site_input_validation(self):
        self.assertGreater(version_tuple('v2.3.0'), version_tuple('2.2.0'))
        with self.assertRaises(ValueError):
            version_tuple('latest')
        validate_credentials('202421161111', 'test@example.edu.cn')
        with self.assertRaises(ValueError):
            validate_credentials('123', 'test@example.edu.cn')
        with self.assertRaises(ValueError):
            validate_credentials('202421161111', 'invalid')
        response = mock.Mock()
        response.json.return_value = {'tag_name': 'v2.4.5'}
        with mock.patch.object(update_skill.requests, 'get', return_value=response) as request:
            release = update_skill.get_release('owner/repository', 'v2.4.5')
        self.assertEqual(release['tag_name'], 'v2.4.5')
        self.assertIn('/releases/tags/v2.4.5', request.call_args.args[0])

    def test_cover_uses_user_supplied_template_logo(self):
        src, _, _ = create_fixture(self.folder)
        logo = self.folder / 'extracted-logo.png'
        extract_logo(src, logo)
        self.assertEqual(logo.read_bytes(), (self.folder / 'fixture.png').read_bytes())
        args = SimpleNamespace(title='测试论文', student_id='202421161111', student_name='测试',
                               advisor='测试', department='心理学部', major='心理学', advisor_title='',
                               advisor_unit='北京师范大学心理学部', date='2026年11月25日')
        blocks = make_blocks(args, logo.name)
        self.assertEqual(blocks[0]['path'], logo.name)
        self.assertEqual(blocks[1]['role'], 'cover_main_title')
        self.assertEqual(blocks[-1]['role'], 'cover_date')
        self.assertEqual(blocks[-2]['role'], 'blank')

    def test_update_install_works_from_inside_skill_directory(self):
        old_root = self.folder / 'installed'
        staged_parent = self.folder / 'staging'
        staged = staged_parent / 'BNU-psy-thesis'
        old_root.mkdir()
        (staged / 'tests').mkdir(parents=True)
        (staged / 'tests' / 'test_minimal.py').write_text('import unittest\n\nclass MinimalTest(unittest.TestCase):\n    def test_release(self):\n        self.assertTrue(True)\n', encoding='utf-8')
        (old_root / 'SKILL.md').write_text('old', encoding='utf-8')
        (staged / 'SKILL.md').write_text('---\nname: BNU-psy-thesis\n---\n', encoding='utf-8')
        (staged / 'scripts').mkdir()
        (staged / 'scripts' / 'new_script.py').write_text('VALUE = 1\n', encoding='utf-8')
        (staged_parent / 'BNU-psy-thesis.skill').write_bytes(b'new-release')
        (staged_parent / 'manifest.json').write_text('{}', encoding='utf-8')
        (old_root / 'dist').mkdir()
        (old_root / 'dist' / 'old.skill').write_bytes(b'old-release')
        previous_root = update_skill.ROOT
        previous_cwd = Path.cwd()
        try:
            update_skill.ROOT = old_root
            os.chdir(old_root)
            update_skill.install(staged_parent, 'BNU-psy-thesis')
        finally:
            os.chdir(previous_cwd)
            update_skill.ROOT = previous_root
        self.assertEqual((old_root / 'SKILL.md').read_text(encoding='utf-8'), '---\nname: BNU-psy-thesis\n---\n')
        self.assertTrue((old_root / 'scripts' / 'new_script.py').is_file())
        self.assertFalse(any(staged_parent.glob('.transaction-*')))
        self.assertFalse((old_root.parent / '.BNU-psy-thesis-backups').exists())
        self.assertEqual((old_root / 'dist' / 'BNU-psy-thesis.skill').read_bytes(), b'new-release')
        self.assertFalse((old_root / 'dist' / 'old.skill').exists())

    def test_existing_blank_section_start_is_reused_for_odd_page(self):
        root = etree.fromstring(('''<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
          <w:p><w:r><w:t>封面</w:t></w:r></w:p>
          <w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>
          <w:p/>
          <w:bookmarkEnd w:id="1"/>
          <w:p><w:r><w:t>中文题目</w:t></w:r></w:p>
          <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
        </w:body></w:document>''').encode('utf-8'))
        ps = paragraphs(root)
        records, _ = prepare_sections(root, ps, {'p00003': {'role': 'abstract_title_cn'}}, json.loads((ROOT / 'references/profile.json').read_text(encoding='utf-8')))
        self.assertEqual(len(records), 2)
        self.assertEqual(records[-1][2].find('w:type', NS).get(qn('w:val')), 'oddPage')
        self.assertEqual(records[-1][0], 2)

    def test_textbox_page_field_does_not_block_footer_rebuild(self):
        footer = etree.fromstring(('''<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:p><w:r><w:pict><w:txbxContent><w:p>
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText> PAGE </w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:t>1</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
          </w:p></w:txbxContent></w:pict></w:r></w:p>
        </w:ftr>''').encode('utf-8'))
        cleaned = clean_footer(footer, 'textbox-footer')
        self.assertEqual(cleaned.xpath('.//w:instrText/text()', namespaces=NS), [])
        self.assertIsNotNone(cleaned.find('.//w:pict', NS))

    def test_public_sources_and_legacy_update_recovery(self):
        self.assertEqual(ensure_sources(ROOT), 8)
        portable = self.folder / 'portable'
        shutil.copytree(ROOT / 'assets/sources', portable / 'assets/sources')
        (portable / 'references').mkdir(parents=True)
        for name in ('sources.json', 'source-fallback.json'):
            shutil.copy2(ROOT / 'references' / name, portable / 'references' / name)
        fallback = json.loads((ROOT / 'references/source-fallback.json').read_text(encoding='utf-8'))
        for item in fallback['sources']:
            (portable / 'assets/sources' / item['filename']).unlink()
        self.assertEqual(ensure_sources(portable), 8)

    def test_bundled_cover_template(self):
        document = Document(ROOT / 'assets' / 'cover-template.docx')
        self.assertEqual(len(document.paragraphs), 21)
        self.assertEqual(len(document.inline_shapes), 1)
        self.assertIn('本科生毕业论文(设计)', document.paragraphs[1].text)

    def test_physical_page_padding_finds_body_bookmark(self):
        src, out, plan, _ = self.formatted(full=True)
        padded = self.folder / 'physical-padding.docx'
        pad_before_body(out, padded, plan)
        parts = read_docx(padded)
        root = etree.fromstring(parts['word/document.xml'])
        names = root.xpath('.//w:bookmarkStart/@w:name', namespaces=NS)
        self.assertIn('bnu_psy_thesis_p00013', names)

    def test_cover_template_build_preserves_underlines_and_logo(self):
        content = self.folder / 'template-cover-content.json'
        content.write_text(json.dumps({
            'cover_template': 'bundled',
            'cover_fields': {'title': '双语儿童感数能力的发展', 'department': '心理学部', 'major': '心理学',
                             'student_id': '202421161111', 'student_name': '格式测试', 'advisor': '格式测试',
                             'advisor_title': '格式测试', 'advisor_unit': '北京师范大学心理学部', 'date': '2026年11月25日'},
            'blocks': [{'role': 'abstract_title_cn', 'text': '双语儿童感数能力的发展'}]
        }), encoding='utf-8')
        src, pp = self.folder / 'template-cover.docx', self.folder / 'template-cover-plan.json'
        build(content, src, pp)
        document = Document(src)
        self.assertEqual(document.paragraphs[5].text, '双语儿童感数能力的发展')
        self.assertEqual(len(document.inline_shapes), 1)
        self.assertEqual(document.paragraphs[5].runs[0].underline, True)
        for index in list(range(9, 16)) + [17]:
            self.assertNotIn('MACROBUTTON', document.paragraphs[index]._p.xml)
        data, _ = format_document(src, pp)
        out = self.folder / 'template-cover-formatted.docx'
        out.write_bytes(data)
        report = validate(out, json.loads(pp.read_text(encoding='utf-8')), src, mode='partial')
        self.assertTrue(report['structural_pass'], report['errors'])
        spacing = Document(out).paragraphs[1]._p.find('w:pPr/w:spacing', NS)
        self.assertNotEqual(spacing.get(qn('w:lineRule')) if spacing is not None else None, 'exact')
        info_indent = Document(out).paragraphs[9]._p.find('w:pPr/w:ind', NS)
        self.assertEqual(info_indent.get(qn('w:firstLineChars')), '400')
        for index in (1, 4, 5, 9, 17):
            before = Document(src).paragraphs[index]._p.find('w:pPr/w:spacing', NS)
            after = Document(out).paragraphs[index]._p.find('w:pPr/w:spacing', NS)
            keys = ('before', 'after', 'beforeLines', 'afterLines', 'line', 'lineRule')
            self.assertEqual({k: before.get(qn('w:' + k)) if before is not None else None for k in keys},
                             {k: after.get(qn('w:' + k)) if after is not None else None for k in keys})

    def test_render_restores_original_image_bytes(self):
        src, _, _ = create_fixture(self.folder)
        parts = read_docx(src)
        media = next(name for name in parts if name.startswith('word/media/'))
        parts[media] = b'office-recompressed-image'
        rendered = self.folder / 'office-output.docx'
        with zipfile.ZipFile(rendered, 'w') as z:
            for name, data in parts.items():
                z.writestr(name, data)
        restore_media_bytes(src, rendered)
        self.assertEqual(read_docx(rendered)[media], read_docx(src)[media])


if __name__ == "__main__":
    unittest.main()
