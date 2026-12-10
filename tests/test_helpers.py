"""Synthetic fixtures only: no personal or project source documents."""
import hashlib
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

from PIL import Image
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm

SCRIPTS = Path(__file__).resolve().parents[1] / 'skills/ppt-to-project-plan/scripts'
sys.path.insert(0, str(SCRIPTS))
from figure_groups import add_figure_group
from docx_baseline import baseline, compare


class HelperTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.root = Path(self.directory.name)
        self.images = []
        for i in range(5):
            path = self.root / f'synthetic-{i}.png'
            Image.new('RGB', (320 + i * 40, 160), (25 + i * 40, 50, 90)).save(path)
            self.images.append({'path': path, 'label': f'Example {i + 1}'})

    def document(self):
        doc = Document()
        section = doc.sections[-1]
        section.page_width, section.page_height = Cm(21), Cm(29.7)
        section.left_margin = section.right_margin = Cm(2.5)
        return doc

    def save(self, doc, name):
        path = self.root / name
        doc.save(path)
        return path

    def test_group_layouts_and_independent_images(self):
        for count, expected_rows in [(1, 2), (2, 3), (3, 5), (4, 5), (5, 7)]:
            with self.subTest(count=count):
                doc = self.document()
                table = add_figure_group(doc, self.images[:count], 'Figure 1', width_cm=16)
                self.assertEqual(len(table.rows), expected_rows)
                self.assertFalse(table.autofit)
                self.assertEqual(table._tbl.tblPr.find(qn('w:tblLayout')).get(qn('w:type')), 'fixed')
                for border in table._tbl.tblPr.find(qn('w:tblBorders')):
                    self.assertEqual(border.get(qn('w:val')), 'nil')
                for index, row in enumerate(table.rows):
                    self.assertIsNotNone(row._tr.trPr.find(qn('w:cantSplit')))
                    drawings = row._tr.xpath('.//w:drawing')
                    if index == expected_rows - 1:
                        self.assertFalse(drawings)
                        self.assertEqual(len(row._tr.tc_lst), 1)
                    elif index % 2:
                        self.assertFalse(drawings)
                    else:
                        self.assertTrue(drawings)
                if count in (3, 5):
                    for row in table.rows[-3:-1]:
                        self.assertEqual(len(row._tr.tc_lst), 1)
                        self.assertEqual(row._tr.tc_lst[0].tcPr.gridSpan.val, 2)
                labels = [p.text for row in table.rows for cell in row.cells for p in cell.paragraphs]
                if count == 1:
                    self.assertFalse(any('（a）' in label for label in labels))
                else:
                    for i in range(count):
                        self.assertTrue(any(f'（{chr(97+i)}）Example {i+1}' == label for label in labels))
                out = self.save(doc, f'group-{count}.docx')
                reopened = Document(out)
                self.assertEqual(len(reopened.inline_shapes), count)
                for i, shape in enumerate(reopened.inline_shapes):
                    self.assertAlmostEqual(shape.width / shape.height, (320 + i * 40) / 160, places=4)
                expected_hashes = [hashlib.sha256(v['path'].read_bytes()).hexdigest() for v in self.images[:count]]
                self.assertEqual(baseline(out)['image_sha256_order'], expected_hashes)

    def test_pair_pagination_and_caption_chaining(self):
        doc = self.document()
        table = add_figure_group(doc, self.images[:4], 'Figure 2', keep_group=False)
        actual = [row.cells[0].paragraphs[0].paragraph_format.keep_with_next for row in table.rows]
        self.assertEqual(actual, [True, False, True, True, False])

    def test_invalid_inputs_do_not_add_tables(self):
        cases = [([], {}), (self.images[:2], {'width_cm': 17}),
                 ([{'path': self.images[0]['path']}]*2, {}),
                 (self.images[:2], {'max_height_cm': 0})]
        for items, kwargs in cases:
            with self.subTest(kwargs=kwargs, count=len(items)):
                doc = self.document()
                with self.assertRaises(ValueError):
                    add_figure_group(doc, items, 'Figure', **kwargs)
                self.assertEqual(len(doc.tables), 0)

    def test_baseline_detects_text_and_picture_changes(self):
        before = self.document()
        before.add_paragraph('Original text')
        before.add_picture(str(self.images[0]['path']))
        a = self.save(before, 'before.docx')
        after = Document(a)
        after.paragraphs[0].text = 'Updated text'
        b = self.save(after, 'after.docx')
        result = compare(baseline(a), baseline(b))
        self.assertFalse(result['semantic_equal'])
        self.assertEqual(result['changed_categories'], ['text_paragraphs'])
        other = self.document()
        other.add_paragraph('Original text')
        other.add_picture(str(self.images[1]['path']))
        c = self.save(other, 'other.docx')
        self.assertIn('image_sha256_order', compare(baseline(a), baseline(c))['changed_categories'])

    def test_baseline_identical_cli_read_only(self):
        doc = self.document()
        doc.add_paragraph('Synthetic test')
        path = self.save(doc, 'same.docx')
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        result = subprocess.run([sys.executable, str(SCRIPTS/'docx_baseline.py'), str(path), '--after', str(path)], capture_output=True, text=True, check=True)
        self.assertTrue(json.loads(result.stdout)['semantic_equal'])
        self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(), digest)

    def test_baseline_reports_format_change_without_claiming_visual_equality(self):
        doc = self.document()
        doc.add_paragraph('Same text')
        a = self.save(doc, 'format-before.docx')
        doc.paragraphs[0].runs[0].bold = True
        b = self.save(doc, 'format-after.docx')
        result = compare(baseline(a), baseline(b))
        self.assertTrue(result['semantic_equal'])
        self.assertIn('word/document.xml', result['changed_package_parts'])
        self.assertIn('Not a complete protection proof', result['limit'])


if __name__ == '__main__':
    unittest.main()
