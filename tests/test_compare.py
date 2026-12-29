"""Offline tests. Only mutate temporary copies of the fictional coursework."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED
import json
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / 'document-assistant'
sys.path.insert(0, str(SKILL / 'scripts'))
from compare import W, read, compare

COURSE = SKILL / 'assets/Coursework.docx'
DIPLOMA = SKILL / 'assets/Diploma.docx'
FIXED = ROOT / 'examples/Example_fixed.docx'
ERRORS = ROOT / 'examples/Example_errors.docx'


def differences(report):
    return next(v for k, v in report.items() if k.startswith('розбіжності'))


def change(xml, prefix, tag, **attrs):
    p = next(p for p in xml.find(W+'body').findall(W+'p')
             if ''.join(x.text or '' for x in p.iter(W+'t')).startswith(prefix)
             and not any(x.get(W+'val') == 'Entry' for x in p.iter(W+'pStyle')))
    if tag == 'remove':
        xml.find(W+'body').remove(p)
        return
    if tag == 'duplicate':
        xml.find(W+'body').append(p)
        return
    if tag in ('ind', 'spacing', 'jc'):
        branch = p
        prop = 'pPr'
    else:
        branch = p.find(W+'r')
        prop = 'rPr'
    props = branch.find(W+prop)
    if props is None:
        props = ET.Element(W+prop)
        branch.insert(0, props)
    item = props.find(W+tag)
    if item is None:
        item = ET.SubElement(props, W+tag)
    for key, value in attrs.items():
        item.set(W+key, str(value))


class ComparisonTests(TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ref = read(COURSE)

    def modified(self, callback, part='word/document.xml'):
        with TemporaryDirectory() as tmp:
            result = Path(tmp)/'copy.docx'
            with ZipFile(FIXED) as original, ZipFile(result, 'w', ZIP_DEFLATED) as out:
                for name in original.namelist():
                    data = original.read(name)
                    if name == part:
                        root = ET.fromstring(data)
                        callback(root)
                        data = ET.tostring(root, encoding='utf-8')
                    out.writestr(name, data)
            return compare(self.ref, read(result))

    def test_seven_differences(self):
        rows = differences(compare(self.ref, read(ERRORS)))
        self.assertCountEqual([r[1] for r in rows], [
            'ліве поле, мм', 'ВИСНОВКИ', 'кегль, пт', 'шрифт',
            'перший рядок, мм', 'міжрядковий інтервал', 'вирівнювання'])

    def test_fixed(self):
        report = compare(self.ref, read(FIXED))
        self.assertFalse(differences(report) or report['зауваження'] or report['маркери'])
        self.assertGreater(report['кількість порівнянь'], 90)

    def test_thesis_structure(self):
        rows = differences(compare(read(DIPLOMA), read(FIXED)))
        self.assertCountEqual([r[1] for r in rows], ['АНОТАЦІЯ','ABSTRACT','РОЗДІЛ 3','ДОДАТКИ'])

    def test_template_has_placeholders(self):
        doc = read(DIPLOMA)
        report = compare(doc, doc)
        self.assertTrue(report['маркери'])
        self.assertFalse(differences(report))

    def test_custom_template(self):
        rows = differences(compare(read(ERRORS), read(FIXED)))
        self.assertIn(['секція 1', 'ліве поле, мм', 20.0, 30.0], rows)

    def test_bold_heading(self):
        report = self.modified(lambda x: change(x, 'ВСТУП', 'b', val=0))
        self.assertEqual([r[1] for r in differences(report)], ['напівжирний'])

    def test_space_after(self):
        report = self.modified(lambda x: change(x, 'Студенти', 'spacing', after=260))
        self.assertEqual(differences(report)[0][1:], ['інтервал після, пт', 0, 13])

    def test_left_indent(self):
        report = self.modified(lambda x: change(x, 'Студенти', 'ind', left=720))
        self.assertEqual(differences(report)[0][1:], ['лівий відступ, мм', 0, 12.7])

    def test_hanging_indent_beats_inherited_first_line(self):
        report = self.modified(lambda x: change(x, 'Студенти', 'ind', hanging=720))
        self.assertEqual(differences(report)[0][-1], -12.7)

    def test_title_size(self):
        report = self.modified(lambda x: change(x, 'КУРСОВА', 'sz', val=28))
        self.assertEqual(differences(report)[0][1:], ['кегль, пт',18,14])

    def test_hidden_heading(self):
        report = self.modified(lambda x: change(x, 'ВСТУП', 'vanish'))
        self.assertIn('прихований', str(report['зауваження']))

    def test_removed_subheading(self):
        report = self.modified(lambda x: change(x, '1.1 ', 'remove'))
        self.assertIn('Підрозділ 1.1', str(report['зауваження']))

    def test_cached_entry_is_not_a_heading(self):
        report = self.modified(lambda x: change(x, 'ВИСНОВКИ', 'remove'))
        self.assertIn(['структура','ВИСНОВКИ',1,0], differences(report))

    def test_duplicate(self):
        report = self.modified(lambda x: change(x, 'ВИСНОВКИ', 'duplicate'))
        self.assertIn(['структура','ВИСНОВКИ',1,2], differences(report))

    def test_stale_toc(self):
        def stale(x):
            next(t for t in x.iter(W+'t') if t.text=='ВИСНОВКИ').text='СТАРИЙ ЗАГОЛОВОК'
        report = self.modified(stale)
        self.assertIn('СТАРИЙ ЗАГОЛОВОК', str(report['зауваження']))

    def test_missing_page_field(self):
        report = self.modified(lambda x: x.clear(), 'word/footer1.xml')
        self.assertIn('поле PAGE у колонтитулах', str(differences(report)))

    def test_marker_footer(self):
        def fill(root):
            next(root.iter(W+'t')).text = '{{Рік}}'
        self.assertIn('footer',str(self.modified(fill, 'word/footer1.xml')['маркери']))

    def test_table_marker(self):
        def add(root):
            node = root.find(W+'body')
            for name in ('tbl', 'tr', 'tc', 'p', 'r', 't'):
                node = ET.SubElement(node, W+name)
            node.text = '{{ПІБ}}'
        self.assertIn('таблиця 1',str(self.modified(add)['маркери']))

    def test_empty_is_inconclusive(self):
        report = self.modified(lambda x: x.find(W+'body').clear())
        self.assertEqual(report['статус'],'недостатньо даних')

    def test_bad_input_and_cli(self):
        cmd = [sys.executable, str(SKILL/'scripts/compare.py'), str(COURSE)]
        ok = subprocess.run(cmd+[str(FIXED)], capture_output=True, check=True)
        self.assertFalse(differences(json.loads(ok.stdout)))
        fail = subprocess.run(cmd+[str(Path(__file__))], capture_output=True)
        self.assertNotEqual(fail.returncode,0)
        self.assertNotIn(b'Traceback',fail.stderr)
