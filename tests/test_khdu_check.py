"""Offline tests for the KHDU profile. All documents are fictional and temporary."""
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED
import json
import subprocess
import sys
import unittest

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / 'document-assistant'
SCRIPT = SKILL / 'scripts/khdu_check.py'
sys.path.insert(0, str(SCRIPT.parent))
from khdu_check import W, check_doc, citations, sequence_errors

INTRO = ['Актуальність теми.', 'Мета і завдання дослідження.', 'Об’єкт дослідження.', 'Предмет дослідження.',
         'Методи дослідження.', 'Практичне значення одержаних результатів.']
MASTER = ['Зв’язок роботи з науковими програмами, планами, темами.', 'Апробація результатів роботи.', 'Публікації.']
COURSEWORK = 'КУРСОВА РОБОТА'


def make_doc(path, refs=20, intro=INTRO, left=2268, appendix=('А',), cited=None, extra=(), kind='КВАЛІФІКАЦІЙНА РОБОТА',
             skip=(), size=28, number_in='header'):
    doc = ET.Element(W+'document')
    body = ET.SubElement(doc, W+'body')

    def para(text):
        if text not in skip:
            ET.SubElement(ET.SubElement(ET.SubElement(body, W+'p'), W+'r'), W+'t').text = text

    cited = cited or f'[1–{refs}]'
    lines = ['ХЕРСОНСЬКИЙ ДЕРЖАВНИЙ УНІВЕРСИТЕТ', kind, 'Здобувач вищої освіти', 'Науковий керівник', 'ЗМІСТ', 'ВСТУП',
             *intro, 'РОЗДІЛ 1', 'У тексті є посилання на джерела '+cited, *extra,
             *[f'Матеріали наведено в додатку {x}.' for x in appendix], 'ВИСНОВКИ', 'Підсумок роботи.',
             'СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ', *[f'{i}. Вигадане джерело {i}.' for i in range(1, refs+1)]]
    if appendix:
        lines += ['ДОДАТКИ', *['Додаток '+x for x in appendix]]
    for text in lines:
        para(text)
    sect = ET.SubElement(body, W+'sectPr')
    ET.SubElement(sect, W+'pgSz', {W+'w': '11906', W+'h': '16838'})
    ET.SubElement(sect, W+'pgMar', {W+'left': str(left), W+'right': '850', W+'top': '1134', W+'bottom': '1134'})
    ET.SubElement(sect, W+'titlePg')
    styles = ET.Element(W+'styles')
    style = ET.SubElement(styles, W+'style', {W+'type': 'paragraph', W+'styleId': 'Normal', W+'default': '1'})
    ET.SubElement(ET.SubElement(style, W+'pPr'), W+'spacing', {W+'line': '360', W+'lineRule': 'auto'})
    run = ET.SubElement(style, W+'rPr')
    ET.SubElement(run, W+'rFonts', {W+'ascii': 'Times New Roman', W+'hAnsi': 'Times New Roman'})
    ET.SubElement(run, W+'sz', {W+'val': str(size)})
    band = ET.Element(W+('hdr' if number_in == 'header' else 'ftr'))
    p = ET.SubElement(band, W+'p')
    ET.SubElement(ET.SubElement(p, W+'pPr'), W+'jc', {W+'val': 'right'})
    ET.SubElement(p, W+'fldSimple', {W+'instr': ' PAGE '})
    with ZipFile(path, 'w', ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', ET.tostring(doc, encoding='utf-8'))
        z.writestr('word/styles.xml', ET.tostring(styles, encoding='utf-8'))
        z.writestr(f'word/{number_in}1.xml', ET.tostring(band, encoding='utf-8'))


class KHDUProfileTests(unittest.TestCase):
    def report(self, mode='bachelor', overlay=None, **options):
        with TemporaryDirectory() as tmp:
            path = Path(tmp)/'work.docx'
            make_doc(path, **options)
            return check_doc(path, mode, overlay)

    def status(self, report, name):
        return next((c['status'] for c in report['checks'] if c['check'] == name), None)

    def test_correct_bachelor_has_no_issues(self):
        report = self.report()
        self.assertEqual((report['issues'], report['warnings']), ([], []))

    def test_correct_master_has_no_issues(self):
        self.assertEqual(self.report('master', refs=40, intro=INTRO+MASTER)['issues'], [])

    def test_bachelor_sources_and_margin(self):
        report = self.report(refs=19, left=1701)
        self.assertEqual(self.status(report, 'Кількість джерел'), 'fail')
        self.assertEqual(self.status(report, 'Поля секції 1'), 'fail')
        self.assertEqual(len(report['issues']), 2)

    def test_master_needs_40_sources_and_own_intro_items(self):
        report = self.report('master', refs=39)
        for name in ('Кількість джерел', 'Вступ: апробація', 'Вступ: публікації'):
            self.assertEqual(self.status(report, name), 'fail')

    def test_missing_intro_item(self):
        report = self.report(intro=INTRO[1:])
        self.assertEqual(self.status(report, 'Вступ: актуальність теми'), 'fail')

    def test_font_size(self):
        self.assertEqual(self.status(self.report(size=24), 'Кегль'), 'fail')

    def test_page_number_in_footer(self):
        self.assertEqual(self.status(self.report(number_in='footer'), 'Номер сторінки'), 'fail')

    def test_coursework_does_not_inherit_thesis_rules(self):
        report = self.report('coursework', refs=2, left=1701, size=24, kind=COURSEWORK, number_in='footer')
        self.assertEqual(report['issues'], [])
        self.assertIsNone(self.status(report, 'Поля секції 1'))

    def test_coursework_missing_sections_need_review(self):
        report = self.report('coursework', refs=1, kind=COURSEWORK, appendix=(),
                             skip=('ЗМІСТ', 'ВСТУП', 'ВИСНОВКИ', 'СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ'))
        self.assertEqual(report['issues'], [])
        self.assertEqual(self.status(report, 'Вступ'), 'review')

    def test_overlay_margin_and_sections(self):
        overlay = {'department_name': 'Тестова кафедра', 'source': 'Методичка 2026', 'overrides': {
            'margins_mm': {'left': 30}, 'required_sections': ['ВСТУП', 'АНАЛІЗ РЕЗУЛЬТАТІВ']}}
        report = self.report('coursework', overlay, refs=2, kind=COURSEWORK)
        self.assertEqual(self.status(report, 'Профіль кафедри'), 'pass')
        self.assertEqual(self.status(report, 'Поля секції 1'), 'fail')
        self.assertEqual(self.status(report, 'Вимога кафедри: ВСТУП'), 'pass')
        self.assertEqual(self.status(report, 'Вимога кафедри: АНАЛІЗ РЕЗУЛЬТАТІВ'), 'fail')

    def test_overlay_rejects_unknown_fields_and_types(self):
        for values in ({'margin': 30}, {'min_references': '20'}, {'margins_mm': {'inner': 30}}):
            with self.assertRaises(ValueError):
                self.report(overlay={'overrides': values})

    def test_citation_outside_source_list(self):
        report = self.report(cited='[1, 99]')
        self.assertEqual(self.status(report, 'Числові посилання'), 'fail')

    def test_citation_formats(self):
        self.assertEqual(citations('[1], [2, 5], [7–9], [10, с. 12–14; 11, с. 3]'), {1, 2, 5, 7, 8, 9, 10, 11})
        self.assertEqual(citations('проміжок [0, 1], масив [i], [Іваненко, 2020]'), set())

    def test_appendix_letters(self):
        self.assertEqual(self.status(self.report(appendix=('А', 'Б', 'В', 'Г', 'Д')), 'Літери додатків'), 'pass')
        self.assertEqual(self.status(self.report(appendix=('Б', 'А')), 'Літери додатків'), 'fail')
        self.assertEqual(self.status(self.report(appendix=('А', 'Б', 'В', 'Г', 'Ґ')), 'Літери додатків'), 'fail')

    def test_caption_numbering(self):
        good = ('Дані наведено в таблиці 1.1 та на рис. 1.1.', 'Таблиця 1.1 – Дані', 'Рисунок 1.1 – Схема')
        report = self.report(extra=good)
        self.assertEqual(report['issues'], [])
        self.assertIsNone(self.status(report, 'Таблиці: згадки в тексті'))
        report = self.report(extra=('Таблиця 1.1 – Дані', 'Таблиця 1.3 – Дані', 'Рис. 1 – Схема'))
        for name in ('Таблиці: нумерація', 'Рисунки: нумерація', 'Рисунки: підпис'):
            self.assertEqual(self.status(report, name), 'fail')
        self.assertEqual(sequence_errors(['1.1', '1.2', '2.1', 'А.1']), [])

    def test_page_count_is_never_claimed(self):
        self.assertEqual(self.status(self.report(), 'Обсяг'), 'review')

    def test_khdu_template_layout(self):
        report = check_doc(SKILL/'assets/Diploma_KHDU.docx', 'bachelor')
        failed = {c['check'] for c in report['checks'] if c['status'] == 'fail'}
        self.assertEqual(failed, {'Незаповнені поля', 'Кількість джерел'})

    def test_command_line(self):
        with TemporaryDirectory() as tmp:
            work, overlay = Path(tmp)/'робота.docx', Path(tmp)/'overlay.json'
            make_doc(work)
            overlay.write_text('{"overrides": {}}', encoding='utf-8')
            before = work.read_bytes()
            run = subprocess.run([sys.executable, str(SCRIPT), 'bachelor', str(work), '--overlay', str(overlay),
                                  '--template', str(work)], capture_output=True, check=True, cwd=tmp)
            report = json.loads(run.stdout.decode('utf-8'))
            self.assertEqual(report['issues'], [])
            self.assertIn('template_comparison', report)
            self.assertEqual(work.read_bytes(), before)
            bad = subprocess.run([sys.executable, str(SCRIPT), 'bachelor', str(overlay)], capture_output=True)
            self.assertEqual(bad.returncode, 2)


if __name__ == '__main__':
    unittest.main()
