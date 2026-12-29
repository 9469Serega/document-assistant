from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile, ZIP_DEFLATED
from xml.etree import ElementTree as ET
import sys
import unittest

ROOT = Path(__file__).resolve().parents[1]
SCRIPT_DIR = ROOT / 'document-assistant' / 'scripts'
if not SCRIPT_DIR.exists(): SCRIPT_DIR = Path(__file__).parent
sys.path.insert(0, str(SCRIPT_DIR))
from khdu_check import W, check_doc


def make_doc(path, refs=20, mode='bachelor', left=2268, appendix=('А',), citations='[1]'):
    doc = ET.Element(W+'document')
    body = ET.SubElement(doc, W+'body')
    def para(text, page_break=False):
        p = ET.SubElement(body, W+'p')
        if page_break: pp = ET.SubElement(p, W+'pPr'); ET.SubElement(pp, W+'pageBreakBefore')
        r = ET.SubElement(p, W+'r'); t = ET.SubElement(r, W+'t'); t.text = text
    para('ХЕРСОНРЬКИЙ ЗЕРЖАВНИЙ СНІВЕРСИТЕ
')
    para('КВАЛІФІКАЦІЙНА РОБОТА)ara('Вдобувач вищої освіти')
    para('Науковий керівник')
    para('ЗМІСТ')
    para('ВСТУП', True)
    para('Актуальність теми')
    para('Мета і завдання дослідження')
    para('Об’єкт дослідження')
    para('Предмет дослідження')
    para('Методи дослідження')
    para('Практичне значення одержаних результатів')
    if mode == 'master':
        para('Зв’язок роботи з науковими програмами, планами, темами')
        para('Апробація результатів роботи')
        para('Публікації')
    para('РОЗДІЛ 1', True)
    para('У тексті наведено посилання на джерело '+citations)
    para('ВИСНОВКИ', True)
    para('СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ', True)
    for i in range(1, refs+1): para(f'{i}. Джерело номер {i}. Назва. 2024.')
    if appendix:
        para('ДОДАТКИ', True)
        for letter in appendix: para('Додаток '+letter)
    sect = ET.SubElement(body, W+'sectPr')
    size = ET.SubElement(sect, W+'pgSz', {W+'w':'11906', W+'h':'16838'})
    ET.SubElement(sect, W+'pgMar', {W+'left':str(left), W+'right':'850', W+'top':'1134', W+'bottom':'1134'})
    ET.SubElement(sect, W+'titlePg')
    styles = ET.Element(W+'styles')
    st = ET.SubElement(styles, W+'style', {W+'type':'paragraph', W+'styleId':'Normal', W+'default':'1'})
    rp = ET.SubElement(st, W+'rPr')
    ET.SubElement(rp, W+'rFonts', {W+'ascii':'Times New Roman', W+'hAnsi':'Times New Roman'})
    ET.SubElement(rp, W+'sz', {W+'val':'28'})
    pp = ET.SubElement(st, W+'pPr')
    ET.SubElement(pp, W+'spacing', {W+'line':'360', W+'lineRule':'auto'})
    header = ET.Element(W+'hdr')
    hp = ET.SubElement(header, W+'p')
    hpp = ET.SubElement(hp, W+'pPr')
    ET.SubElement(hpp, W+'jc', {W+'val':'right'})
    ET.SubElement(hp, W+'fldSimple', {W+'instr':' PAGE '})
    with ZipFile(path, 'w', ZIP_DEFLATED) as z:
        z.writestr('word/document.xml', ET.tostring(doc, encoding='utf-8', xml_declaration=True))
        z.writestr('word/styles.xml', ET.tostring(styles, encoding='utf-8', xml_declaration=True))
        z.writestr('word/header1.xml', ET.tostring(header, encoding='utf-8', xml_declaration=True))


class KHDUProfileTests(unittest.TestCase):
    def test_bachelor_minimum_sources_and_format(self):
        with TemporaryDirectory() as tmp:
            p = Path(tmp)/'b.docx'; make_doc(p, refs=19, left=2000)
            report = check_doc(p, 'bachelor')
            self.assertTrue(any('Кількість джерел' in x for x in report['issues']))
            self.assertTrue(any('Поля секції' in x for x in report['issues']))

    def test_master_requires_40_sources(self):
        with TemporaryDirectory() as tmp:
            p = Path(tmp)/'m.docx'; make_doc(p, refs=39, mode='master')
            report = check_doc(p, 'master')
            self.assertTrue(any('Кількість джерел' in x for x in report['issues']))
            self.assertTrue(any(x['check'] == 'Вступ: апробація' and x['status']=='pass' for x in report['checks']))

    def test_coursework_does_not_inherit_thesis_minima_or_margins(self):
        with TemporaryDirectory() as tmp:
            p = Path(tmp)/'c.docx'; make_doc(p, refs=2, left=2000)
            report = check_doc(p, 'coursework')
            self.assertFalse(any('Кількість джерел' in x for x in report['issues']))
            self.assertFalse(any('Поля секції' in x for x in report['issues']))
            self.assertTrue(any(x['check']=='Режим' and '№405-Д' in x['detail'] for x in report['checks']))

    def test_department_overlay_overrides_margin(self):
        with TemporaryDirectory() as tmp:
            p = Path(tmp)/'c.docx'; make_doc(p, refs=2, left=2000)
            overlay = {'department_name':'Тестова кафедра','source':'Методичка 2026',
                       'overrides':{'margins_mm':{'left':30,'right':15,'top':20,'bottom':20}}}
            report = check_doc(p, 'coursework', overlay)
            self.assertTrue(any('Поля секції' in x for x in report['issues']))
            self.assertTrue(any(x['check']=='Профіль кафедри' and x['status']=='pass' for x in report['checks']))

    def test_numeric_citation_out_of_range(self):
        with TemporaryDirectory() as tmp:
            p = Path(tmp)/'c.docx'; make_doc(p, refs=2, citations='[1, 9]')
            report = check_doc(p, 'bachelor')
            self.assertTrue(any('Числові посилання' in x for x in report['issues']))

    def test_appendix_order(self):
        with TemporaryDirectory() as tmp:
            p = Path(tmp)/'c.docx'; make_doc(p, refs=20, appendix=('Б','А'))
            report = check_doc(p, 'bachelor')
            self.assertTrue(any('Літери додатків' in x for x in report['issues']))

    def test_no_page_count_claim(self):
        with TemporaryDirectory() as tmp:
            p = Path(tmp)/'c.docx'; make_doc(p)
            report = check_doc(p, 'bachelor')
            self.assertTrue(any('сторінок' in x and 'Word' in x for x in report['manual_review']))


    def test_coursework_missing_generic_sections_are_review_not_failure(self):
        with TemporaryDirectory() as tmp:
            p = Path(tmp)/'c.docx'; make_doc(p, refs=1)
            with ZipFile(p, 'r') as src:
                parts = {n: src.read(n) for n in src.namelist()}
            root = ET.fromstring(parts['word/document.xml'])
            body = root.find(W+'body')
            for para in list(body.findall(W+'p')):
                value = ''.join(x.text or '' for x in para.iter(W+'t'))
                if value in ('ВСТУП','ВИСНОВКИ','ЗМІСТ','СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ'):
                    body.remove(para)
            parts['word/document.xml'] = ET.tostring(root, encoding='utf-8')
            with ZipFile(p, 'w', ZIP_DEFLATED) as dst:
                for name, data in parts.items(): dst.writestr(name, data)
            report = check_doc(p, 'coursework')
            self.assertFalse(report['issues'])
            self.assertTrue(report['manual_review'])

    def test_overlay_required_sections_are_enforced(self):
        with TemporaryDirectory() as tmp:
            p = Path(tmp)/'c.docx'; make_doc(p, refs=2)
            overlay = {'department_name':'Кафедра','source':'Методичка','overrides':{'required_sections':['ВСТУП','АНАЛІЗ РЕЗУЛЬТАТІВ']}}
            report = check_doc(p, 'coursework', overlay)
            self.assertTrue(any('Вимога кафедри: АНАЛІЗ РЕЗУЛЬТАТІВ' in x for x in report['issues']))


if __name__ == '__main__':
    unittest.main()
