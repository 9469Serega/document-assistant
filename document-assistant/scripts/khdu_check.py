"""KHDU DOCX profile checks. Python 3.9+, standard library only; read-only."""
from pathlib import Path
from collections import Counter,defaultdict
from xml.etree import ElementTree as ET
import argparse,json,re,zipfile
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
LETTERS='АБВГДЕЖЗИКЛМНПРСТУФХЦШЩЮЯ'
def tx(x): return ''.join(n.text or '' for n in x.iter(W+'t')).strip()
def nm(s): return re.sub(r'\s+',' ',s.upper().replace('’',"'").replace('ʼ',"'")).strip(' .:;')
def find(t,patterns):
 for i,s in enumerate(t):
  if any(re.match(p,nm(s)) for p in patterns): return i
 return None
def mm(v): return round(int(v)*25.4/1440,1) if v is not None else None
def read_docx(path):
 with zipfile.ZipFile(path) as z:
  ns=set(z.namelist())
  if 'word/document.xml' not in ns or len(z.infolist())>10000 or sum(x.file_size for x in z.infolist())>300_000_000: raise ValueError('Не DOCX або перевищено ліміт безпечного читання.')
  def xml(n):
   if n not in ns:return None
   b=z.read(n)
   if len(b)>48_000_000 or b'<!DOCTYPE' in b.replace(b'\x00',b'').upper():raise ValueError('Небезпечна/завелика XML-частина: '+n)
   return ET.fromstring(b)
  doc,sty=xml('word/document.xml'),xml('word/styles.xml')
  heads=[xml(n) for n in ns if re.fullmatch(r'word/header\d+\.xml',n)]
 body=doc.find(W+'body'); ps=list(body.iter(W+'p'))
 return {'p':ps,'t':[tx(p) for p in ps],'sec':list(body.iter(W+'sectPr')),'tbl':list(body.iter(W+'tbl')),'draw':[p for p in ps if p.find('.//'+W+'drawing') is not None],'heads':[x for x in heads if x is not None], 'sty':{x.get(W+'styleId'):x for x in sty.findall(W+'style')} if sty is not None else {},'def':sty.find(W+'docDefaults') if sty is not None else None}
def props(p,r,d):
 pp=p.find(W+'pPr'); ps=pp.find(W+'pStyle') if pp is not None else None; rp=r.find(W+'rPr'); rs=rp.find(W+'rStyle') if rp is not None else None
 nodes=[rp] if rp is not None else []
 for sid in (rs.get(W+'val') if rs is not None else None,ps.get(W+'val') if ps is not None else None):
  seen=set()
  while sid and sid in d['sty'] and sid not in seen:
   seen.add(sid); st=d['sty'][sid]; q=st.find(W+'rPr')
   if q is not None:nodes.append(q)
   b=st.find(W+'basedOn');sid=b.get(W+'val') if b is not None else None
 if d['def'] is not None:
  q=d['def'].find(W+'rPrDefault/'+W+'rPr')
  if q is not None:nodes.append(q)
 return nodes
def line(p,d):
 pp=p.find(W+'pPr'); ps=pp.find(W+'pStyle') if pp is not None else None; nodes=[pp] if pp is not None else []
 if ps is not None:
  st=d['sty'].get(ps.get(W+'val')); q=st.find(W+'pPr') if st is not None else None
  if q is not None:nodes.append(q)
 for q in nodes:
  x=q.find(W+'spacing')
  if x is not None and x.get(W+'line') and x.get(W+'lineRule','auto')=='auto':return round(int(x.get(W+'line'))/240,2)
 return None
def cites(s):
 out=set()
 for m in re.finditer(r'\[\s*(\d+(?:\s*[-–—,;]\s*\d+)*)\s*\]',s):
  for v in re.split('[,;]',m.group(1)):
   a=re.fullmatch(r'\s*(\d+)\s*[-–—]\s*(\d+)\s*',v)
   if a:
    x,y=map(int,a.groups())
    if abs(x-y)<=200:out.update(range(min(x,y),max(x,y)+1))
   elif v.strip().isdigit():out.add(int(v.strip()))
 return out
def check(path,mode,overlay=None):
 d=read_docx(path);t=d['t'];ov=(overlay or {}).get('overrides',{});issues=[];warn=[];manual=[];checks=[]
 if not isinstance(ov,dict):raise ValueError('overrides має бути JSON-об’єктом.')
 def add(k,s,v):
  checks.append({'check':k,'status':s,'detail':v})
  if s=='fail':issues.append(k+': '+v)
  elif s=='review':manual.append(k+': '+v)
  elif s=='unknown':warn.append(k+': '+v)
 ix={'toc':find(t,[r'^ЗМІСТ$',r'^CONTENTS$',r'^СОДЕРЖАНИЕ$']),'intro':find(t,[r'^ВСТУП$',r'^INTRODUCTION$']),'concl':find(t,[r'^ВИСНОВКИ$',r'^ЗАГАЛЬНІ ВИСНОВКИ$',r'^CONCLUSIONS?$']),'refs':find(t,[r'^СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ$',r'^СПИСОК ЛІТЕРАТУРИ$',r'^REFERENCES$']),'app':find(t,[r'^ДОДАТКИ$',r'^APPENDICES$'])}
 first=nm('\n'.join(t[:ix['toc']] if ix['toc'] is not None else t[:15])); fields={'університет':r'ХЕРСОНСЬКИЙ ДЕРЖАВНИЙ УНІВЕРСИТЕТ|KHERSON STATE UNIVERSITY','вид роботи':r'КВАЛІФІКАЦІЙНА РОБОТА|КУРСОВА РОБОТА|КУРСОВИЙ ПРОЄКТ','автор':r'ЗДОБУВАЧ|СТУДЕНТ|ВИКОНАВ|ВИКОНАЛА|АВТОР','керівник':r'КЕРІВНИК'}
 miss=[k for k,p in fields.items() if not re.search(p,first)]
 add('Титульний аркуш','pass' if not miss else 'review','Реквізити розпізнані; візуально звірте з актуальним зразком.' if not miss else 'Перевірте поля: '+', '.join(miss)+'.')
 missing='review' if mode=='coursework' else 'fail'
 for k,label in [('toc','Зміст'),('intro','Вступ'),('concl','Висновки'),('refs','Список джерел')]:add(label,'pass' if ix[k] is not None else missing,'Знайдено.' if ix[k] is not None else 'Не знайдено; для курсової звірте з методичкою кафедри.')
 add('Режим','pass','Курсова: окреме положення №405-Д; не застосовуються автоматично вимоги до дипломних.' if mode=='coursework' else f'Кваліфікаційна робота ХДУ №953-Д зі змінами №552-Д від 30.09.2026; {mode}.')
 refs=[]
 if ix['refs'] is not None:
  end=ix['app'] if ix['app'] is not None and ix['app']>ix['refs'] else len(t);refs=[x for x in t[ix['refs']+1:end] if x.strip() and not re.fullmatch(r'\s*\d+\s*',x)]
 minimum=ov.get('min_references',20 if mode=='bachelor' else 40 if mode=='master' else None)
 if minimum is not None:add('Кількість джерел','pass' if len(refs)>=int(minimum) else 'fail',f'{len(refs)} розпізнаних записів; мінімум {minimum}. Перевірте багаторядкові записи вручну.')
 elif mode=='coursework':add('Кількість джерел','review','Мінімум для курсової не зашито без методички кафедри.')
 if mode in ('bachelor','master') and ix['intro'] is not None:
  end=next((i for i in range(ix['intro']+1,len(t)) if re.match(r'^РОЗДІЛ\s+1\b',nm(t[i]))),ix['refs'] or len(t));intro=nm('\n'.join(t[ix['intro']:end]))
  req=[('актуальність',r'АКТУАЛЬНІСТЬ'),('мета і завдання',r'МЕТА|ЗАВДАНН'),('об’єкт',r'ОБ.?ЄКТ ДОСЛІДЖЕНН'),('предмет',r'ПРЕДМЕТ ДОСЛІДЖЕНН'),('методи',r'МЕТОДИ ДОСЛІДЖЕНН'),('практичне значення',r'ПРАКТИЧНЕ ЗНАЧЕНН')]
  if mode=='master':req += [('зв’язок роботи з науковими програмами, планами, темами')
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
