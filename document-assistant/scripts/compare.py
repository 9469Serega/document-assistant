"""Compare selected explicit OOXML properties. Python 3.9+, no writes."""
from collections import Counter, defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET
import argparse
import json
import re
import sys
import zipfile
import zlib

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
def attr(el, k='val'):
    return el.get(W+k) if el is not None else None

def clean(text):return re.sub(r'\s+',' ',text.upper()).strip(' .')

def read(path):
    with zipfile.ZipFile(path) as z:
        if len(z.infolist())>10000 or sum(i.file_size for i in z.infolist())>300_000_000:
            raise ValueError('Перевищено ліміт розпакування DOCX')
        def xml(name):
            if z.getinfo(name).file_size > 48_000_000:
                raise ValueError('Завелика XML-частина')
            data=z.read(name)
            if b'<!DOCTYPE' in data.replace(b'\x00',b'').upper():
                raise ValueError('DTD не підтримується')
            return ET.fromstring(data)
        doc=xml('word/document.xml')
        styles=xml('word/styles.xml') if 'word/styles.xml' in z.namelist() else ET.Element('styles')
        parts=[(n,xml(n)) for n in z.namelist() if re.fullmatch(r'word/(header|footer)\d+\.xml',n)]
    def fields(root):
        return ' '.join([n.text or '' for n in root.iter(W+'instrText')]+
                        [attr(n,'instr') or '' for n in root.iter(W+'fldSimple')]).upper()
    sm={attr(n,'styleId'):n for n in styles.findall(W+'style')}
    default=next((k for k,s in sm.items() if attr(s,'default')=='1' and attr(s,'type')=='paragraph'),'Normal')
    def chain(s):
        seen=set()
        while s in sm and s not in seen:
            seen.add(s)
            yield sm[s]
            s=attr(sm[s].find(W+'basedOn'))
    def props(n,style,kind):
        key=W+kind+'Pr'
        return [v for v in [n.find(key)]+[s.find(key) for s in chain(style)]+
          [styles.find(W+'docDefaults/'+key+'Default/'+key)] if v is not None]
    def get(nodes,key,k='val'):
        for n in nodes:
            v=attr(n.find(W+key),k)
            if v is not None:return v
    def mm(v):
        return round(int(v)*25.4/1440,2) if v is not None else None
    sections=[]
    for s in doc.findall(W+'body/'+W+'p/'+W+'pPr/'+W+'sectPr')+doc.findall(W+'body/'+W+'sectPr'):
        rec={name:mm(get([s],'pgMar',k)) for k,name in zip(('left','right','top','bottom'),('ліве поле, мм','праве поле, мм','верхнє поле, мм','нижнє поле, мм'))}
        rec.update({'ширина, мм':mm(get([s],'pgSz','w')),'висота, мм':mm(get([s],'pgSz','h'))})
        t=s.find(W+'titlePg')
        rec['окремий колонтитул першої сторінки']=t is not None and attr(t) not in ('0','false','off')
        sections.append(rec)
    body=doc.find(W+'body')
    if body is None:raise ValueError('Немає тіла документа')
    rows=[]; heads=[]; blanks=[]; active=False; toc=0
    markers=[]; notes=[]; entries=[]; labels=[]; coords={}; subs=[]

    def content(p):
        return ''.join(t.text or '' if t.tag==W+'t' else '\t'
                       for t in p.iter() if t.tag in (W+'t',W+'tab') and (t.tag!=W+'tab' or not t.attrib)).strip()
    def detect(p,location):
        if re.search(r'\{\{[^{}]*\}\}|_{4,}|«\s*»',content(p)):
            markers.append(location)
    for n,table in enumerate(body.iter(W+'tbl'),1):
        for j,cell in enumerate(table.iter(W+'tc'),1):
            for p in cell.findall(W+'p'):detect(p,f'таблиця {n}, клітинка {j}')
    for name,root in parts:
        for j,p in enumerate(root.iter(W+'p'),1):detect(p,f'{name}, ¶{j}')
    def toc_entry(p):
        v=content(p)
        if v:entries.append(clean(re.sub(r'(?:\t+|\.{2,}|\s+)\s*\d+\s*$','',v)))
    for block in body.findall(W+'sdt'):
        if re.search(r'\bTOC\b',fields(block)):
            for p in block.iter(W+'p'):
                if clean(content(p)) in ('ЗМІСТ','СОДЕРЖАНИЕ','CONTENTS'):
                    heads.append((clean(content(p)),'TOC'))
                else:toc_entry(p)
    def ind(nodes):
        for node in nodes:
            x=node.find(W+'ind')
            if x is None:continue
            if attr(x,'hanging') is not None:return -mm(attr(x,'hanging'))
            if attr(x,'firstLine') is not None:return mm(attr(x,'firstLine'))
        return 0.0
    def switch(nodes,key):
        for prop in nodes:
            e=prop.find(W+key)
            if e is not None:return attr(e) not in ('false','0','off')
        return False
    def run_props(run,sid):
        rsid=attr(run.find(W+'rPr/'+W+'rStyle'))
        nodes=[run.find(W+'rPr')]
        nodes.extend(x.find(W+'rPr') for k in (rsid,sid) for x in chain(k))
        nodes.append(styles.find(W+'docDefaults/'+W+'rPrDefault/'+W+'rPr'))
        return [n for n in nodes if n is not None]
    def register(role,i,text):
        coords[i]=text[:56]
        if role in ('заголовок','підзаголовок'):
            labels.append(clean(text))
    if doc.find('.//'+W+'del') is not None or doc.find('.//'+W+'ins') is not None:
        notes.append('Є відстежувані зміни. Перевірте остаточний вигляд у Word.')
    for i,p in enumerate(body.findall(W+'p'),1):
        text=content(p)
        sid=attr(p.find(W+'pPr/'+W+'pStyle')) or default
        st=sid.lower()
        if toc or re.search(r'\bTOC\b',fields(p)):
            toc_entry(p)
            for f in p.iter(W+'fldChar'):
                how=attr(f,'fldCharType')
                if how=='begin':toc+=1
                if how=='end':toc=max(0,toc-1)
            continue
        if re.fullmatch(r'(?:toc|зміст|оглавление)\s*\d+|entry',st) or (
                re.search(r'(?:\t|\.{3,})\s*\d+$',text) and not active):
            toc_entry(p)
            continue
        if not text: continue
        detect(p,f'¶{i}')
        if '{{' in text:blanks.append(i)
        ps=props(p,sid,'p')
        outline=get(ps,'outlineLvl')
        key=clean(text)
        sub=re.match(r'^(\d+(?:\.\d+){1,3})\.?(?:\s|$)',key)
        if sub and len(text)<180 and not any(x.find(W+'numPr') is not None for x in ps):
            subs.append((sub[1],i))
        chapter=re.match(r'^(РОЗДІЛ|ГЛАВА|CHAPTER)\s+(\d+)\b',key)
        if chapter:key=chapter[0]
        if re.fullmatch(r'(?:КУРСОВА|ДИПЛОМНА|КВАЛІФІКАЦІЙНА|КУРСОВАЯ|ДИПЛОМНАЯ) (?:РОБОТА|РАБОТА)(?: \(ПРОЄКТ\))?',key):
            role='вид роботи'
        elif key in ('ВВЕДЕНИЕ','СОДЕРЖАНИЕ','ЗАКЛЮЧЕНИЕ','АННОТАЦИЯ','ПРИЛОЖЕНИЯ','СПИСОК ЛИТЕРАТУРЫ',
                   'INTRODUCTION','CONTENTS','CONCLUSIONS','CONCLUSION','REFERENCES','APPENDICES','ВСТУП','ЗМІСТ','ВИСНОВКИ','АНОТАЦІЯ','РЕФЕРАТ','ABSTRACT','ДОДАТКИ',
                   'СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ','СПИСОК ЛІТЕРАТУРИ','ЗАГАЛЬНІ ВИСНОВКИ',
                   'ПЕРЕЛІК ВИКОРИСТАНИХ ДЖЕРЕЛ','СПИСОК ВИКОРИСТАНОЇ ЛІТЕРАТУРИ') or chapter:
            heads.append((key,i))
            is_toc=key in ('ЗМІСТ','СОДЕРЖАНИЕ','CONTENTS')
            active=not is_toc and not key.startswith(('СПИСОК','ПЕРЕЛІК','ДОДАТКИ','ПРИЛОЖЕНИЯ','REFERENCES','APPENDICES'))
            role='зміст' if is_toc else 'заголовок'
        elif outline in ('0','1','2') or (sub and len(text)<180):
            active=True
            role='заголовок' if outline=='0' else 'підзаголовок'
        elif active and not re.search(r'caption|list|reference|bibliogr|підпис|список',st) and get(ps,'numPr') is None and not any(x.find(W+'numPr') is not None for x in ps):
            role='текст'
        else:continue
        register(role,i,text)
        align=get(ps,'jc') or 'left'
        rec={'вирівнювання':{'both':'за шириною','left':'ліворуч','center':'по центру','right':'праворуч'}.get(align,align)}
        rec['перший рядок, мм']=ind(ps)
        for k,label in [('left','лівий'),('right','правий')]:
            rec[label+' відступ, мм']=mm(get(ps,'ind',k) or '0')
        for k,label in [('before','до'),('after','після')]:
            if get(ps,'spacing',k+'Autospacing') not in ('1','true','on'):
                rec['інтервал '+label+', пт']=int(get(ps,'spacing',k) or 0)/20
        if role in ('заголовок','підзаголовок'):rec['рівень структури']=int(outline)+1 if outline and int(outline)<9 else 'немає'
        spacing=get(ps,'spacing','line')
        if spacing:
            rule=get(ps,'spacing','lineRule') or 'auto'
            rec['міжрядковий інтервал']=round(int(spacing)/240,3) if rule=='auto' else f'{rule} {int(spacing)/20} пт'
        fonts=defaultdict(set)
        for run in p.iter(W+'r'):
            if not any((t.text or '').strip() for t in run.iter(W+'t')):continue
            rp=run_props(run,sid)
            if role!='текст':
                fonts['напівжирний'].add(switch(rp,'b'))
                fonts['курсив'].add(switch(rp,'i'))
            if switch(rp,'vanish'):notes.append(f'¶{i} — є прихований текст. Перегляньте видиму версію.')
            size=get(rp,'sz')
            if size:fonts['кегль, пт'].add(int(size)/2)
            else:notes.append(f'¶{i} — розмір шрифту визначено не для всіх фрагментів.')
            explicit=False
            for node in rp:
                f=node.find(W+'rFonts')
                if f is None:continue
                if attr(f,'hAnsiTheme') or attr(f,'asciiTheme'):break
                font=attr(f,'hAnsi') or attr(f,'ascii')
                if font:
                    fonts['шрифт'].add(font)
                    explicit=True
                    break
            if not explicit:notes.append(f'¶{i} — шрифт теми або невідомий шрифт. Перевірте вручну.')
        vals={k:{v} for k,v in rec.items() if v is not None}
        vals.update(fonts)
        rows.append((i,role,vals))
    if toc:notes.append('Незавершене поле змісту. Перевірте структуру вручну.')
    if not any(role=='текст' for _,role,_ in rows):notes.append('Основний текст не розпізнано. Форматування абзаців не підтверджено.')
    if not sections:notes.append('Параметри сторінки недоступні.')
    if entries:
        for item in dict.fromkeys(entries):
            if item not in labels and item not in ('ЗМІСТ','СОДЕРЖАНИЕ','CONTENTS'):
                notes.append('Звірте рядок змісту із заголовками — '+item[:90])
        for item in dict.fromkeys(labels):
            if item not in entries and item not in ('АНОТАЦІЯ','РЕФЕРАТ','ABSTRACT','АННОТАЦИЯ'):
                notes.append('Заголовок не знайдено в кеші змісту — '+item[:90])
    return dict(sections=sections,heads=heads,rows=rows,blanks=blanks,notes=notes,markers=markers,
                coords=coords,subs=subs,
                flags={'поле TOC':bool(re.search(r'\bTOC\b',fields(doc))),
                       'поле PAGE у колонтитулах':any(re.search(r'\bPAGE\b',fields(p)) for _,p in parts)})
def compare(a,b):
    issues=[];unknown=Counter();checks=0
    def check(where,key,x,y):
        nonlocal checks
        if x is None or y is None:
            unknown[key]+=1;return
        checks+=1
        if x==y or (key.endswith('мм') and abs(x-y)<=0.1):return
        issues.append([where,key,x,y])
    if len(a['sections'])!=len(b['sections']):
        check('документ','кількість секцій',len(a['sections']),len(b['sections']))
    for i,s in enumerate(b['sections']):
        if not a['sections']:break
        ref=a['sections'][0] if len(a['sections'])==1 else (a['sections'][i] if i<len(a['sections']) else {})
        for k in s:check(f'секція {i+1}',k,ref.get(k),s[k])
    for k,x in a['flags'].items():
        if x:check('документ',k,x,b['flags'][k])
    ah=[h for h,i in a['heads']];bh=[h for h,i in b['heads']]
    if ah:
        for h in dict.fromkeys(ah):check('структура',h,ah.count(h),bh.count(h))
        shared=set(ah)&set(bh)
        if shared:check('структура','порядок',list(dict.fromkeys(h for h in ah if h in shared)),list(dict.fromkeys(h for h in bh if h in shared)))
    notes=list(b['notes'])
    for n in a['notes']:notes.append('Зразок — '+n)
    for h in dict.fromkeys(bh):
        if h not in ah:notes.append('Додатковий заголовок — '+h)
    wanted=[v for v,_ in a['subs']]
    actual=[v for v,_ in b['subs']]
    for k in dict.fromkeys(wanted+actual):
        if wanted.count(k)!=actual.count(k):
            notes.append(f'Підрозділ {k} — у зразку {wanted.count(k)}, у роботі {actual.count(k)}. Уточніть обов’язковість.')
    if wanted!=actual and Counter(wanted)==Counter(actual):notes.append('Відмінний порядок підрозділів.')
    cnt=defaultdict(Counter)
    examples=defaultdict(list)
    for i,role,fmt in a['rows']:
        if role in ('заголовок','підзаголовок','вид роботи'):
            examples[role,clean(a['coords'][i])].append(fmt)
    for _,role,fmt in a['rows']:
        for k,vs in fmt.items():
            if len(vs)==1:cnt[role,k].update(vs)
    norms=defaultdict(dict)
    for (role,k),counts in cnt.items():
        val,n=counts.most_common(1)[0]
        if n>sum(counts.values())/2:norms[role][k]=val
        else:unknown['неоднозначний шаблон / '+role+' / '+k]+=1
    for i,role,fmt in b['rows']:
        if not norms.get(role):unknown['немає профілю / '+role]+=1
        profile=norms[role].copy()
        matches=examples.get((role,clean(b['coords'][i])),[])
        if len(matches)==1:
            for k,vals in matches[0].items():
                if len(vals)==1:profile[k]=next(iter(vals))
                else:profile.pop(k,None)
        for k,ref in profile.items():
            for val in sorted(fmt.get(k,{None})):
                check(f'¶{i} ({role})',k,ref,val)
    if not any(r=='текст' for _,r,_ in a['rows']) or not any(r=='текст' for _,r,_ in b['rows']):
        notes.append('Недостатньо даних для висновку про основний текст.')
    if unknown:
        notes.append('Частину властивостей не вдалося зіставити. Перегляньте невизначені значення.')
    locations={int(m[1]) for row in issues if (m:=re.match('¶([0-9]+)',row[0]))}
    if not a['rows'] or not b['rows']:coverage='недостатньо даних'
    elif issues:coverage='є розбіжності для перевірки'
    elif notes or b['markers'] or unknown:coverage='потрібна додаткова перевірка'
    else:coverage='у перевірених параметрах розбіжностей не виявлено'
    return {'статус':coverage,'зауваження':list(dict.fromkeys(notes)), 'маркери':b['markers'],
            'орієнтири':{i:b['coords'][i] for i in sorted(locations)},
            'профіль':dict(norms),'секції зразка':a['sections'],'структура зразка':a['heads'],
            'структура роботи':b['heads'],'розпізнані абзаци роботи':dict(Counter(r for _,r,_ in b['rows'])),
            'кількість порівнянь':checks,'розбіжності [місце, ознака, зразок, робота]':issues,
            'абзаци з маркерами заповнення':b['blanks'],'невизначені значення':dict(unknown)}
if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('template',type=Path)
    cli.add_argument('work',type=Path)
    args=cli.parse_args()
    sys.stdout.reconfigure(encoding='utf-8')
    try:print(json.dumps(compare(read(args.template),read(args.work)),ensure_ascii=False,indent=2))
    except (OSError,zipfile.BadZipFile,ET.ParseError,KeyError,ValueError,AttributeError,RuntimeError,OverflowError,zlib.error,EOFError) as e:
        cli.error(f'Не вдалося прочитати DOCX. Перевірте формат, захист і цілісність. {e}')
