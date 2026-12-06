# 계획서의 앱 이름·URL에 배포 앱 하이퍼링크 추가 (본문, 그림 1 캡션, 각주)
import docx, copy, sys, re
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
F = sys.argv[1]
U = {'A': 'https://power-redundancy-calculator.vercel.app', 'B': 'https://datahall-section-check.vercel.app',
     'C': 'https://generator-calc.vercel.app', 'P': 'https://dc-infra-ontolog.vercel.app'}
def link(part, r_el, phrase, url):
    """run r_el 안의 phrase를 잘라 하이퍼링크로 감싼다"""
    t = r_el.find(qn('w:t')); s = t.text; i = s.find(phrase)
    if i < 0: return False
    rid = part.relate_to(url, RT.HYPERLINK, is_external=True)
    def mk(txt):
        n = copy.deepcopy(r_el); n.find(qn('w:t')).text = txt; n.find(qn('w:t')).set('{http://www.w3.org/XML/1998/namespace}space', 'preserve'); return n
    before, mid, after = mk(s[:i]), mk(phrase), mk(s[i + len(phrase):])
    rpr = mid.find(qn('w:rPr'))
    if rpr is None: rpr = OxmlElement('w:rPr'); mid.insert(0, rpr)
    for tag in ('w:color', 'w:u'):
        e = rpr.find(qn(tag))
        if e is not None: rpr.remove(e)
    c = OxmlElement('w:color'); c.set(qn('w:val'), '0563C1'); rpr.append(c)
    u = OxmlElement('w:u'); u.set(qn('w:val'), 'single'); rpr.append(u)
    h = OxmlElement('w:hyperlink'); h.set(qn('r:id'), rid); h.append(mid)
    r_el.addprevious(before); r_el.addprevious(h); r_el.addprevious(after); r_el.getparent().remove(r_el)
    return True
d = docx.Document(F)
TARGET = [('전력 이중화 검토', 'A'), ('데이터홀 단면 검토', 'B'), ('발전기실 급·배기 검토', 'C'),
          ('(a) 전력 이중화', 'A'), ('(b) 데이터홀 단면', 'B'), ('(c) 발전기실 급·배기', 'C'), ('임시 시제품', 'P')]
n = 0
for p in d.paragraphs:
    if not p.text.startswith(('본문에서 다루는', '본 연구에서 다루는 앱은', '<그림 1>', '현재 예비 개발')): continue
    for phrase, k in TARGET:
        for r in list(p._p.findall(qn('w:r'))):
            t = r.find(qn('w:t'))
            if t is not None and t.text and phrase in t.text and r.getparent().tag != qn('w:hyperlink'):
                n += link(d.part, r, phrase, U[k]); break
# 각주의 URL
fp = [pt for pt in d.part.package.parts if str(pt.partname) == '/word/footnotes.xml'][0]
from docx.oxml import parse_xml
root = parse_xml(fp.blob)
for r in list(root.iter(qn('w:r'))):
    t = r.find(qn('w:t'))
    if t is None or not t.text: continue
    m = re.search(r'https://[a-z0-9\-\.]+\.vercel\.app', t.text)
    if m and r.getparent().tag != qn('w:hyperlink'):
        n += link(fp, r, m.group(0), m.group(0))
from lxml import etree
fp._blob = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
d.save(F); print('links', n)
