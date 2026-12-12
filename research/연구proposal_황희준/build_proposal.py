# 황희준 교수 연구 proposal: 김영주 과제보고서(양식) + 김미정 연구계획서(제출본)를 재구성
import copy, re, sys, json, docx
from docx.shared import Cm
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
from docx.table import Table

R = '/home/user/pango-gmp/research/'
SRC = R + 'final/과제보고서_양식반영_업데이트.docx'
KIM = R + '디자인컴퓨팅_김미정/디자인컴퓨팅_연구계획서_2026160492_임상철.docx'
OUT = sys.argv[1] if len(sys.argv) > 1 else R + '연구proposal_황희준/연구proposal_2026160492_임상철.docx'
PAGES = json.load(open(sys.argv[2])) if len(sys.argv) > 2 else {}
FIG_APPS = R + 'figures/fig_plan_apps.png'
FIG_DSRM = R + 'figures/fig_dsrm_process.png'
FIG_FLOW = R + '연구proposal_황희준/fig_flow.png'
FIG_VARS = R + '연구proposal_황희준/fig_vars.png'

d = docx.Document(SRC); P = d.paragraphs; T = d.tables; body = d.element.body
_kd = docx.Document(KIM)
K = [Paragraph(el, _kd._body).text if el.tag == qn('w:p') else None for el in _kd.element.body]  # 본문 요소 순서 기준

# ---------- helpers
def sub_first(p, old, new):
    runs = p.runs; txt = ''.join(r.text for r in runs); k = txt.find(old)
    if k < 0: return False
    pos = 0; first = None
    for r in runs:
        a, b = pos, pos + len(r.text); pos = b
        if b <= k or a >= k + len(old): continue
        s = max(k, a) - a; e = min(k + len(old), b) - a
        if first is None: r.text = r.text[:s] + new + r.text[e:]; first = r
        else: r.text = r.text[:s] + r.text[e:]
    return True
def rep(p, old, new):
    assert ''.join(r.text for r in p.runs).count(old) == 1, ('rep', old[:40], p.text[:50])
    sub_first(p, old, new)
def set_text(p, text):
    rs = p.runs
    for r in rs[1:]: r._r.getparent().remove(r._r)
    rs[0].text = text; return p
def clone(tpl, text):
    n = copy.deepcopy(tpl._p); q = Paragraph(n, tpl._parent)
    for h in n.findall(qn('w:hyperlink')): n.remove(h)
    ppr = n.find(qn('w:pPr'))
    if ppr is not None:
        for s in ppr.findall(qn('w:sectPr')): ppr.remove(s)
    return set_text(q, text)
def all_pars():
    for p in d.paragraphs: yield p
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs: yield p

# ---------- 1) 기존 번호 재지정 (그림·표·절)
MAP = [('그림 2-1', '그림 3-1'), ('그림 2-2', '그림 3-2'), ('표 2-1', '표 3-1'), ('표 2-2', '표 3-2'), ('표 2-3', '표 3-3'),
       ('그림 3-1', '그림 4-3'), ('표 3-1', '표 4-1'), ('표 3-2', '표 4-2'), ('표 3-3', '표 4-3'), ('표 3-4', '표 4-4'),
       ('그림 4-1', '그림 4-4'), ('그림 4-2', '그림 4-5'), ('그림 4-3', '그림 4-6'), ('그림 5-1', '그림 4-2'),
       ('표 5-1', '표 4-5'), ('표 5-2', '표 4-6'), ('그림 5-3', '그림 4-7'), ('그림 5-2', '그림 4-8'),
       ('표 4-1', '표 5-1'), ('표 4-2', '표 5-2'), ('그림 1-1', '그림 1-2'),
       ('1.1절', '1.2절'), ('2.1절', '3.1절'), ('2.2절', '3.2절'), ('2.3절', '3.3절'), ('3.4절', '4.3절'),
       ('4.1~4.3절', '4.4절'), ('4.5절', '5.1절'), ('5.4절', '4.5~4.7절'), ('정의(2.2)', '정의(3.2)'), ('필요(2.2)', '필요(3.2)')]
for p in all_pars():
    t = ''.join(r.text for r in p.runs)
    if not any(o in t for o, _ in MAP): continue
    for i, (o, n) in enumerate(MAP):
        while sub_first(p, o, '\uE000%d\uE001' % i): pass
    for i, (o, n) in enumerate(MAP):
        while sub_first(p, '\uE000%d\uE001' % i, n): pass

# 번호가 바뀐 뒤 조사(과/와, 은/는, 이/가, 을/를) 맞춤
BAT = set('013678')
PAIRS = {'과': '와', '와': '과', '은': '는', '는': '은', '이': '가', '가': '이', '을': '를', '를': '을'}
def fix_particles(p):
    pat = re.compile(r'((?:그림|표) \d-\d)(과|와|은|는|이|가|을|를)(?=[\s,.)])')
    while True:
        txt = ''.join(r.text for r in p.runs); bad = None
        for m in pat.finditer(txt):
            if (m.group(1)[-1] in BAT) != (m.group(2) in '과은이을'): bad = m; break
        if not bad: return
        sub_first(p, bad.group(0), bad.group(1) + PAIRS[bad.group(2)])
for p in all_pars(): fix_particles(p)

# ---------- 템플릿
H1, H2, BODY, SUB = P[45], P[46], P[47], P[57]
CAPF, SRCF, CAPT, BLANK = P[63], P[64], P[77], P[79]
def h1(t): return clone(H1, t)._p
def h2(t): return clone(H2, t)._p
def para(t): return clone(BODY, t)._p
def sub(t): return clone(SUB, t)._p
def capf(t): return clone(CAPF, t)._p
def srcp(t): return clone(SRCF, t)._p
def capt(t): return clone(CAPT, t)._p
def blank(): return copy.deepcopy(BLANK._p)
def rq(t):
    q = clone(BODY, t); pf = q.paragraph_format; pf.first_line_indent = Cm(0); pf.left_indent = Cm(0.5); return q._p
docpr = [1000]
def figtable(path, base=T[0]):
    el = copy.deepcopy(base._tbl)
    rid, img = d.part.get_or_add_image(path)
    w, h = img.px_width, img.px_height
    for b in el.iter(qn('a:blip')): b.set(qn('r:embed'), rid)
    for tag in ('wp:extent', 'a:ext'):
        for e in el.iter(qn(tag)):
            cx = int(e.get('cx')); e.set('cy', str(int(cx * h / w)))
    for e in el.iter(qn('wp:docPr')): docpr[0] += 1; e.set('id', str(docpr[0]))
    return el
def set_cell(c, text):
    ps = c.paragraphs
    for p in ps[1:]: p._p.getparent().remove(p._p)
    p = ps[0]
    if not p.runs: p.add_run('')
    set_text(p, text)
def datatable(base, rows):
    el = copy.deepcopy(base._tbl); t = Table(el, base._parent)
    while len(t.rows) < len(rows): t._tbl.append(copy.deepcopy(t.rows[-1]._tr))
    while len(t.rows) > len(rows): t._tbl.remove(t.rows[-1]._tr)
    for r, vals in zip(t.rows, rows):
        for c, v in zip(r.cells, vals): set_cell(c, v)
    return el

ONTO = 'https://dc-infra-ontolog.vercel.app/'
LINK_RPR = copy.deepcopy(P[223]._p.find(qn('w:hyperlink')).find(qn('w:r')).find(qn('w:rPr')))
def link_run(p_el, url, text, size=None):
    rid = d.part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    h = OxmlElement('w:hyperlink'); h.set(qn('r:id'), rid)
    r = OxmlElement('w:r'); rpr = copy.deepcopy(LINK_RPR)
    if size is not None:
        for e in rpr.findall(qn('w:sz')): rpr.remove(e)
    r.append(rpr); t = OxmlElement('w:t'); t.text = text; t.set(qn('xml:space'), 'preserve'); r.append(t); h.append(r)
    p_el.append(h); return p_el
def tail_run(p_el, text):
    r = copy.deepcopy(p_el.findall(qn('w:r'))[0])
    for t in r.findall(qn('w:t')): r.remove(t)
    t = OxmlElement('w:t'); t.text = text; t.set(qn('xml:space'), 'preserve'); r.append(t); p_el.append(r)

def kim(i, *reps):
    t = K[i]
    for o, n in reps:
        assert o in t, ('kim', i, o); t = t.replace(o, n)
    t = t.replace(' et al.', ' 외').strip()
    return para(t)

# ---------- 2) 표지·머리글
set_text(P[0], '연 구 계 획 서')
P[1].runs[0].text = '온톨로지 기반 AI 에이전트를 활용한\n'; P[1].runs[1].text = '데이터센터 초기 설계 검토 프레임워크 연구'
set_text(P[2], '— 실무자가 개발한 Micro-App의 검증·통합과\n종합 검토의견서 도출을 중심으로 —')
P[3].runs[0].text = 'A Framework for Early-Stage Data Center Design Review Using an Ontology-Based AI Agent:\n'
P[3].runs[1].text = 'Verifying and Integrating Practitioner-Developed Micro-Apps to Derive Comprehensive Review Reports'
set_text(P[4], '담당교수  황희준')
set_text(P[5], '이 연구계획서를 공간형태론 기말 과제(연구 proposal)로 제출합니다.')
set_text(P[6], '2026년 12월')
hp = d.sections[2].header.paragraphs[0]; set_text(hp, '온톨로지 기반 AI 에이전트를 활용한 데이터센터 초기 설계 검토 프레임워크 연구')

# ---------- 3) 국문초록
set_text(P[43], '본 연구는 초기 계획설계의 오류로 인한 설계 변경 리스크를 줄이기 위해, 저자가 협력사와의 협의와 전문가의 검토 원리를 바탕으로 바이브 코딩으로 개발한 데이터센터 검토 앱 3개(전력 이중화, 데이터홀 단면, 발전기실 급·배기)를 출발점으로 한다. 예비 연구에서 세 앱을 지식 명시화, 도구 구현, 검증, 공유·개선의 4개 관점, 12개 요소로 분석한 결과, 앱에는 선언적·절차적 지식이 담겼고 앱 사이의 조건과 검토 순서(상황적·전략적 지식)는 설계자의 경험에 남아 있었다. 이에 본 연구는 개별 앱의 지식을 온톨로지로 구조화하고, LLM 기반 AI 에이전트가 앱을 호출하여 산식과 근거를 기반으로 종합 검토의견서를 도출하는 프레임워크를 제안한다. 연구는 Peffers 외(2007)의 설계과학연구 방법론에 따라 앱 통합 및 지식 원본 정리, 온톨로지 구축, AI 에이전트 구성, 비교 평가의 4단계로 진행하며, 기존 검토 방식(조건 A), 온톨로지 없이 LLM과 앱을 연동한 방식(조건 B), LLM·앱·온톨로지를 통합한 방식(조건 C)을 요건 입력, 과정과 결과의 정합성, 근거·산식의 적합성, 검토 소요 시간, 변경 대응속도의 5개 지표로 비교할 계획이다. 이러한 AI 기반 지식 확장은 초기 계획설계의 검토 속도를 높이고 공간에 대한 정량적인 근거를 추가하여 결과적으로 초기 설계의 정합성을 높일 것으로 기대한다.')
set_text(P[44], '주제어: 데이터센터, 초기 계획설계, 지식 명시화, Micro-App, 온톨로지, AI 에이전트, 설계과학연구')

# ---------- 4) 기존 문단 수정
rep(P[58], '본 연구는 문헌 조사와 사례분석을 결합한 정성적 연구이다. 연구는 세 단계로 진행한다.', '예비 연구는 문헌 조사와 사례분석을 결합한 정성적 연구로, 세 단계로 진행하였다.')
rep(P[60], '연구 대상은 저자가', '예비 연구의 대상은 저자가')
rep(P[95], '그림 4-3은 본 연구의 진행 순서를 나타낸 연구 모형이다.', '그림 4-3은 예비 연구의 진행 순서를 나타낸 연구 모형이다.')
rep(P[95], '본 연구는 사례를 분석하는 연구이므로', '예비 연구는 사례를 분석하는 연구이므로')
rep(P[95], '앱의 효과를 변수로 검증하는 모형은 후속 연구(4.5~4.7절, 그림 4-8)에서 제시한다', '앱의 효과를 변수로 검증하는 모형은 4단계 비교 평가(4.8절, 그림 4-8)에서 제시한다.')
rep(P[118], '(그림 3-2의 1단계)', '')
set_text(P[120], '이 과정과 원리를 출발점으로, 예비 연구는 앱의 개발과 운영 자체를 분석하였고, 본 연구는 분산된 앱을 하나의 지식 체계로 묶고(1단계), 통합된 지식을 온톨로지로 구조화하여(2단계) AI 에이전트와 테스트 앱으로 시험한 뒤(3단계) 비교 평가한다(4단계). 예비 연구의 분석 결과(근거 표시, 기준 사례 시험, 지식 원본, 의견 이력)는 1~3단계의 요구사항이 된다(표 4-5).')
rep(P[150], '세 사례의 분석 결과를', '예비 연구에서 세 사례의 분석 결과를')
rep(P[164], '소요 시간과 정확도의 정량적 측정은 후속 연구에서 수행한다.', '소요 시간과 정확도의 정량적 측정은 4단계 비교 평가(4.8절)에서 수행한다.')
p = P[168]
rep(p, '본 연구는 문헌 조사로', '예비 연구는 문헌 조사로')
rep(p, '연구 질문에 답하면, 첫째 앱은', '그 결과 첫째 앱은')
rep(p, '(연구 질문 1)', ''); rep(p, '(연구 질문 2)', '')
rep(p, '프레임워크를 제안하였다(연구 질문 3).', '프레임워크가 필요함을 확인하였다.')
rep(p, '본 연구에서 측정하지 않았다', '예비 연구에서 측정하지 않았다')
rep(p, '그 효과의 검증은 후속 연구로 남긴다.', '그 효과는 4단계 비교 평가에서 검증한다.')
rep(P[170], '학문적 의의로,', '예비 연구의 학문적 의의로,')
rep(P[170], '다음 절의 제언은', '아래의 제언은')
rep(P[170], '본 연구에서 검증하지 않았으며 후속 연구의 과제이다.', '예비 연구에서 검증하지 않았으며 본 연구의 비교 평가에서 다룬다.')
rep(P[174], '사례분석에서 드러난 한계', '예비 연구의 사례분석에서 드러난 한계')
set_text(P[175], '본 연구는 Peffers 외(2007)의 설계과학연구 절차(문제 식별, 목표 정의, 설계·개발, 시연, 평가, 소통)를 전체 수행 절차로 삼고, 예비 연구의 분석 관점을 Nonaka와 Takeuchi(1995)의 지식 변환 4단계(SECI)로 다시 묶어 분석틀로 사용한다. 지식 명시화의 요소(①~④, ⑥)는 표출화, 검증의 요소와 지식 원본 관리(⑦~⑨, ⑫)는 연결화, 배포와 의견 수집(⑩, ⑪)은 내면화에 해당하며, 앱의 출발점이 된 협력업체 협의와 실무 경험은 공동화로 기술한다(표 2-1). 이 관점에서 사례분석의 핵심 발견은 연결화가 각 앱 안에서만 이루어지고 앱 사이에서는 이루어지지 않았다는 점이며, 이를 지식 유형으로 진단한 결과가 상황적·전략적 지식의 부재(5.1절)이다.')
rep(P[177], '2단계(앱 통합)는 사례분석의 요구사항(표 4-5)에 따라 지식 원본을 단일화하고 계산 도구를 호출 가능한 형태로 정리하는 작업이며, 3단계(온톨로지화)에서 제안하는 프레임워크는 그림 4-2와 같다.', '1단계(앱 통합)는 사례분석의 요구사항(표 4-5)에 따라 지식 원본을 단일화하고 계산 도구를 호출 가능한 형태로 정리하는 작업이며, 2·3단계(온톨로지 구축과 AI 에이전트 구성)에서 구현하는 프레임워크는 그림 4-2와 같다.')
rep(P[180], '사례분석의 결과를', '예비 연구의 사례분석 결과를')
rep(P[184], '프레임워크의 구성과 검증 계획은 표 4-6과 같다.', '프레임워크의 구성 요소와 검증 계획은 표 4-6과 같다.')
set_text(P[188], '비교 평가의 변수 관계에서 독립변수는 검토 방식(조건 A·B·C), 종속변수는 검토 성과(5개 평가 지표)이며, 시나리오 조건은 통제하고 참가자의 선행 지식과 도구 경험은 조사하여 분석에 반영한다(그림 4-8).')
rep(P[197], '또한 본 연구는 도구에 담긴 지식의 특성을 분석한 것으로, 도구가 실제 설계자의 검토 정확도나 소요 시간에 미치는 효과와 4.5~4.7절의 프레임워크의 효과는 검증하지 않았다.', '또한 예비 연구는 도구에 담긴 지식의 특성을 분석한 것으로, 도구와 프레임워크가 실제 설계자의 검토에 미치는 효과는 4단계 비교 평가에서 검증하되, 그 결과는 고정한 앱 버전과 가공한 검토 시나리오의 범위에 한정된다.')
rep(P[197], '본 연구는 저자가 개발한 앱 3개를 대상으로 하여', '본 연구는 저자가 개발한 앱 3개를 출발점으로 하여')
set_text(P[199], '비교 평가의 참가자는 유의표집으로 모집하되 비교·실험 연구의 일반적인 기준(집단별 15명 이상, 반복측정 설계를 쓰면 이를 명시)을 참고하여 계획하고, 예비 실험의 효과크기와 검정력 분석으로 인원을 보완한다. 참가자의 인구통계학적 특성은 빈도분석과 기술통계로 요약하고, 조건 간 차이는 두 조건이면 대응표본 t-검정, 세 조건이면 반복측정 분산분석(자료의 분포에 따라 혼합효과모형 또는 비모수 검정)으로 검증하며 효과크기와 신뢰구간을 함께 보고한다. 검토 소요 시간과 변경 대응속도는 객관 지표로, 요건 입력, 과정과 결과의 정합성, 근거·산식의 적합성에 대한 평가자 의견은 5점 리커트 척도(1: 전혀 그렇지 않다 ~ 5: 매우 그렇다) 문항으로 측정하고 문항의 신뢰도는 Cronbach의 α 0.70 이상을 기준으로 확인한다.')
set_text(P[216], '사례 앱 3개는 저자가 Claude Code(Anthropic)를 활용해 2026년 5월부터 개발·운영하고 있으며, 문제를 수정하거나 기능을 추가할 때마다 저장소에 반영하고 다시 배포하는 방식으로 계속 업데이트하고 있다. 본 계획서의 예비 연구는 이 중 2026년 11월 버전까지의 개발 기록(소스코드, 커밋 이력, 실행 화면)을 사후에 분석한 회고적 사례분석이다. 본 계획서 작성 과정의 소스코드 분석, 독립 계산 대조, 화면 캡처와 그림 작성, 앞선 두 과제(건축계획연구 과제 보고서, 디자인컴퓨팅 연구계획서) 내용의 재구성과 문장 초안 작성, 참고문헌 서지 확인에 생성형 AI(Claude)를 보조 도구로 사용하였으며, 모든 내용은 저자가 검토하여 확정하였다.')

set_text(P[189], '그림 4-8  비교 평가의 변수 관계')
rep(P[197], '후속 연구에서는 분야별 실무 전문가의 독립 판정과 협의 기록으로', '본 연구에서는 분야별 실무 전문가의 독립 판정과 협의 기록으로(4.8절)')
for c in T[5].rows[6].cells:
    for q in c.paragraphs:
        if '(후속 연구)' in q.text: sub_first(q, '(후속 연구)', '(본 연구의 2·3단계)')
# 표 2-3 → 표 3-3: 선행연구 3건 추가
T5r = [['La Rocca (2012)', '지식기반 공학(KBE)의 개념과 언어 기반 기술의 검토', '문헌 검토', '설계 규칙과 공학 지식을 코드로 담아 설계 작업을 지원하는 관점', '개발 전문가 중심의 도구, LLM과의 결합은 다루지 않음'],
       ['Pan 외 (2024)', 'LLM과 지식그래프의 결합 방식 정리(로드맵)', '문헌 종합과 분류 체계 제시', '지식그래프(온톨로지)로 LLM을 보강하는 구조', '일반 분야 대상, 건축 설계 검토와 계산 도구 연동은 미포함'],
       ['Fuchs 외 (2024)', 'LLM을 활용한 건축 법규의 형식 규칙(LegalRuleML) 변환 평가', 'LLM 변환 실험과 결과 평가', 'LLM의 결과를 검증 가능한 형식 지식과 함께 쓰는 방향', '법규 해석 중심, 설비 용량 산정과 공간 영향은 미포함']]
for vals in T5r:
    tr = copy.deepcopy(T[5].rows[-1]._tr); T[5]._tbl.append(tr)
    for c, v in zip(T[5].rows[-1].cells, vals): set_cell(c, v)
# 표 5-2 → 표 4-6: 비교 조건·가설 행은 4.8절로 이동
TB = copy.deepcopy(T[19]._tbl); TBt = Table(TB, T[19]._parent)
for r in list(T[19].rows)[-2:]: T[19]._tbl.remove(r._tr)
# 변수 그림 교체
NEWVARS = figtable(FIG_VARS, T[20])

# ---------- 5) 새 표
t_seci = datatable(T[7], [['SECI 단계', '지식 변환', '세부 요소', '세부 내용'],
    ['공동화', '암묵지 → 암묵지', '협력업체 협의, 실무 경험(기술 항목)', '전기 용량에 따른 장비 대수, 용량 분배 방법'],
    ['표출화', '암묵지 → 형식지', '전문 검토 영역, 적정 변수·단위 입력, 산식·규칙 근거, 근거·가정 표시, 출력·공간 표현', '전기·설비 공학 산식 및 공식, 계수 등을 도입한 계산값 도출 및 공유'],
    ['연결화', '형식지 → 형식지', '문서-코드 일치, 기준 사례 시험, 자체 점검, 지식 원본 관리', '분야별 결과 정리 및 근거 정리'],
    ['내면화', '형식지 → 암묵지', '배포·접근, 의견 수집·처리', '팀원, 전문가에게 배포하고 공유하고 피드백 반영']])
def set_widths(el, cms):
    tw = [str(int(c * 567)) for c in cms]
    grid = el.find(qn('w:tblGrid'))
    for gc, w in zip(grid.findall(qn('w:gridCol')), tw): gc.set(qn('w:w'), w)
    for tr in el.findall(qn('w:tr')):
        for tc, w in zip(tr.findall(qn('w:tc')), tw):
            tcw = tc.find(qn('w:tcPr')).find(qn('w:tcW')); tcw.set(qn('w:w'), w); tcw.set(qn('w:type'), 'dxa')
set_widths(t_seci, [2.2, 2.8, 5.6, 5.4])
t_metric = datatable(TBt, [['평가 지표', '정의', '측정 방법'],
    ['요건 입력', '검토에 필요한 설계 요건(수전용량, IT 용량, 냉각 방식 등)이 누락 없이 입력·확인되었는가', '필수 요건 목록 대비 입력·확인된 항목의 비율, 평가자 의견(5점 척도)'],
    ['과정과 결과의 정합성', '검토의 산정 순서와 결과가 서로 맞고, 산정값이 정답과 일치하는가', '앱 산정값과 연구자 독립 계산으로 만든 정답과 대조(허용 오차 1%), 평가자 의견'],
    ['근거와 검토 산식의 적합성', '제시한 근거와 산식이 실제 출처와 앱의 산식에 맞는가', '출처 문서와 앱 입력 링크 대조, 근거 없이 제시한 수치의 건수, 평가자 의견'],
    ['검토 소요 시간', '요건 입력부터 종합 검토의견 작성까지 걸린 시간', '조건별 작업 시간 기록'],
    ['변경에 따른 대응속도', '설계 조건 변경(수전용량 증설, 냉각 방식 변경) 후 수정된 검토 결과를 내기까지 걸린 시간', '변경 과제의 작업 시간 기록과 수정 누락 항목 수']])
t_q = datatable(TBt, [['유형', '내용', '질문 예시 (가공 수치)'],
    ['계산형', '앱 하나로 답이 정해지는 수치 질문', 'IT 부하 18MW, 3oo4 방식일 때 필요한 변압기 대수와 전기실 수는?'],
    ['기준 조회형', '기준값과 그 출처를 묻는 질문', '발전기실 급기 그릴의 허용 풍속 기준과 출처는?'],
    ['판단형', '계산 결과로 기준 충족 여부를 판단하는 질문', '대안 1의 데이터홀에서 보 아래 환기 공간이 충분한가?'],
    ['복합형', '여러 앱과 관계 지식을 함께 써야 하는 질문', '이중화 방식을 N+1에서 2N으로 바꾸면 전기실과 발전기실의 규모는 어떻게 달라지는가?']])
t_sch = datatable(TBt, [['기간', '연구 단계', '주요 내용'],
    ['2027년 1~2월', '1단계', '앱 지식 목록 추출과 지식 문서(Markdown) 정리, 계산 기능의 API 구성, 평가 과제 작성과 정답 산출'],
    ['2027년 3~4월', '2·3단계', '온톨로지 구축과 검증(SPARQL·SHACL), AI 에이전트 구성과 검토의견서 양식 확정'],
    ['2027년 5월', '4단계', '조건 A·B·C 비교 평가, 전문가 SECI 점검, 평가자 의견 수집'],
    ['2027년 6월', '분석·소통', '결과 분석, 논문 작성과 학술대회 투고']])

# ---------- 6) 본문 재조립
E = lambda *ps: [P[i]._p for i in ps]
seq = E(*range(0, 11))  # 표지, 차례 제목 (차례 항목은 뒤에서 생성)
TOC_AT = len(seq)
seq += E(41, 42, 43, 44)
# 제1장 연구 주제
seq += [h1('제1장 연구 주제'), h2('1.1 연구의 동기')]
seq += [kim(5), kim(6), kim(7), kim(8), kim(9, ('(<그림 1>)', '(그림 1-1)')), kim(10)]
seq += [figtable(FIG_APPS), capf('그림 1-1  개발한 검토 앱 3종의 실행 화면: (a) 전력 이중화, (b) 데이터홀 단면, (c) 발전기실 급·배기'), srcp('자료: 개발 앱 실행 화면, 2026.11 (시범 적용 단계)')]
seq += [h2('1.2 연구의 배경')] + E(47, 48, 49, 50)
seq += [h2('1.3 연구의 필요성'), kim(26), kim(27, ('(<그림 2>)', '(3.3절의 그림 3-1)'))]
seq += [h2('1.4 연구의 범위와 구성'),
        para('연구 대상은 데이터센터의 초기 기획·계획설계 단계에서 건축물의 규모(평면적, 단면 층고)와 전기·설비 시스템 인프라의 규모에 영향을 미치는 전력, 냉각, 비상 전원의 검토 요소이다. 계산 기능은 저자가 생성형 AI로 개발하여 시범 적용 중인 앱 3종의 범위로 한정하며, 분석과 비교 평가에서는 대상 앱의 버전을 고정한다. 실제 프로젝트의 명칭과 수치는 보안을 위해 사용하지 않고, 평가에는 가공한 수치를 쓴다.'),
        para('본 계획서는 앞서 수행한 건축계획연구 과제 보고서(앱 3종의 개발 과정과 원리에 대한 사례분석)와 디자인컴퓨팅 연구계획서(온톨로지 기반 AI 에이전트 프레임워크)를 하나의 연구 proposal로 보완·발전시킨 것이다. 앞의 사례분석은 예비 연구(4.2~4.4절)로 수행하였고, 그 결과를 바탕으로 앱 통합, 온톨로지 구축, AI 에이전트 구성, 비교 평가의 4단계를 계획으로 제시한다. 계획서의 구성은 그림 1-2와 같다.')]
seq += [figtable(FIG_FLOW), capf('그림 1-2  연구계획서의 구성'), srcp('자료: 저자 작성')]
# 제2장 연구 목적
seq += [h1('제2장 연구 목적'), h2('2.1 연구 문제'), kim(15), kim(16),
        capt('표 2-1. SECI 4단계에 따른 앱 3종의 로직 분석'), t_seci, srcp('자료: Nonaka & Takeuchi(1995)의 SECI 모형을 참고하여 재구성; 2026.11 버전 기준'), blank(),
        kim(20, (' 이를 위한 연구 질문은 다음과 같다.', ''))]
seq += [h2('2.2 연구의 목적'),
        para('본 연구는 초기 계획설계의 오류로 인한 추후 설계 변경 리스크를 줄이려는 취지로 개발한 앱을 기존 초기 계획설계 방식에 도입하여 공간 설계의 정합성을 높이는 방법을 제시하는 데 목적을 둔다. 앱은 데이터센터의 스페이스 프로그램(3.3절) 가운데 면적 비중이 큰 전기실, 발전기실, 데이터홀, 냉동기 설치 공간의 시스템을 검토하도록 개발하였다. 본 계획서의 사례는 이 중 전기실(전력 이중화), 데이터홀(단면), 발전기실(급·배기)을 다루며, 냉동기 설치 공간은 시험 단계여서 후속 연구에서 다룬다.'),
        para('연구의 최종 목표는 이 앱들을 통합하여 지식을 온톨로지로 구조화하고, AI 에이전트가 솔루션과 종합 검토의견을 앱에서 직접 도출하는 프레임워크와 이를 시험할 테스트 앱에 이르는 것이다. 앱의 개발 과정과 원리를 분석한 예비 연구는 수행하였으며(4.2~4.4절), 이후의 앱 통합, 온톨로지 구축, AI 에이전트 구성, 비교 평가는 본 계획서에서 계획으로 제시한다.')]
seq += [h2('2.3 연구 질문'), para('본 연구의 목적을 달성하기 위한 연구 질문은 다음과 같다.'), rq(K[21]), rq(K[22]), rq(K[23]),
        kim(59, ('RQ1의 경우 1·2단계, RQ2는 3단계, RQ3은 4단계에서', 'RQ1의 경우 1·2단계(4.5~4.6절), RQ2는 3단계(4.7절), RQ3은 4단계(4.8절)에서'))]
# 제3장 이론적 배경
seq += [h1('제3장 이론적 배경'), h2('3.1 설계 지식의 명시화')] + E(67, 68, 69)
seq += [h2('3.2 바이브 코딩과 Micro-App')] + E(71)
seq += [h2('3.3 데이터센터 초기 계획의 기술 검토 요소')] + [P[73]._p, T[1]._tbl] + E(74, 75, 76, 77) + [T[2]._tbl] + E(78, 79) + [T[3]._tbl] + E(80, 81, 82, 83) + [T[4]._tbl] + E(84, 85, 86)
seq += [h2('3.4 지식기반 설계와 LLM·온톨로지의 결합'),
        para('지식기반 공학(Knowledge Based Engineering, KBE)은 설계 규칙과 공학 지식을 프로그램 코드로 담아 반복적인 설계 작업을 자동화하는 접근으로, 인공지능과 CAD 사이의 영역에서 발전해 왔다(La Rocca, 2012). KBE의 관점에서 보면 저자의 검토 앱은 건축 실무자가 생성형 AI의 도움으로 직접 만든 소규모 KBE 도구이다. 건축 분야에서도 이병수 외(2016)는 건축기획 단계의 매스 규모산정 지식을 지식기반 BIM 시스템으로 구현하였고, 이용주(2020)는 전문가 시스템을 BIM 기반 친환경 설계 지원에 적용하였다. 본 연구는 이 흐름을 이어받되, 개발 전문가가 아닌 실무자가 만든 도구의 지식을 LLM과 결합하는 방법을 다룬다.'),
        para('LLM이 학습하지 않은 지식을 쓰게 하는 대표적인 방법은 외부 문서를 검색해 답변에 넣는 검색 증강 생성(RAG)이다(Lewis 외, 2020). Pan 외(2024)는 LLM과 지식그래프의 결합을 지식그래프로 보강한 LLM, LLM으로 보강한 지식그래프, 둘의 상호 보완으로 나누어 정리하였는데, 본 연구의 에이전트는 이 중 지식그래프(온톨로지)로 보강한 LLM에 해당한다. Fuchs 외(2024)는 LLM으로 건축 법규를 형식화된 규칙 언어(LegalRuleML)로 옮기는 작업을 평가하였다. 이들 연구는 LLM의 답을 그대로 쓰기보다 형식화된 지식이나 검증 가능한 표현과 함께 쓰는 방향을 보여 준다. 본 연구는 여기서 나아가 수치 계산 자체를 실행 가능한 앱에 맡긴다.')] + E(176)
seq += [h2('3.5 선행연구 분석')] + E(52, 88, 89) + [T[5]._tbl] + E(90, 91, 92)
# 제4장 연구 방법
seq += [h1('제4장 연구 방법'), h2('4.1 연구 절차와 프레임워크'),
        kim(37, ('(<그림 3>)', '(그림 4-1)'), ('다음의 4단계로 진행한다', '예비 연구(4.2~4.4절)에 이어 다음의 4단계(4.5~4.8절)로 진행한다')),
        para('설계과학연구는 문제를 해결하는 산출물(artifact)을 만들고 그 효용을 평가하여 지식을 얻는 연구 방법이다. Hevner 외(2004)는 산출물의 설계, 엄밀한 평가, 연구 기여의 명시 등 설계과학연구의 지침을 제시하였고, Peffers 외(2007)는 이를 문제 식별, 목표 정의, 설계·개발, 시연, 평가, 소통의 6단계 절차로 정리하였다. 본 연구는 검토 앱, 온톨로지, AI 에이전트라는 산출물을 만들고 평가하는 연구이므로 이 방법을 연구 절차로 삼는다.'),
        figtable(FIG_DSRM), capf('그림 4-1  연구 과정(DSRM 6단계)'), srcp('자료: Peffers 외(2007)의 DSRM 6단계를 참고하여 재구성')]
seq += E(175, 174, 177) + [T[17]._tbl] + E(178, 179)
seq += [h2('4.2 예비 연구: 분석틀과 조작적 정의')] + E(58, 95) + [T[6]._tbl] + E(96, 97, 98, 99) + [T[7]._tbl] + E(100, 101, 103, 104) + [T[8]._tbl] + E(105, 106, 107)
seq += [h2('4.3 예비 연구: 분석 대상과 앱의 개발 과정')] + E(60, 109, 110) + [T[9]._tbl] + E(111, 112, 113, 114) + [T[10]._tbl] + E(115, 116, 118, 119, 120)
seq += [h2('4.4 예비 연구: 사례분석'), sub('사례 A: 전력 이중화 검토 앱')] + E(125, 126, 127, 128, 129, 130) + [T[12]._tbl] + E(131, 132)
seq += [sub('사례 B: 데이터홀 단면 검토 앱')] + E(134, 135, 136, 137, 138) + [T[13]._tbl] + E(139, 140)
seq += [sub('사례 C: 발전기실 급·배기 계산 앱')] + E(142, 143, 144, 145, 146) + [T[14]._tbl] + E(147, 148)
seq += [h2('4.5 1단계: 앱 통합과 지식 원본 정리'), kim(39)] + E(180, 181) + [T[18]._tbl] + E(182, 183)
seq += [h2('4.6 2단계: 온톨로지 구축'), kim(41)] + E(184, 185) + [T[19]._tbl] + E(186, 187)
onto_p = kim(69, ('임시 시제품을 개발하였다(<그림 4>).', '임시 시제품(테스트 앱, '))
tail_run(onto_p, ' '); link_run(onto_p, ONTO, 'dc-infra-ontolog.vercel.app'); tail_run(onto_p, ')을 개발하였다(그림 4-7).')
seq += [h2('4.7 3단계: AI 에이전트 구성'), kim(43), kim(44), kim(45), kim(46), kim(47), kim(48)] + E(191) + \
       [onto_p, kim(70, ('본 연구에서 진행한다.', '본 연구에서 진행한다. 이 시제품은 임시 시제품으로, 본 계획서의 평가 대상에는 포함하지 않는다.'))] + E(193, 194, 195)
seq += [h2('4.8 4단계: 비교 평가'), kim(50), kim(51), kim(52)] + E(188) + [NEWVARS] + E(189, 190) + \
       [kim(53, ('로 한다.', '로 하며, 지표별 정의와 측정 방법은 표 4-7과 같다.')), capt('표 4-7. 평가 지표와 측정 방법'), t_metric, srcp('자료: 저자 작성'), blank(),
        para('평가 과제는 데이터센터 초기 검토의 질문을 계산형, 기준 조회형, 판단형, 복합형의 4개 유형으로 구성한다(표 4-8). 질문의 수치는 실제 프로젝트를 바탕으로 가공한 값을 쓴다. 계산형과 판단형의 정답은 앱으로 미리 계산해 두고, 앱 결과 자체의 오류를 줄이기 위해 연구자가 독립적으로 계산한 값과 대조한다. 기준 조회형의 정답은 출처 문서의 해당 쪽과 문장으로 정한다. 조건 B와 C는 유형별 15문항, 총 60문항으로 수행하며, LLM의 답은 실행마다 달라질 수 있으므로 질문마다 3회씩 실행한다. 조건 A는 시간 부담을 고려하여 유형별 3문항씩 12문항으로 수행한다.'),
        capt('표 4-8. 평가 과제의 구성'), t_q, srcp('자료: 저자 작성 (질문의 수치는 가공한 예시)'), blank(),
        kim(54),
        para('조건 B와 C의 비교는 같은 질문에 대한 비교이므로 대응 표본 방법을 쓴다. 정답 여부는 McNemar 검정으로, 오차와 평가자 점수는 Wilcoxon 부호순위 검정으로 비교하고, 세 조건이 공통으로 수행한 12문항은 Cochran의 Q 검정과 Friedman 검정으로 조건 전체의 차이를 본 뒤 다중 비교를 보정한다. 평가자 간 일치도는 급내상관계수(ICC)로 보고하며, 표본이 크지 않으므로 검정 결과와 함께 조건별 정답률과 오차의 분포를 그대로 제시한다.')] + E(199) + \
       [kim(55), rq(K[56]), rq(K[57]), rq(K[58]), kim(63), kim(64), kim(65), kim(66)]
seq += [h2('4.9 연구 일정'), para('연구는 약 6개월 동안 다음과 같이 진행할 계획이며, 세부 일정은 지도교수와 협의하여 조정한다(표 4-9). 평가에 참여하는 실무자와 전문가에게는 연구 목적과 자료 사용 범위를 설명하고 동의를 받으며, 실제 프로젝트명과 발주처 정보는 사용하지 않는다.'),
        capt('표 4-9. 연구 일정'), t_sch, srcp('자료: 저자 작성'), blank()]
# 제5장 결과 검토 및 결론
seq += [h1('제5장 결과 검토 및 결론'), h2('5.1 예비 연구 결과의 검토'), sub('분석틀에 따른 종합 비교')] + E(150, 151) + [T[15]._tbl] + E(152, 153, 154, 155, 156, 157, 158)
seq += [sub('기존 실무 방식 대비 앱의 개선점')] + E(160, 161) + [T[16]._tbl] + E(162, 163, 164, 165)
seq += [h2('5.2 예비 연구의 시사점과 제언')] + E(168, 170, 172)
seq += [h2('5.3 기대 결과와 기여'), kim(75), kim(76), kim(77), kim(78), kim(80), kim(81), kim(82), kim(83), kim(84)]
seq += [h2('5.4 연구의 한계와 후속 연구')] + E(197) + \
       [para('또한 비교 평가의 정답은 앱의 계산값을 기준으로 하므로 앱 자체의 오류는 이 평가로 드러나지 않는다. 예비 연구에서 전력 이중화 앱의 33개 조건, 363개 결과를 직접 계산과 대조한 것처럼, 정답 산출 단계에서 독립 계산 대조를 함께 수행한다. LLM은 모델과 버전에 따라 결과가 달라지므로 결과는 평가 시점의 모델에 한정되며, 모델명, 버전, 설정, 실행 날짜를 기록한다.')] + E(198) + \
       [para('후속 연구에서는 다른 설계자가 개발한 도구로 사례를 넓히고, 냉동기 설치 공간 등 시험 단계의 검토 앱을 통합 대상에 추가한다.')]
seq += [h2('5.5 결론'),
        para('본 연구는 데이터센터 초기 기획설계 단계에서 건축가가 전문 분야의 검토 항목을 식별하고 근거를 기반으로 정량적인 검토를 수행할 수 있도록, 실무자가 개발한 검토 앱의 지식을 온톨로지로 구조화하고 LLM 기반 AI 에이전트로 통합하는 프레임워크의 연구 계획이다. 예비 연구에서 앱 3종은 선언적·절차적 지식을 명시화하여 유사 사례의 유추에 의존하던 검토를 정량적인 규칙으로 바꾸었으나, 앱 사이의 상황적·전략적 지식은 설계자에게 남아 있음을 확인하였다. 이에 수치 계산은 검토 앱이, 관계 조회는 온톨로지가, 종합과 설명은 LLM이 맡는 구조를 구성하고, 기존 검토 방식 및 온톨로지 없이 LLM과 앱을 연동한 방식과 비교하여 그 효과를 검증하고자 한다. 연구 결과는 초기 기획설계의 정확도를 높이고 전문 분야의 검토 결과에 따른 설계 변경과 재작업의 리스크를 줄이는 근거가 될 것으로 기대한다.')]
# 참고문헌
NEWREF = {'Dong': 'Fuchs, S., Witbrock, M., Dimyadi, J., & Amor, R. (2024). Using large language models for the interpretation of building regulations. Journal of Engineering, Project, and Production Management, 14(4). https://doi.org/10.32738/JEPPM-2024-0035',
          'Dong2': 'Hevner, A. R., March, S. T., Park, J., & Ram, S. (2004). Design science in information systems research. MIS Quarterly, 28(1), 75–105. https://doi.org/10.2307/25148625',
          'International': 'La Rocca, G. (2012). Knowledge based engineering: Between AI and CAD. Review of a language based technology to support engineering design. Advanced Engineering Informatics, 26(2), 159–179. https://doi.org/10.1016/j.aei.2012.02.002',
          'International2': 'Lewis, P., Perez, E., Piktus, A., Petroni, F., Karpukhin, V., Goyal, N., Küttler, H., Lewis, M., Yih, W., Rocktäschel, T., Riedel, S., & Kiela, D. (2020). Retrieval-augmented generation for knowledge-intensive NLP tasks. Advances in Neural Information Processing Systems, 33, 9459–9474.',
          'Nonaka': 'Pan, S., Luo, L., Wang, Y., Chen, C., Wang, J., & Wu, X. (2024). Unifying large language models and knowledge graphs: A roadmap. IEEE Transactions on Knowledge and Data Engineering, 36(7), 3580–3599. https://doi.org/10.1109/TKDE.2024.3352100'}
seq += E(200)
for i in range(201, 215):
    seq.append(P[i]._p)
    for k in ('Dong', 'International', 'Nonaka'):
        if P[i].text.startswith(k):
            seq.append(clone(P[i], NEWREF[k])._p)
            if k + '2' in NEWREF: seq.append(clone(P[i], NEWREF[k + '2'])._p)
seq += E(*range(215, 224))
seq.append(clone(P[222], '참고  온톨로지 기반 AI 에이전트 임시 시제품 (테스트 앱, 평가 대상 제외)')._p)
up = copy.deepcopy(P[223]._p)
for h in up.findall(qn('w:hyperlink')): up.remove(h)
seq.append(link_run(up, ONTO, ONTO))
set_text(P[224], '※ 사례 앱은 시범 적용 단계의 개발 중인 앱이며 2026년 11월 기준 버전이고, 임시 시제품은 2026년 12월 기준이다. 주소를 클릭하면 해당 앱으로 연결된다.')
seq.append(P[224]._p)

# ---------- 6b) AI 의심 구간 문단을 저자 문체로 교체 (rewrite_map.py)
import os; sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from rewrite_map import RW
from rewrite_map2 import RW2
def apply_rw(seq, RW):
    hits = {k: 0 for k in RW}; new_seq = []
    for el in seq:
        if el.tag == qn('w:p'):
            q = Paragraph(el, BODY._parent); t = q.text.strip()
            ks = [k for k in RW if t.startswith(k)]
            if ks and q.style.name not in ('Heading 1', 'Heading 2'):
                assert len(ks) == 1, ks
                hits[ks[0]] += 1
                for txt in RW[ks[0]]: new_seq.append(clone(q, txt)._p)
                continue
        new_seq.append(el)
    assert all(v == 1 for v in hits.values()), {k: v for k, v in hits.items() if v != 1}
    return new_seq
seq = apply_rw(apply_rw(seq, RW), RW2)

# ---------- 7) 차례 (정적 텍스트, 쪽 번호는 pagemap 결과)
def norm(s): return re.sub(r'\s+', '', s)
heads = []
for el in seq:
    if el.tag != qn('w:p'): continue
    q = Paragraph(el, BODY._parent)
    if q.style.name in ('Heading 1', 'Heading 2'): heads.append((q.style.name, q.text.strip()))
toc = []
for sn, tx in heads:
    tpl = P[12] if sn == 'Heading 1' else P[13]
    n = copy.deepcopy(tpl._p)
    for r in list(n.findall(qn('w:r'))): n.remove(r)
    q = Paragraph(n, tpl._parent); q.add_run(tx); q.add_run().add_tab(); q.add_run(str(PAGES.get(norm(tx), '0')))
    toc.append(n)
seq = seq[:TOC_AT] + toc + seq[TOC_AT:]

# ---------- 8) 본문 교체
sect = body.find(qn('w:sectPr'))
for el in list(body):
    if el is not sect: body.remove(el)
for el in seq: sect.addprevious(el)

# 글자 단위 줄바꿈(양쪽 정렬 간격 완화)
for p in body.iter(qn('w:p')):
    ppr = p.find(qn('w:pPr'))
    if ppr is None: ppr = OxmlElement('w:pPr'); p.insert(0, ppr)
    if ppr.find(qn('w:wordWrap')) is None:
        ww = OxmlElement('w:wordWrap'); ww.set(qn('w:val'), '0')
        AFTER = {qn('w:' + t) for t in ('overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange')}
        anchor = next((c for c in ppr if c.tag in AFTER), None)
        if anchor is not None: anchor.addprevious(ww)
        else: ppr.append(ww)
d.core_properties.title = '연구 proposal'; d.core_properties.author = '임상철'
d.save(OUT); print('saved', OUT, len(heads), 'headings')
