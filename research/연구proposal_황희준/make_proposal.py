# 황희준 교수 기말 리포트: 연구 proposal (연구 주제 → 연구 목적 → 이론적 배경 → 연구 방법 → 결과 검토 및 결론)
import docx, copy
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT

FIG = '/home/user/pango-gmp/research/figures/'
OUT = '연구proposal_2026160492_임상철.docx'
FONT = '맑은 고딕'
URL = {'전력 이중화 검토': 'https://power-redundancy-calculator.vercel.app',
       '데이터홀 단면 검토': 'https://datahall-section-check.vercel.app',
       '발전기실 급·배기 검토': 'https://generator-calc.vercel.app'}

d = docx.Document()
sec = d.sections[0]
sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
sec.top_margin = sec.bottom_margin = Cm(2.2); sec.left_margin = sec.right_margin = Cm(2.2)
st = d.styles['Normal']; st.font.name = FONT; st.font.size = Pt(10)
st.element.rPr.rFonts.set(qn('w:eastAsia'), FONT)
st.paragraph_format.space_after = Pt(3); st.paragraph_format.line_spacing = 1.3

def wrap0(p):
    pPr = p._p.get_or_add_pPr(); w = OxmlElement('w:wordWrap'); w.set(qn('w:val'), '0')
    for c in pPr:
        if c.tag in (qn('w:spacing'), qn('w:ind'), qn('w:jc'), qn('w:rPr')): c.addprevious(w); return
    pPr.append(w)

def run(p, t, b=False, sz=None, c=None, i=False):
    r = p.add_run(t); r.bold = b; r.italic = i
    r.font.name = FONT; r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), FONT)
    if sz: r.font.size = Pt(sz)
    if c: r.font.color.rgb = RGBColor.from_string(c)
    return r

def link(p, t, url):
    rid = p.part.relate_to(url, RT.HYPERLINK, is_external=True)
    h = OxmlElement('w:hyperlink'); h.set(qn('r:id'), rid)
    r = OxmlElement('w:r'); pr = OxmlElement('w:rPr')
    f = OxmlElement('w:rFonts'); f.set(qn('w:ascii'), FONT); f.set(qn('w:hAnsi'), FONT); f.set(qn('w:eastAsia'), FONT); pr.append(f)
    col = OxmlElement('w:color'); col.set(qn('w:val'), '0563C1'); pr.append(col)
    u = OxmlElement('w:u'); u.set(qn('w:val'), 'single'); pr.append(u)
    r.append(pr); tt = OxmlElement('w:t'); tt.text = t; tt.set(qn('xml:space'), 'preserve'); r.append(tt); h.append(r); p._p.append(h)

def P(t, b=False, sz=None, al='j', ind=True, c=None, sa=3, links=True):
    p = d.add_paragraph(); wrap0(p)
    p.alignment = {'j': WD_ALIGN_PARAGRAPH.JUSTIFY, 'c': WD_ALIGN_PARAGRAPH.CENTER, 'l': WD_ALIGN_PARAGRAPH.LEFT}[al]
    if ind: p.paragraph_format.first_line_indent = Cm(0.5)
    p.paragraph_format.space_after = Pt(sa)
    # 앱 이름에 배포 앱 링크
    segs = [(t, None)]
    if links:
        for name, u in URL.items():
            nxt = []
            for s, uu in segs:
                if uu is None and name in s:
                    a, z = s.split(name, 1); nxt += [(a, None), (name, u), (z, None)]
                else: nxt.append((s, uu))
            segs = nxt
    for s, uu in segs:
        if not s: continue
        if uu: link(p, s, uu)
        else: run(p, s, b, sz, c)
    return p

def H1(t, sub=None):
    p = d.add_paragraph(); p.paragraph_format.space_before = Pt(12); p.paragraph_format.space_after = Pt(4); p.paragraph_format.keep_with_next = True
    run(p, t, True, 13)
    if sub: run(p, '   ' + sub, False, 9, '808080')

def H2(t):
    p = d.add_paragraph(); p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(2); p.paragraph_format.keep_with_next = True
    run(p, t, True, 10.5)

def CAP(t, src=None):
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(0); p.paragraph_format.keep_with_next = bool(src)
    run(p, t, True, 9)
    if src:
        q = d.add_paragraph(); q.alignment = WD_ALIGN_PARAGRAPH.CENTER; q.paragraph_format.space_after = Pt(8); run(q, src, False, 8, '555555')

def shade(cell, color):
    tcPr = cell._tc.get_or_add_tcPr(); s = OxmlElement('w:shd'); s.set(qn('w:val'), 'clear'); s.set(qn('w:color'), 'auto'); s.set(qn('w:fill'), color); tcPr.append(s)

def TBL(head, rows, widths, sz=8.5, cap=None, src=None, center_cols=(0,)):
    if cap:
        p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before = Pt(4); p.paragraph_format.space_after = Pt(2); p.paragraph_format.keep_with_next = True
        run(p, cap, True, 9)
    t = d.add_table(rows=1 + len(rows), cols=len(head)); t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, h in enumerate(head):
        c = t.rows[0].cells[j]; c.text = ''; pp = c.paragraphs[0]; pp.alignment = WD_ALIGN_PARAGRAPH.CENTER; run(pp, h, True, sz); shade(c, 'E7E6E3')
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            c = t.rows[i + 1].cells[j]; c.text = ''; pp = c.paragraphs[0]; wrap0(pp)
            pp.alignment = WD_ALIGN_PARAGRAPH.CENTER if j in center_cols else WD_ALIGN_PARAGRAPH.LEFT
            run(pp, v, False, sz)
    for row in t.rows:
        for j, w in enumerate(widths): row.cells[j].width = Cm(w)
        for c in row.cells:
            for pp in c.paragraphs: pp.paragraph_format.space_after = Pt(0); pp.paragraph_format.line_spacing = 1.1
    if src:
        q = d.add_paragraph(); q.alignment = WD_ALIGN_PARAGRAPH.CENTER; q.paragraph_format.space_after = Pt(8); run(q, src, False, 8, '555555')
    else:
        d.add_paragraph().paragraph_format.space_after = Pt(2)

def IMG(f, w):
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after = Pt(2); p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(f, width=Cm(w))

# ---------------- 표지
for _ in range(5): d.add_paragraph()
P('연 구 계 획 서 (Research Proposal)', True, 12, 'c', False, '555555', 18)
P('계산 앱·온톨로지·LLM의 역할 분리에 기반한', True, 18, 'c', False, sa=0)
P('데이터센터 초기 설계 검토 에이전트의 설계와 평가', True, 18, 'c', False, sa=10)
P('— 실무자가 개발한 검토 앱의 지식 활용을 중심으로 —', False, 12, 'c', False, sa=14)
P('Design and Evaluation of a Review Agent for Early-Stage Data Center Design\nBased on the Role Separation of Calculation Apps, Ontology, and LLM', False, 10, 'c', False, '555555', 60)
for _ in range(6): d.add_paragraph()
P('담당교수  황희준', False, 12, 'c', False, sa=6)
P('2026년 12월', False, 12, 'c', False, sa=30)
P('한양대학교 공학대학원 건축학전공', False, 12, 'c', False, sa=4)
P('임상철 (2026160492)', True, 12, 'c', False, sa=0)
d.paragraphs[-1].runs[-1].add_break(WD_BREAK.PAGE)

# ---------------- 1. 연구 주제
H1('1. 연구 주제')
H2('1.1 주제와 배경')
P('건축 기획과 초기 계획설계 단계의 결정은 이후 건축물의 성능과 생애주기 비용에 큰 영향을 준다(Bragança et al., 2014). 그러나 이 단계에서는 전기·설비 등 전문 협력업체와 계약이 이루어지지 않은 경우가 많아, 건축가가 유사 사례와 경험, 협력업체의 비공식적인 도움으로 규모를 가정하는 경우가 많다. 데이터센터는 서버실·항온항습실의 메인 층 연면적과 기계·전기실 연면적이 일반적으로 1:1로 요구될 만큼(김재성·이원재, 2018) 설비 공간의 비중이 크다. 따라서 초기 가정이 이후 전문 검토 결과와 다르면 전기실, 발전기실, 데이터홀의 규모와 층고가 바뀌는 설계 변경으로 이어진다.')
P('저자는 이 문제를 줄이기 위해 협력업체와의 협의에서 습득한 검토 방법을 바탕으로, 생성형 AI(Claude Code)를 활용하여 데이터센터 검토 앱 3종(전력 이중화 검토, 데이터홀 단면 검토, 발전기실 급·배기 검토)을 개발하였다(2026년 5월~11월, <그림 1>). 이 앱들은 입력 변수, 산식, 기준값을 코드로 담고 있어 같은 입력에 항상 같은 결과를 내며, 현재 저자와 동료 실무자가 사용하고 협력업체가 결과를 보며 의견을 주는 방식으로 시범 적용 중이다. 본 연구는 이러한 앱을 실무자의 경험 지식이 실행 가능한 형태로 옮겨진 것, 곧 "실행 가능한 명시지"로 본다.')
P('그러나 앱은 분야별로 흩어져 있어 하나의 조건 변경이 다른 공간에 미치는 영향을 함께 보여 주지 못한다. 한편 대규모 언어 모델(LLM)은 여러 검토를 엮어 설명하는 데 유용하지만, 근거 없이 수치를 만들어 내는 문제가 있어 설계 검토의 근거로 그대로 쓰기 어렵다. 이에 본 연구는 계산은 검토 앱이, 기준값과 검토 항목 사이의 관계는 온톨로지가, 질의 해석과 검토의견서 작성은 LLM이 맡도록 역할을 나눈 초기 설계 검토 에이전트를 연구 주제로 한다.')
IMG(FIG + 'fig_plan_apps.png', 16.0)
CAP('<그림 1> 저자가 개발한 검토 앱 3종의 실행 화면: (a) 전력 이중화, (b) 데이터홀 단면, (c) 발전기실 급·배기', '자료: 저자 개발 앱 실행 화면, 2026.11 (시범 적용 단계)')
H2('1.2 연구 범위')
P('연구 대상은 데이터센터의 초기 기획·계획설계 단계에서 건축 규모(평면적, 단면 층고)에 영향을 주는 전력, 냉각, 비상 전원의 검토 항목이다. 계산 기능은 저자가 개발한 앱 3종의 범위로 한정하며, 앱은 연구 기간 동안 버전을 고정하여 사용한다. 실제 프로젝트의 명칭과 수치는 보안을 위해 별칭으로 바꾸거나 가공하여 사용하고, 가공한 값임을 명시한다. 현재 앱과 LLM을 연결해 본 임시 시제품이 있으나, 이는 도구 호출이 가능한지만 확인한 단계이므로 평가 대상에서 제외한다.')

# ---------------- 2. 연구 목적
H1('2. 연구 목적')
P('본 연구의 목적은 실무자가 개발한 검토 앱의 지식을 온톨로지와 LLM에 연결하여, 수치는 정해진 산식으로만 계산하고 근거를 추적할 수 있는 데이터센터 초기 설계 검토 에이전트를 설계하고, 그 효과를 비교 실험과 전문가 평가로 검증하는 데 있다. 이를 통해 해결하려는 문제는 다음 세 가지이다.')
P('첫째, 초기 단계에서 건축가가 전문 분야의 검토 항목과 근거를 확보하기 어렵다. 둘째, 개발된 앱의 지식이 분야별로 흩어져 있어 검토 항목 사이의 영향 관계(예: 이중화 방식 변경이 전기실, 냉각 장비, 발전기실 규모에 미치는 영향)가 설계자의 경험에만 남아 있다. 셋째, LLM만으로 검토하면 수치와 기준을 근거 없이 만들어 낼 수 있다. 이를 위한 연구 질문은 다음과 같다.')
for t in ['RQ1. 실무자가 개발한 검토 앱의 지식(산식, 기준값, 적용 조건)을 출처와 함께 온톨로지로 누락·불일치 없이 옮기고, 앱이 수정될 때에도 두 지식의 일치를 유지할 수 있는가?',
          'RQ2. 계산은 앱, 기준과 관계는 온톨로지, 조율과 서술은 LLM이 맡는 구조는 LLM 단독 또는 문서 검색을 더한 방식에 비해 수치 정확도, 근거 추적성, 기준 준수를 얼마나 높이고 환각을 얼마나 줄이는가?',
          'RQ3. 실무 설계자와 전문가는 이 구조가 작성한 검토 결과를 신뢰하고 실무에 활용할 수 있다고 판단하는가? 또한 설계자 단독 검토에 비해 검토 소요 시간이 줄어드는가?']:
    p = P(t, ind=False); p.paragraph_format.left_indent = Cm(0.5)
P('연구의 산출물은 앱 지식을 정리한 지식 문서와 온톨로지, 검토 에이전트, 평가 질문 세트, 그리고 조건별 비교 결과이다. 평가 질문 세트와 평가 절차는 이후 다른 시설 유형의 검토 도구를 평가할 때도 다시 쓸 수 있도록 공개 가능한 형태(가공 수치)로 정리한다.')

# ---------------- 3. 이론적 배경
H1('3. 이론적 배경')
H2('3.1 설계 지식의 명시화')
P('Nonaka와 Takeuchi(1995)는 개인의 경험에 축적된 암묵지가 표출화를 거쳐 조직이 공유할 수 있는 형식지로 바뀌고, 형식지끼리 결합(연결화)되며, 다시 실무에서 체화(내면화)되는 순환을 지식 창조의 과정으로 설명하였다. 저자의 앱 개발은 협력업체와의 협의에서 얻은 노하우를 입력, 산식, 출력으로 옮긴 표출화에 해당한다. 그러나 앱이 서로 연결되어 있지 않아 연결화는 각 앱 안에서만 일어난다.')
P('설계 지식은 유형에 따라 선언적 지식(입력값·기준), 절차적 지식(산식·계산 순서), 상황적 지식(조건과 연결 관계), 전략적 지식(검토 순서와 판단)으로 나누어 볼 수 있다(de Jong & Ferguson-Hessler, 1996; 이병수, 2016). 기존 앱은 선언적·절차적 지식을 담고 있으며, 상황적·전략적 지식은 아직 설계자의 경험에 남아 있다. 본 연구에서 온톨로지는 상황적 지식을, LLM의 조율은 전략적 지식의 일부를 다루는 수단으로 본다.')
H2('3.2 지식기반 공학과 실행 가능한 지식')
P('지식기반 공학(Knowledge Based Engineering, KBE)은 설계 규칙과 공학 지식을 프로그램 코드로 담아 반복적인 설계 작업을 자동화하는 접근으로, 인공지능과 CAD 사이의 영역에서 발전해 왔다(La Rocca, 2012). KBE의 관점에서 보면 저자의 검토 앱은 건축 실무자가 생성형 AI의 도움으로 직접 만든 소규모 KBE 도구이다. 건축 분야에서도 이병수 외(2016)는 건축기획 단계의 매스 규모산정 지식을 지식기반 BIM 시스템으로 구현하였고, 이용주(2020)는 전문가 시스템을 BIM 기반 친환경 설계 지원에 적용하였다. 본 연구는 이 흐름을 이어받되, 개발 전문가가 아닌 실무자가 만든 도구의 지식을 LLM과 결합하는 방법을 다룬다.')
H2('3.3 LLM과 지식의 결합')
P('LLM이 학습하지 않은 지식을 쓰게 하는 대표적인 방법은 외부 문서를 검색해 답변에 넣는 검색 증강 생성(RAG)이다(Lewis et al., 2020). Pan et al.(2024)은 LLM과 지식그래프의 결합을 지식그래프로 보강한 LLM, LLM으로 보강한 지식그래프, 둘의 상호 보완으로 나누어 정리하였는데, 본 연구의 에이전트는 이 중 지식그래프(온톨로지)로 보강한 LLM에 해당한다. 건축 분야에서는 Chen et al.(2024)이 LLM, 딥러닝, 온톨로지를 결합하여 BIM 규정 검토를 자동화하였고, Dong et al.(2025)은 LLM 기반 다중 에이전트로 BIM 설계 조정을 지원하였다. Fuchs et al.(2024)은 LLM으로 건축 법규를 형식화된 규칙 언어(LegalRuleML)로 옮기는 작업을 평가하였다. 이들 연구는 LLM의 답을 그대로 쓰기보다 형식화된 지식이나 검증 가능한 표현과 함께 쓰는 방향을 보여 준다. 본 연구는 여기서 한 걸음 더 나아가 수치 계산 자체를 실행 가능한 앱에 맡긴다.')
H2('3.4 데이터센터의 초기 계획')
P('데이터센터는 서버를 수용하는 데이터홀, 이를 지원하는 전기·기계 설비 공간, 운영 공간으로 구성되며(이명진, 2021), 전력 이중화 방식과 용량은 전기실 규모를, 발전기의 급·배기 풍량은 입면 개구와 층고를, 랙 배치와 냉각 방식은 데이터홀의 층고와 건물 규모를 정한다. 전 세계 데이터센터의 전력 수요는 2030년까지 두 배 이상 늘어날 것으로 전망되어(International Energy Agency, 2025), 초기 계획 단계에서 이러한 관계를 빠르게 검토할 필요가 커지고 있다.')
H2('3.5 설계과학연구')
P('설계과학연구는 문제를 해결하는 산출물(artifact)을 만들고 그 효용을 평가하여 지식을 얻는 연구 방법이다. Hevner et al.(2004)은 산출물의 설계, 엄밀한 평가, 연구 기여의 명시 등 설계과학연구의 지침을 제시하였고, Peffers et al.(2007)은 이를 문제 식별, 목표 정의, 설계·개발, 시연, 평가, 소통의 6단계 절차로 정리하였다. 본 연구는 검토 앱, 온톨로지, 에이전트라는 산출물을 만들고 평가하는 연구이므로 이 방법을 연구 절차로 삼는다.')
H2('3.6 선행연구 종합')
TBL(['구분', '선행연구', '본 연구에서 참고하는 점', '본 연구와의 차이'], [
 ['지식 명시화', 'Nonaka & Takeuchi(1995), de Jong & Ferguson-Hessler(1996), 이병수(2016)', '지식 변환 단계, 지식 유형 구분', '실무자가 만든 앱을 지식의 표출 결과로 보고 연결화를 구현'],
 ['지식기반 설계 도구', 'La Rocca(2012), 이병수 외(2016), 이용주(2020)', '설계 규칙을 코드로 담는 방식', '개발 전문가가 아닌 실무자가 생성형 AI로 개발한 도구를 대상으로 함'],
 ['LLM·지식 결합', 'Lewis et al.(2020), Pan et al.(2024), Chen et al.(2024), Dong et al.(2025), Fuchs et al.(2024)', '문서 검색, 지식그래프 보강, 규칙 형식화, 다중 에이전트 구조', '수치 계산을 실행 가능한 앱에 맡기고 요소별 효과를 비교 실험으로 분리'],
 ['데이터센터 계획', '김재성·이원재(2018), 이명진(2021), IEA(2025)', '공간 구성과 설비 비중, 전력 수요 전망', '설비 용량 산정을 건축 공간 검토로 연결하는 도구를 다룸'],
 ['연구 방법', 'Hevner et al.(2004), Peffers et al.(2007)', '산출물 개발과 평가의 절차', '이미 개발한 앱을 출발점으로 반복 개선']],
 [2.4, 4.6, 4.2, 5.4], cap='<표 1> 선행연구와 본 연구의 관계')
P('정리하면, 선행연구는 설계 지식의 구조화, LLM과 지식그래프의 결합, 건축 규정 검토의 자동화 가능성을 보여 주었다. 그러나 조사한 범위에서는 실무자가 개발한 계산 도구의 지식을 온톨로지와 LLM에 연결하고, 각 요소가 검토의 정확도와 근거에 주는 효과를 나누어 평가한 연구는 확인되지 않았다. 본 연구는 이 공백을 다룬다.')

# ---------------- 4. 연구 방법
H1('4. 연구 방법')
H2('4.1 연구 절차')
P('연구는 Peffers et al.(2007)의 6단계 절차에 따라 진행한다. 저자가 이미 수행한 일과 앞으로 수행할 일을 구분하면 <표 2>와 같다.')
TBL(['단계', '본 연구의 내용', '상태'], [
 ['1. 문제 식별', '초기 단계의 전문 분야 검토 공백, 앱 지식의 분산, LLM의 수치 환각', '실무 경험으로 확인'],
 ['2. 목표 정의', '수치는 앱으로만 계산, 근거 추적, 기준의 일관성, 사람의 지식 승인', '설계 원칙으로 정리'],
 ['3. 설계·개발', '검토 앱 3종(완료), 지식 문서·온톨로지·에이전트 구성(계획)', '일부 완료'],
 ['4. 시연', '가공 수치를 쓴 프로젝트 사례 1~2건에 적용', '계획'],
 ['5. 평가', '조건별 비교 실험(RQ1·RQ2), 전문가 평가와 소요 시간 측정(RQ3)', '계획'],
 ['6. 소통', '국내 학술대회 발표, 앱과 지식 문서의 조직 내 공유', '계획']],
 [2.4, 11.0, 3.2], cap='<표 2> 설계과학연구 6단계에 따른 연구 절차', center_cols=(0, 2))
H2('4.2 검토 에이전트의 구성')
P('에이전트는 세 개의 층으로 구성한다(<그림 2>(a)). 계산 층은 검토 앱 3종의 계산 기능을 API로 호출할 수 있게 정리한 것으로, 같은 입력에 같은 결과를 낸다. 지식 층은 앱의 산식과 기준값, 적용 조건, 출처, 그리고 검토 항목 사이의 영향 관계를 온톨로지(OWL/RDF)로 표현한다. 조율 층의 LLM은 설계자의 질의를 해석하여 필요한 앱을 호출하고, 온톨로지에서 관련 기준과 관계를 찾아 근거와 함께 검토의견서를 작성한다.')
P('설계 원칙은 세 가지이다. 첫째, 수치는 앱의 계산 결과만 쓰고 LLM이 직접 만든 수치는 오답으로 본다. 둘째, 온톨로지에는 출처가 있고 실무자가 승인한 지식만 반영한다. 셋째, 검토의견서는 확인된 사실과 추론에 따른 미확정 사항을 구분하여 쓴다. 온톨로지에 표현된 관계는 지식을 구조화하기 위한 것이며 물리적 인과관계를 실증한 것은 아니다.')
IMG('fig_structure.png', 16.5)
CAP('<그림 2> 검토 에이전트의 구성(a)과 비교 실험의 조건(b)', '자료: 저자 작성')
H2('4.3 RQ1: 앱 지식의 온톨로지 이전과 일치 유지')
P('먼저 앱 3종의 소스코드에서 입력 변수, 상수, 산식, 경고 조건을 목록으로 추출하고, 각 항목에 출처(카탈로그, 협력업체 협의, 저자 가정)를 붙여 지식 문서로 정리한다. 이 문서를 바탕으로 온톨로지를 구축한 뒤, 코드 목록과 온톨로지 항목을 1:1로 대조하여 누락과 불일치의 수를 센다. 또한 기준 사례 입력에 대해 앱의 계산 결과와 온톨로지에 기록된 기준·산식으로 다시 구한 결과가 같은지 확인하는 시험을 만들고, 앱을 수정할 때마다 이 시험을 다시 실행하여 일치가 유지되는지 기록한다. 온톨로지의 구조는 미리 정한 역량 질문에 대한 SPARQL 질의와 SHACL 제약 검사로 점검한다.')
H2('4.4 RQ2: 조건별 비교 실험')
P('요소를 하나씩 더하는 5개 조건을 비교한다(<그림 2>(b)). 조건 0은 설계자 단독 검토, 조건 1은 LLM 단독, 조건 2는 LLM에 자료 문서 검색을 더한 방식, 조건 3은 여기에 온톨로지를, 조건 4는 계산 앱 호출까지 더한 전체 구조이다. 조건 1~4는 같은 LLM 모델과 버전, 같은 설정으로 수행하며, 모델명과 실행 날짜를 기록한다. 조건 사이의 차이로 문서 검색, 온톨로지, 계산 앱 각각의 효과를 나누어 본다.')
P('평가 질문은 60개로 구성하며, 계산형, 기준 조회형, 판단형, 복합형의 4개 유형을 각 15개씩 만든다(<표 3>). 질문의 수치는 실제 프로젝트를 바탕으로 가공한 값을 쓴다. 계산형과 판단형의 정답은 앱으로 미리 계산해 두고, 앱 결과 자체의 오류를 줄이기 위해 연구자가 독립적으로 계산한 값과 대조한다. 기준 조회형의 정답은 출처 문서의 해당 쪽과 문장으로 정한다. LLM의 답은 실행마다 달라질 수 있으므로 조건 1~4는 질문마다 3회씩 실행한다. 조건 0은 시간 부담을 고려하여 유형별 3문항씩 12문항으로 수행한다.')
TBL(['유형', '내용', '질문 예시 (가공 수치)'], [
 ['계산형', '앱 하나로 답이 정해지는 수치 질문', 'IT 부하 18MW, 3oo4 방식일 때 필요한 변압기 대수와 전기실 수는?'],
 ['기준 조회형', '기준값과 그 출처를 묻는 질문', '발전기실 급기 그릴의 허용 풍속 기준과 출처는?'],
 ['판단형', '계산 결과로 기준 충족 여부를 판단하는 질문', '대안 1의 데이터홀에서 보 아래 환기 공간이 충분한가?'],
 ['복합형', '여러 앱과 관계 지식을 함께 써야 하는 질문', '이중화 방식을 N+1에서 2N으로 바꾸면 전기실과 발전기실의 규모는 어떻게 달라지는가?']],
 [2.4, 5.6, 8.6], cap='<표 3> 평가 질문 세트의 구성 (유형별 15문항, 총 60문항)')
TBL(['구분', '지표', '측정 방법'], [
 ['수치 정확도', '정답과 일치한 비율, 상대 오차', '앱으로 미리 계산한 정답과 자동 비교 (허용 오차 1%)'],
 ['근거 추적성', '인용한 출처가 실제로 있고 내용이 맞는 비율', '출처 문서의 쪽과 문장 대조'],
 ['기준 준수', '기준 위반을 찾아낸 비율', '위반을 일부러 넣은 질문으로 확인'],
 ['환각', '근거 없이 만든 수치·기준의 건수', '평가자 2인이 각자 판정 후 협의'],
 ['전문가 평가', '정확성, 실무 유용성, 신뢰도 (5점 척도)', '외부 평가자 3인, 조건을 가린 상태에서 평가'],
 ['효율', '검토 소요 시간', '같은 과제를 설계자 단독(조건 0)과 에이전트 보조(조건 4)로 수행']],
 [2.6, 5.6, 8.4], cap='<표 4> 평가 지표와 측정 방법')
P('분석은 같은 질문에 대한 조건 간 비교이므로 대응 표본 방법을 쓴다. 정답 여부는 Cochran의 Q 검정으로 조건 전체의 차이를 보고, 인접한 조건끼리는 McNemar 검정으로 비교하되 다중 비교를 보정한다. 상대 오차와 전문가 점수는 Friedman 검정과 Wilcoxon 부호순위 검정으로 비교한다. 표본이 크지 않으므로 검정 결과와 함께 조건별 정답률과 오차의 분포를 그대로 보고한다.')
H2('4.5 RQ3: 전문가 평가와 사례 적용')
P('외부 평가자는 건축설계 실무자 2인과 전기·설비 분야 전문가 1인으로 구성한다. 평가자는 어느 조건의 결과인지 알 수 없도록 가린 검토의견서를 받아 정확성, 실무 유용성, 신뢰도를 5점 척도로 평가하고, 평가자 간 일치도(급내상관계수)를 함께 보고한다. 사례 적용은 가공 수치를 쓴 프로젝트 1~2건에서 수전용량 증설이나 냉각 방식 변경 같은 조건 변경을 주고, 설계자 단독 검토와 에이전트 보조 검토의 소요 시간을 측정한다. 평가 후에는 평가자 면담으로 결과를 믿고 쓸 수 있다고 본 이유와 그렇지 않은 이유를 기록한다.')
H2('4.6 연구 일정')
TBL(['기간', '내용'], [
 ['2027년 1~2월', '앱 지식 목록 추출과 지식 문서 정리, 온톨로지 구축, 평가 질문 세트 작성과 정답 산출 (RQ1)'],
 ['2027년 3~4월', '에이전트 구성, 조건 1~4 비교 실험, 조건 0 수행 (RQ2)'],
 ['2027년 5월', '외부 전문가 평가, 사례 적용과 소요 시간 측정, 면담 (RQ3)'],
 ['2027년 6월', '결과 분석, 논문 작성과 학술대회 투고']],
 [3.4, 13.2], cap='<표 5> 연구 일정 (약 6개월)', center_cols=(0,))
P('평가에 참여하는 전문가에게는 연구 목적과 자료 사용 범위를 설명하고 동의를 받는다. 실제 프로젝트명과 발주처 정보는 사용하지 않는다.')

# ---------------- 5. 결과 검토 및 결론
H1('5. 결과 검토 및 결론')
H2('5.1 예상 결과와 검토 기준')
P('연구 질문별로 기대하는 결과와 이를 판단할 기준은 다음과 같다.')
for t in ['H1 (RQ1). 앱 3종의 지식 목록과 온톨로지 항목 사이에 누락과 불일치가 없고, 앱을 수정한 뒤에도 기준 사례 시험의 결과가 일치할 것이다. 불일치가 나오면 그 원인(문서화 누락, 산식 변경, 출처 불명)을 분류하여 지식 이전 절차를 보완한다.',
          'H2 (RQ2). 조건 4는 조건 1·2에 비해 수치 정확도가 높고 환각이 적으며, 조건 3은 조건 2에 비해 근거 추적성과 기준 준수가 높을 것이다. 조건 3과 4의 차이는 계산형·판단형 질문에서, 조건 2와 3의 차이는 기준 조회형·복합형 질문에서 크게 나타날 것으로 예상한다.',
          'H3 (RQ3). 조건 4의 검토의견서는 전문가 평가에서 다른 조건보다 높은 점수를 받고, 같은 과제의 검토 소요 시간은 설계자 단독 검토보다 짧을 것이다.']:
    p = P(t, ind=False); p.paragraph_format.left_indent = Cm(0.5)
P('결과가 가설과 다르게 나와도 의미가 있다. 예를 들어 조건 3과 4의 차이가 작다면 온톨로지에 담긴 기준만으로도 상당 부분의 검토가 가능하다는 뜻이고, 조건 2와 3의 차이가 작다면 잘 정리된 문서 검색으로도 충분하다는 뜻이 된다. 이 경우 온톨로지 구축에 드는 노력과 효과를 비교하여 실무에 맞는 구성을 제안한다. 질문 유형별로 결과를 나누어 보는 이유도 어떤 검토에 어떤 요소가 필요한지를 구체적으로 밝히기 위해서이다.')
H2('5.2 기대 기여')
P('학문적으로는 실무자가 만든 계산 도구를 "실행 가능한 명시지"로 보고, 이를 온톨로지와 LLM에 연결하는 구조와 각 요소의 효과를 나누어 평가하는 방법을 제시한다. 이는 지식기반 공학과 LLM·지식그래프 결합 연구를 건축 초기 설계 검토로 잇는 사례가 된다. 실무적으로는 초기 기획설계 단계에서 건축가가 근거를 갖춘 정량 검토를 빠르게 할 수 있게 하여 설계 변경과 재작업을 줄이는 데 기여할 수 있다. 또한 개인의 실무 지식을 앱, 지식 문서, 온톨로지로 남겨 조직이 함께 쓰고 고쳐 나가는 지식 관리 체계로 활용할 수 있다.')
H2('5.3 연구의 한계')
for t in ['첫째, 앱의 개발자가 곧 연구자이므로 평가에 편향이 생길 수 있다. 이를 줄이기 위해 외부 평가자를 두고, 조건을 가린 상태에서 평가하며, 질문 세트는 외부 전문가의 검토를 받아 확정한다.',
          '둘째, 정답이 앱의 계산값이므로 앱 자체의 오류는 이 실험으로 드러나지 않는다. 기존에 연구자가 전력 이중화 앱의 33개 조건, 363개 결과를 직접 계산과 대조한 것처럼, 정답 산출 단계에서 독립 계산 대조를 함께 수행한다.',
          '셋째, LLM은 모델과 버전에 따라 결과가 달라지므로 결과는 실험 시점의 모델에 한정된다. 모델명, 버전, 설정, 실행 날짜를 기록한다.',
          '넷째, 연구 대상이 데이터센터와 저자가 개발한 앱 3종에 한정되며, 질문 60개와 평가자 3인은 일반화하기에 작은 규모이다. 다른 특수 시설과 더 큰 규모의 평가는 후속 연구로 남긴다.']:
    P(t)
H2('5.4 결론')
P('본 연구는 초기 설계 단계에서 건축가가 전문 분야의 검토를 근거와 함께 수행할 수 있도록, 실무자가 개발한 검토 앱의 지식을 온톨로지와 LLM에 연결한 검토 에이전트를 설계하고 평가하는 연구 계획이다. 핵심은 LLM에 모든 판단을 맡기는 것이 아니라 계산, 기준, 서술의 역할을 나누어 각자가 잘하는 일을 맡기는 데 있다. 요소를 하나씩 더하는 비교 실험으로 그 효과를 나누어 확인하고, 외부 전문가의 평가로 실무에서 쓸 수 있는지를 검토한다. 이 결과는 건축 실무의 암묵지를 검증 가능한 형태로 남기고 AI와 연결하는 방법에 대한 근거가 될 것이다.')

# ---------------- 참고문헌
H1('참고문헌')
REFS = ['김재성, 이원재. (2018). 2000년대 이후 국내 데이터센터의 실(room) 프로그램과 공간구성에 관한 연구. 한국문화공간건축학회논문집, 61, 149–157.',
'이명진. (2021). 데이터센터의 공간구성. 대한설비공학회 동계학술발표대회 논문집, 160–163.',
'이병수. (2016). 건축기획단계 매스 규모산정을 위한 지식기반 BIM 시스템 구현 [석사학위논문, 한양대학교 대학원].',
'이병수, 지승열, 전한종. (2016). 건축기획 매스 규모산정의 설계지식 재현을 위한 지식기반 BIM 시스템 구현. 한국CDE학회 논문집, 21(3), 252–266. https://doi.org/10.7315/CDE.2016.252',
'이용주. (2020). 인공지능 기술의 전문가 시스템을 활용한 BIM 기반 친환경 건축 설계지원에 관한 연구 [박사학위논문, 한양대학교].',
'Bragança, L., Vieira, S. M., & Andrade, J. B. (2014). Early stage design decisions: The way to achieve sustainable buildings at lower costs. The Scientific World Journal, 2014, Article 365364. https://doi.org/10.1155/2014/365364',
'Chen, N., Lin, X., Jiang, H., & An, Y. (2024). Automated building information modeling compliance check through a large language model combined with deep learning and ontology. Buildings, 14(7), Article 1983. https://doi.org/10.3390/buildings14071983',
'de Jong, T., & Ferguson-Hessler, M. G. M. (1996). Types and qualities of knowledge. Educational Psychologist, 31(2), 105–113.',
'Dong, Y., Zhan, Z., Hu, Y., Doe, D. M., & Han, Z. (2025). AI BIM coordinator for non-expert interaction in building design using LLM-driven multi-agent systems. Automation in Construction, 180, Article 106563. https://doi.org/10.1016/j.autcon.2025.106563',
'Fuchs, S., Witbrock, M., Dimyadi, J., & Amor, R. (2024). Using large language models for the interpretation of building regulations. Journal of Engineering, Project, and Production Management, 14(4). https://doi.org/10.32738/JEPPM-2024-0035',
'Hevner, A. R., March, S. T., Park, J., & Ram, S. (2004). Design science in information systems research. MIS Quarterly, 28(1), 75–105. https://doi.org/10.2307/25148625',
'International Energy Agency. (2025). Energy and AI. https://www.iea.org/reports/energy-and-ai',
'La Rocca, G. (2012). Knowledge based engineering: Between AI and CAD. Review of a language based technology to support engineering design. Advanced Engineering Informatics, 26(2), 159–179. https://doi.org/10.1016/j.aei.2012.02.002',
'Lewis, P., Perez, E., Piktus, A., Petroni, F., Karpukhin, V., Goyal, N., Küttler, H., Lewis, M., Yih, W., Rocktäschel, T., Riedel, S., & Kiela, D. (2020). Retrieval-augmented generation for knowledge-intensive NLP tasks. Advances in Neural Information Processing Systems, 33.',
'Nonaka, I., & Takeuchi, H. (1995). The knowledge-creating company: How Japanese companies create the dynamics of innovation. Oxford University Press.',
'Pan, S., Luo, L., Wang, Y., Chen, C., Wang, J., & Wu, X. (2024). Unifying large language models and knowledge graphs: A roadmap. IEEE Transactions on Knowledge and Data Engineering, 36(7), 3580–3599. https://doi.org/10.1109/TKDE.2024.3352100',
'Peffers, K., Tuunanen, T., Rothenberger, M. A., & Chatterjee, S. (2007). A design science research methodology for information systems research. Journal of Management Information Systems, 24(3), 45–77. https://doi.org/10.2753/MIS0742-1222240302']
for r in REFS:
    p = P(r, sz=8.5, al='l', ind=False, sa=2, links=False); p.paragraph_format.left_indent = Cm(0.6); p.paragraph_format.first_line_indent = Cm(-0.6)
P('※ 사례 앱은 Claude Code로 개발하였으며, 본 계획서의 초안 작성과 참고문헌 서지 확인에 생성형 AI를 활용하였다. 앱 이름을 누르면 배포된 앱으로 이동한다.', sz=8.5, al='l', ind=False, c='404040', links=False)

# 쪽 번호 (표지 제외 없이 하단 가운데)
ft = sec.footer.paragraphs[0]; ft.alignment = WD_ALIGN_PARAGRAPH.CENTER
for tag, txt in (('begin', None), (None, 'PAGE'), ('end', None)):
    r = ft.add_run(); r.font.size = Pt(8.5)
    if tag: e = OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'), tag); r._r.append(e)
    else: e = OxmlElement('w:instrText'); e.set(qn('xml:space'), 'preserve'); e.text = txt; r._r.append(e)
sec.different_first_page_header_footer = True
d.core_properties.author = '임상철'; d.core_properties.title = '연구 proposal'
d.save(OUT); print('saved', OUT)
