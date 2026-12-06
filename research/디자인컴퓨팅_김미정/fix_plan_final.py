# 최종 제출 전 계획서 정리: 편집 표시 색·굵기 제거, 빈 문단 삭제, 맞춤법·문장 정리 (내용 유지)
import docx, copy, sys, re
from docx.oxml.ns import qn
SRC, OUT = sys.argv[1], sys.argv[2]
d = docx.Document(SRC)
P = d.paragraphs
def has_fn(p): return bool(p._p.findall('.//' + qn('w:footnoteReference')))
def has_draw(p): return bool(p._p.findall('.//' + qn('w:drawing')))
ref_ppr = copy.deepcopy([p for p in P if p.text.startswith('건축설계의 단계 중 초기')][0]._p.pPr)
HEAD = ('1단계.', '2단계.', '3단계.', '4단계.')
SPECIAL = ('<그림', '<표', '자료:', 'RQ', 'H1.', 'H2.', 'H3.', '※') + HEAD
def kind(i, p):
    t = p.text.strip()
    if i <= 3: return 'title'
    if p.style.name.startswith('Heading') or t == '참고문헌': return 'heading'
    if has_draw(p): return 'figure'
    if not t: return 'empty'
    if t in ('.',): return 'dot'
    if t.startswith(SPECIAL): return 'special'
    if p.text.startswith(('김재성', '김혜정', '이명진', '이병수', '이용주', 'Bragan', 'Cai', 'Chen', 'de Jong', 'Dong', 'International', 'Nonaka', 'Peffers')) : return 'ref'
    return 'body'
def setp(p, text, bold_label=None):
    """첫 텍스트 run의 서식을 유지하고 문단 텍스트를 교체 (각주 없는 문단만)"""
    assert not has_fn(p), p.text[:30]
    rs = [r for r in p.runs]
    keep = rs[0]
    for r in rs[1:]: r._r.getparent().remove(r._r)
    if bold_label:
        keep.text = bold_label; keep.bold = True
        nr = copy.deepcopy(keep._r); keep._r.addnext(nr)
        from docx.text.run import Run
        r2 = Run(nr, p); r2.text = text[len(bold_label):]; r2.bold = None
    else:
        keep.text = text
# 1) 색·굵기 정리
for i, p in enumerate(P):
    k = kind(i, p)
    for r in p.runs:
        c = r.font.color
        if c is not None and c.type is not None and str(c.rgb) in ('EE0000', '0070C0'):
            el = r._r.rPr.find(qn('w:color'))
            if el is not None: r._r.rPr.remove(el)
            if k in ('body', 'special'): r.bold = None
# 2) 문장 정리 (전체 문단 치환)
# 원문 유지: 저자 문장을 그대로 두고 맞춤법·띄어쓰기·문장부호만 고친다 (평가 지표 관련 문장은 요청에 따라 수정)
FULL = {
 'AI 기술의 발전이': 'AI 기술의 발전이 기존의 건축설계 과정을 개선하고 건축가의 지식을 확장시킬 수 있다는 점에서 본 연구를 시작하였다. 저자는 실무를 진행하면서 초기 기획·계획설계 단계에서 전문 분야의 검토가 부족한 경우를 다수 경험하였다.',
 '계약이 이루어지지 않은 상태에서': '계약이 이루어지지 않은 상태에서 초기 검토를 신속하게 해서 사업주에게 회신해야 되는 상황에서 전문 업체와의 협업은 기대하기 어렵다. 이후 본설계를 진행하게 되면 전문 분야의 검토 결과에 따라 전기실, 발전기실, 데이터홀의 규모 및 층고가 변경되는 문제가 발생할 수 있다.',
 '이를 개선하기 위해 전문 협력업체': '이를 개선하기 위해 전문 협력업체와의 협의 과정에서 습득한 도메인 지식과 검토 방법을 기반으로 한 로직으로 AI 바이브 코딩 기술을 활용하여 앱(Micro-App)을 개발하였다.',
 '본문에서 다루는 초기 기획설계시': '본문에서 다루는 초기 기획설계 시 공간·규모 검토를 위해 필요한 전문 분야 아이템 앱의 사례는 전력 이중화 검토, 데이터홀 단면 검토, 발전기실 급·배기 검토 등 3가지이며, 현재 실무에 시범 적용 중이다(<그림 1>).',
 '초기 기획설계에 전문분야 지식을': '초기 기획설계에 전문 분야 지식을 반영한 앱을 개발하여 적용해서 설계의 정합성을 높여야 하고, 이를 위해 본 연구에서는 앱의 지식과 결과의 검증, 앱 간의 지식 연계 및 종합적인 결과 도출이 필요하다. 이에 개발된 3가지 앱을 대상으로 Nonaka와 Takeuchi(1995)의 지식 변환 이론(SECI)을 기반으로 예비 분석을 진행하였다.',
 '공동확 단계는': '공동화 단계는 전문 업체 협의 및 실무 경험을 통해 지식을 습득하는 과정이다. 표출화 단계는 습득한 전문 지식이 앱의 입력 변수, 산식, 근거 및 결과 값으로 명확하게 공개하는 단계이다. 연결화 단계는 앱들의 결과와 도출된 지식 결과의 관계를 분석하는 과정이다. 내면화 단계는 앱의 배포 및 활용을 통한 지식 습득과 테스트하고 피드백을 받는 과정이다.',
 '설계 요건을 입력하면': '설계 요건을 입력하면 기본적으로 학습된 지식을 기반으로 검토하고, 분야별 앱을 호출하여 직접 사용하여 수치 근거를 도출할 수 있도록 에이전트를 구성한다.',
 '분야별 검토 항목 간의 영향 관계는': '분야별 검토 항목 간의 영향 관계는 온톨로지를 통해 확인한다.',
 'LLM은 분야별 검토 결과를': 'LLM은 분야별 검토 결과를 취합하고 종합적인 검토 의견을 도출하는 역할을 하게 된다.',
 '검토 의견서의 구성은': '검토 의견서의 구성은 검토 요건, 산정 결과, 근거에 대한 앱의 입력 링크, 건축 공간에 미치는 영향 등 추가 검토 사항 도출을 목표로 한다.',
 '검토 의견섬의 결과는': '검토 의견서의 결과는 확인된 사실과 추론을 기반으로 추측한 미확정 사항을 구분한다.',
 '데이터센터의 초기 검토를 가정하여': '데이터센터의 초기 검토를 가정하여 수전용량, IT 용량을 입력하고, 냉각 방식 적용을 검토 조건으로 설정하고, 조건 A(기존 검토 방식: 스케치, 유사 사례 참조), 조건 B(LLM과 개별 검토 앱의 연계, 온톨로지 미적용으로 종합결론은 설계자가 직접 도출), 조건 C(LLM·검토 앱·온톨로지를 통합하여 종합결론까지 AI로 도출)의 3가지 검토 조건을 비교한다.',
 '조건 B와 C의 경우': '조건 B와 C의 경우 동일한 계산 앱과 참고 자료 접근 조건을 적용하여 온톨로지의 적용에 따른 설계자의 종합결론을 비교해 본다.',
 '평가는 건축설계 실무자': '평가는 건축설계 실무자, 분야별 전문가로 구성하며, 동일한 참가자가 3가지 검토 조건별 프로세스를 보고 의견을 제시하는 것으로 한다.',
 '평가 지표는': '평가 지표는 요건 입력, 과정과 결과의 정합성, 근거와 검토 산식의 적합성, 검토 소요 시간, 변경에 따른 대응속도로 한다.',
 '평가 결과는 반복 사용': '평가 결과는 반복 사용과 검토 의견 취합 그리고 수정 반영 등으로 분석하며, 하나의 비교 그래프로 표현한다.',
 '본 연구의 산출물은': '본 연구의 산출물은 분야별 전문 지식을 반영한 마이크로앱, 그리고 이를 활용하여 지식의 온톨로지를 구축한 종합검토의견 작성 앱이다.',
 '실무자, 분야별 전문가 검증을': '실무자, 분야별 전문가 검증을 통해 앱의 지식을 보완, 보정하고, 이를 반영하여 개별 앱의 완성도를 높이고자 한다.',
 '평가에서는 검토 조건': '연구 방법은 온톨로지의 적용 여부에 따른 요건 입력, 과정과 결과의 정합성, 근거·산식의 적합성, 검토 소요 시간 및 변경 대응속도의 차이를 확인한다.',
 '학문적 측면에서 본 연구는': '학문적 측면에서 본 연구는 건축설계 실무자가 전문 분야의 지식을 기반으로 개발한 검토 앱을 사용해서 지식의 확장을 할 수 있다는 점과, 이를 통합하여 정량적인 근거를 제시할 수 있는 프레임워크를 제안한다는 점에 의의가 있다.',
 '이를 통해 초기 기획설계의 정확도를': '이를 통해 초기 기획설계의 정확도를 높이고, 전문 분야의 검토 결과에 따라 발생할 수 있는 설계 변경 및 재작업, 시간·비용 리스크를 감소시키는 데 기여할 수 있을 것으로 판단된다.',
 '또한 개인의 실무 경험을': '또한 개인의 실무 경험을 통해 습득한 전문 분야의 지식을 앱과 지식 문서로 구조화하여 조직 내에서 공유하고, 지속적으로 발전시킬 수 있는 설계 지식 관리 체계로 활용할 수 있다. 각 사마다 수행 프로젝트 및 지식 공유를 기반으로 한 종합 지성은 데이터베이스가 풍부한 회사에게 큰 시너지 효과를 가져다줄 것으로 예상된다.',
}
DROP_PREFIX = ('전문 업체와의 협업은 기대하기',)
SUBS = [('판단된다.이에', '판단된다. 이에'), ('필요할것으로', '필요할 것으로'), ('규모(평면적, 단면 층고)과전기,설비', '규모(평면적, 단면 층고)와 전기·설비'),
        ('중을심으로-', '중심으로 —'), ('도출을 중심으로-', '도출을 중심으로 —'), ('RQ3는', 'RQ3은')]
drop = []
for i, p in enumerate(P):
    t = p.text.strip(); k = kind(i, p)
    if k in ('empty', 'dot') and not has_fn(p): drop.append(p); continue
    if t.startswith(DROP_PREFIX): drop.append(p); continue
    for pre, new in FULL.items():
        if t.startswith(pre): setp(p, new); break
    else:
        nt = p.text
        for a, b in SUBS: nt = nt.replace(a, b)
        if nt != p.text and not has_fn(p): setp(p, nt)
    # 앞 공백 제거
    if p.runs and p.runs[0].text.startswith(' ') and k in ('body', 'special'):
        p.runs[0].text = p.runs[0].text.lstrip()
    # 본문 문단 서식 통일 (들여쓰기·정렬·간격)
    if k == 'body':
        if p._p.pPr is not None: p._p.remove(p._p.pPr)
        p._p.insert(0, copy.deepcopy(ref_ppr))
    if k == 'special' and t.startswith(('H1.', 'H2.', 'H3.')):
        lab = t[:3]; setp(p, p.text.strip(), bold_label=lab + ' ')
for p in drop: p._p.getparent().remove(p._p)
# 단계 소제목 굵게
for p in d.paragraphs:
    if p.text.strip().startswith(HEAD):
        for r in p.runs: r.bold = True
# 그림 크기 조정 (5쪽 분량)
from docx.shared import Cm
for shp, w in zip(d.inline_shapes, [14.0, 13.0, 14.5, 13.5]):
    r = w / shp.width.cm; shp.height = int(shp.height * r); shp.width = Cm(w)
# 3) 표 1 내용·자료 줄
for tb in d.tables:
    for row in tb.rows:
        for c in row.cells:
            for p in c.paragraphs:
                rep = {'장비 댓수': '장비 대수'}
                for a, b in rep.items():
                    if a in p.text: setp(p, p.text.replace(a, b))
CELL = {'전기,설비 공학산식': '전기·설비 공학 산식 및 공식, 계수 등을 도입한 계산값 도출 및 공유'}
for tb in d.tables:
    for row in tb.rows:
        for c in row.cells:
            t = ' '.join(x.text.strip() for x in c.paragraphs).strip()
            for pre, new in CELL.items():
                if t.startswith(pre):
                    ps = c.paragraphs
                    for x in ps[1:]: x._p.getparent().remove(x._p)
                    setp(ps[0], new)
for p in d.paragraphs:
    if p.text.startswith('자료: Nonaka & Takeuchi(1995)의 SECI') and not p.text.rstrip().endswith('기준'):
        setp(p, re.sub(r'2026\.11 버전 기\s*$', '2026.11 버전 기준', p.text.rstrip()))
d.save(OUT)
print('dropped', len(drop))
