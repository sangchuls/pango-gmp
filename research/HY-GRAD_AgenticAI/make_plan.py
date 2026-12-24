import sys, docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
OUT = sys.argv[1]
d = docx.Document()
sec = d.sections[0]; sec.top_margin = sec.bottom_margin = Cm(2); sec.left_margin = sec.right_margin = Cm(2.2)
st = d.styles['Normal']; st.font.name = '맑은 고딕'; st.font.size = Pt(10)
st.element.rPr.rFonts.set(qn('w:eastAsia'), '맑은 고딕'); st.paragraph_format.space_after = Pt(3); st.paragraph_format.line_spacing = 1.25
for s in ('Heading 1', 'Heading 2', 'Title'):
    h = d.styles[s]; h.font.name = '맑은 고딕'; h.element.rPr.rFonts.set(qn('w:eastAsia'), '맑은 고딕'); h.font.color.rgb = RGBColor(0x1F, 0x2D, 0x4F)
d.styles['Heading 1'].font.size = Pt(13); d.styles['Heading 2'].font.size = Pt(11)

def shade(cell, hexcol):
    tcPr = cell._tc.get_or_add_tcPr(); sh = OxmlElement('w:shd')
    sh.set(qn('w:val'), 'clear'); sh.set(qn('w:color'), 'auto'); sh.set(qn('w:fill'), hexcol); tcPr.append(sh)
def table(rows, widths, head=True):
    t = d.add_table(rows=len(rows), cols=len(rows[0])); t.style = 'Table Grid'
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            c = t.cell(i, j); c.width = Cm(widths[j]); c.text = ''
            p = c.paragraphs[0]; run = p.add_run(v); run.font.size = Pt(9.5)
            if head and i == 0: run.bold = True; shade(c, 'DCE3EE')
            elif not head and j == 0: run.bold = True; shade(c, 'EEF2F7')
    d.add_paragraph()
    return t
def P(t, bold=False):
    p = d.add_paragraph(); r = p.add_run(t); r.bold = bold; return p
def B(t):
    p = d.add_paragraph(style='List Bullet'); p.add_run(t); return p

tt = d.add_paragraph(); tt.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = tt.add_run('2026학년도 동계 HY-GRAD Agentic AI Challenge\n참가신청서 및 개발계획서 (초안)'); r.bold = True; r.font.size = Pt(15)

d.add_heading('1. 참가 정보', 1)
table([['참가 형태', '개인'],
       ['성명 / 학번', '임상철 / 2026160492'],
       ['소속', '공학대학원 건축학전공 (석사과정)'],
       ['공모 분야', 'Track 2. AI for Research (연구 분야)'],
       ['에이전트명', 'DC Research Agent - 데이터센터 초기 설계 검토 연구 에이전트'],
       ['실행 링크 (현재 v2)', 'https://dc-research-agent-v2.twight2000.chatgpt.site/'],
       ['연계 계산 앱', 'power-redundancy-calculator.vercel.app / datahall-section-check.vercel.app / generator-calc.vercel.app'],
       ], [4, 12.6], head=False)

d.add_heading('2. 개발 배경 및 문제 정의', 1)
P('데이터센터 초기 계획설계에서는 수전용량, IT 부하, 냉각 방식, 이중화 수준에 따라 전기실, 발전기실, 냉동기·저수조, 데이터홀의 규모가 정해진다. 그런데 이 단계에서는 전기·설비 협력업체와 계약이 되지 않은 경우가 많아서 건축가가 유사 사례와 경험으로 기술 조건을 가정하고, 나중에 전문 검토 결과와 차이가 생기면 설계 변경과 재작업이 발생한다.')
P('저자는 실무에서 협력사와 협의하면서 얻은 검토 방법을 바탕으로 생성형 AI 코딩 도구를 활용해 전력 이중화, 데이터홀 단면, 발전기실 급·배기 검토 앱 3종을 개발해서 시범 적용하고 있다. 연구 과정(예비 연구)에서 다음 문제를 확인하였다.')
B('앱마다 계산은 정확하지만, 조건이 바뀌었을 때 다른 설비와 공간에 생기는 연쇄 영향은 설계자가 직접 판단해야 한다.')
B('LLM에게 직접 물으면 근거 없는 수치를 만들거나 빠진 조건이 있어도 그대로 답을 낸다.')
B('조건을 하나 바꿀 때마다 모든 검토를 처음부터 다시 해야 하고, 검토 근거와 이력이 남지 않는다.')

d.add_heading('3. 개발 목적', 1)
P('설계 조건 또는 연구 목표를 입력하면 에이전트가 영향받는 검토 작업을 찾아 실행계획을 세우고, 검증된 계산 모듈을 단계별로 실행한 뒤 결과를 스스로 점검해서 근거가 있는 종합 검토의견서를 만드는 연구용 에이전트를 개발한다. 이 에이전트는 저자의 석사 연구(온톨로지 기반 AI 에이전트를 활용한 데이터센터 초기 설계 검토 프레임워크 연구)의 설계과학연구 산출물이며, 기준안과 변경안 비교, 근거 추적, 실험 기록을 통해 연구 데이터를 만드는 도구로도 사용한다.')

d.add_heading('4. 에이전트 주요 기능', 1)
table([['구분', '기능', '현재 (v2)', '1월 개발'],
       ['목표 설정', '자연어 연구 목표에서 설계 조건 추출', '규칙 기반 추출', 'LLM이 조건·가정 초안 제안 → 규칙 엔진 검증'],
       ['실행계획', '입력 변경 → 영향받는 검토 작업 의존관계 그래프', '7개 작업 의존 그래프, RDF 내보내기', 'LLM이 계획 설명과 우선 확인 조건 제시'],
       ['다단계 실행', '전력 → 변압기 → 비상전원 → 발전기실 → 냉동기·저수조 → 데이터홀 → 공간 영향', '구현', '계산 앱 API 연계 확대'],
       ['결과 점검', '필수 입력 누락·제약 위반 시 자동 보류, 하위 작업 연쇄 보류', '오류 입력 보류 13/13', 'LLM 서술 속 수치와 엔진 값 대조, 불일치 시 차단'],
       ['재검토', '변경된 조건의 영향 작업만 재실행, 나머지 재사용', '재계산 작업 71.4% 감소', '변경 이력 비교 화면'],
       ['피드백·개선', '검토자 의견 → 재계획 → 이력 기록', '보류 후 복구만 가능', '의견 입력·반영 루프 추가'],
       ['산출물', '종합 검토의견서, 실행 로그(JSON), 비교표(CSV)', '구현', 'LLM 서술형 의견서 (수치는 엔진 값만 인용)'],
       ], [2.3, 5.3, 4.2, 4.8])

d.add_heading('5. AI에 위임할 업무와 사용자가 판단할 업무', 1)
table([['AI 에이전트에 위임', '설계자(사용자)가 검토·판단'],
       ['목표 해석, 조건 추출, 실행계획 초안 작성', '입력 가정 확인과 승인 (승인 전에는 실행하지 않음)'],
       ['의존관계에 따른 단계별 계산 실행, 보류·재사용 판단', '보류된 항목의 조건 보완, 미확정 조건 결정'],
       ['결과 점검(누락·제약 위반), 근거·산식 정리', '공간 배치 가능성, 법규, 소음, 안전성 등 전문가 확인 사항'],
       ['검토의견서 초안 작성', '최종 결론과 설계 반영 여부'],
       ], [8.3, 8.3])
P('수치 계산은 검증된 계산 모듈이 맡고, LLM은 해석과 설명만 맡는다. LLM 답변은 검증된 수치를 덮어쓰지 않으며, LLM 연결에 실패해도 규칙 기반 계산 결과는 그대로 유지된다.')

d.add_heading('6. 실행 워크플로', 1)
for s in ['① 목표 입력: 연구 목표 또는 설계 변경 내용을 자연어로 입력 (예: 수전용량 60MW → 80MW 증설 시 영향)',
          '② 조건 추출·계획 수립: 에이전트가 조건과 가정을 추출하고 영향받는 검토 작업과 실행 순서를 제시',
          '③ 사용자 승인: 설계자가 입력 가정을 확인하고 실행계획을 승인',
          '④ 다단계 실행: 의존관계 순서대로 계산 모듈 실행, 변경되지 않은 작업은 이전 결과 재사용',
          '⑤ 결과 점검: 누락·제약 위반 시 해당 작업과 하위 작업 보류, 필요한 입력을 요청',
          '⑥ 비교·검토의견서: 기준안 A와 변경안 B의 수치, 변경폭, 계산식, 근거, 영향받는 공간 정리',
          '⑦ 피드백·재검토: 검토자 의견 또는 조건 수정을 반영해 재계획하고 영향 작업만 재실행, 이력 저장']:
    P(s)

d.add_heading('7. 개발 환경 및 활용 도구', 1)
table([['구분', '내용'],
       ['화면·실행', 'HTML/JavaScript(ES 모듈) 웹 앱, 결정론적 계산 엔진, 실행 로그·CSV·RDF/Turtle 내보내기'],
       ['계산 근거', '저자 개발 검토 앱 3종의 산식과 기존 Python 계산 엔진 (회귀시험으로 일치 확인)'],
       ['AI 모델', 'LLM (Claude / Gemini / OpenAI 중 선택), 서버 측 연계'],
       ['배포', '웹 공개 링크 (설치 없이 브라우저 실행), LLM 연계 백엔드'],
       ['개발 도구', '생성형 AI 코딩 도구 활용 (바이브 코딩), GitHub 버전 관리'],
       ], [3.5, 13.1])

d.add_heading('8. 개발 일정 (2027. 1. 4 ~ 1. 31)', 1)
table([['기간', '개발 내용', '산출물'],
       ['1주 (1/4~1/10)', 'LLM 목표 해석·계획 수립 모듈, 데모 모드(서버 키, 일일 호출 제한), 백엔드 상시 가동 점검', '계획 수립 기능, 데모 링크'],
       ['2주 (1/11~1/17)', 'LLM 검토의견서 작성과 수치 대조 검증, 검토자 피드백 루프', '의견서 기능, 피드백 이력'],
       ['3주 (1/18~1/24)', '실사용 평가: 실무자 2~3명이 같은 과제를 기존 방식과 에이전트로 수행, 회귀시험 확장', '평가 결과, 사용자 의견'],
       ['4주 (1/25~1/31)', '사용 매뉴얼, 5분 시연 영상, 최종결과물(PDF 20쪽 이내) 작성 및 제출', '최종결과물, 영상 링크'],
       ], [3.2, 9.4, 4])

d.add_heading('9. 성과 측정 계획', 1)
table([['지표', '측정 방법', '현재 (v2)'],
       ['계산 정확도', '기존 계산 엔진 대비 결과 일치율', '14/14 일치'],
       ['오류 차단', '의도적으로 만든 오류 입력의 보류율', '13/13 (기존 엔진 1/13)'],
       ['재검토 효율', '조건 변경 시 재계산 작업 수 감소율', '71.4% 감소 (7개 중 5개 재사용)'],
       ['LLM 수치 신뢰성', '검토의견서에 인용된 수치와 엔진 값의 일치율', '1월 측정'],
       ['검토 소요 시간', '같은 과제의 기존 방식 대비 소요 시간', '1월 측정'],
       ['사용자 평가', '정합성, 근거 이해, 실무 유용성 (5점 척도)', '1월 측정'],
       ], [3.6, 8.8, 4.2])

d.add_heading('10. 기대 효과 및 활용 방안', 1)
B('연구: 석사 연구의 비교 평가(기존 방식, LLM+앱, 온톨로지 통합)를 위한 실험 도구로 사용하고, 실행 로그와 비교표를 연구 데이터로 축적한다.')
B('실무: 협력업체 검토 전에 건축가가 전력·냉각·비상 전원 영향을 근거와 함께 빠르게 확인해서 초기 설계의 정확도를 높이고 설계 변경 리스크를 줄인다.')
B('확산: "계산은 검증된 도구, 해석은 LLM, 판단은 사람"이라는 구조는 다른 전공의 연구용 계산 도구를 에이전트로 만드는 사례로 활용할 수 있다.')

d.add_heading('11. 보안 및 연구 윤리', 1)
B('실제 프로젝트명, 발주처, 협력사 비공개 수치는 사용하지 않고 가상 입력과 비식별 시나리오만 사용한다.')
B('사용자가 입력한 API 키는 저장하지 않으며, LLM에는 비식별 입력과 계산 결과만 전송한다.')
B('계산 결과는 개략 검토용이며 실제 설계나 법규 적합성을 보증하지 않는다는 점을 화면과 결과물에 명시한다.')
B('실사용 평가 참여자에게 목적과 자료 활용 범위를 설명하고 동의를 받는다. 개발 과정의 생성형 AI 활용 사실을 결과물에 표기한다.')
d.save(OUT)
print('saved', OUT)
