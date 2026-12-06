import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
FIG='/home/user/pango-gmp/research/figures/'
d=docx.Document()
s=d.sections[0]; s.page_width=Cm(21); s.page_height=Cm(29.7); s.left_margin=s.right_margin=Cm(2.2); s.top_margin=Cm(2.2); s.bottom_margin=Cm(2.0)
def fonts(rpr,a,e):
    rf=rpr.find(qn('w:rFonts'))
    if rf is None: rf=OxmlElement('w:rFonts'); rpr.insert(0,rf)
    for k,v in (('ascii',a),('hAnsi',a),('eastAsia',e),('cs',a)): rf.set(qn('w:'+k),v)
n=d.styles['Normal']; n.font.size=Pt(10); fonts(n.element.get_or_add_rPr(),'Times New Roman','바탕'); n.paragraph_format.line_spacing=1.27; n.paragraph_format.space_after=Pt(2)
for nm,sz in (('Heading 1',12.5),('Heading 2',11)):
    st=d.styles[nm]; st.font.size=Pt(sz); st.font.bold=True; st.font.color.rgb=RGBColor(0,0,0); fonts(st.element.get_or_add_rPr(),'맑은 고딕','맑은 고딕')
    st.paragraph_format.space_before=Pt(9); st.paragraph_format.space_after=Pt(3); st.paragraph_format.keep_with_next=True; st.paragraph_format.line_spacing=1.2
fp=s.footer.paragraphs[0]; fp.alignment=WD_ALIGN_PARAGRAPH.CENTER
def fld(p,code):
    for kind in ('begin','instr','separate','t','end'):
        r=p.add_run(); r.font.size=Pt(9)
        if kind=='instr': it=OxmlElement('w:instrText'); it.set(qn('xml:space'),'preserve'); it.text=code; r._r.append(it)
        elif kind=='t': r.text='1'
        else: fc=OxmlElement('w:fldChar'); fc.set(qn('w:fldCharType'),kind); r._r.append(fc)
fp.add_run('- ').font.size=Pt(9); fld(fp,' PAGE '); fp.add_run(' -').font.size=Pt(9)
FNS=[]
import re as _re
def _fnref(p,text):
    FNS.append(text); r=p.add_run(); rpr=r._r.get_or_add_rPr(); va=OxmlElement('w:vertAlign'); va.set(qn('w:val'),'superscript'); rpr.append(va)
    fr=OxmlElement('w:footnoteReference'); fr.set(qn('w:id'),str(len(FNS))); r._r.append(fr)
def P(t,size=None,bold=False,align=None,sa=2,sb=0,first=0.5,color=None):
    if '[[' in t:
        p=P('',size,bold,align,sa,sb,first,color); p.runs[0]._r.getparent().remove(p.runs[0]._r)
        for k,part in enumerate(_re.split(r'\[\[(.*?)\]\]',t)):
            if k%2: _fnref(p,part)
            elif part:
                r=p.add_run(part); r.font.bold=bold
                if size: r.font.size=Pt(size)
                if color: r.font.color.rgb=RGBColor.from_string(color)
        return p
    return _P(t,size,bold,align,sa,sb,first,color)
def _P(t,size=None,bold=False,align=None,sa=2,sb=0,first=0.5,color=None):
    p=d.add_paragraph(); p.paragraph_format.space_after=Pt(sa); p.paragraph_format.space_before=Pt(sb)
    if align is not None: p.alignment=align
    else: p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
    if first: p.paragraph_format.first_line_indent=Cm(first)
    r=p.add_run(t); r.font.bold=bold
    if size: r.font.size=Pt(size)
    if color: r.font.color.rgb=RGBColor.from_string(color)
    return p
def H(t,note=None):
    h=d.add_heading(t,level=1)
    if note:
        r=h.add_run('   '+note); r.font.size=Pt(8.5); r.font.bold=False; r.font.color.rgb=RGBColor(0x80,0x80,0x80)
    return h
def cap(t,above=True):
    p=P(t,9,False,WD_ALIGN_PARAGRAPH.CENTER,sa=2 if above else 4,sb=4 if above else 1,first=0); p.paragraph_format.keep_with_next=True
def SRC(t): P(t,8,align=WD_ALIGN_PARAGRAPH.CENTER,sa=4,first=0)
def blank():
    p=P('',first=0,sa=0); pf=p.paragraph_format; pf.line_spacing=Pt(6)
    rpr=p._p.get_or_add_pPr().get_or_add_rPr() if hasattr(p._p.get_or_add_pPr(),'get_or_add_rPr') else None
    return p
def TABLE(rows,widths):
    t=d.add_table(rows=len(rows),cols=len(rows[0])); t.alignment=WD_TABLE_ALIGNMENT.CENTER
    bd=OxmlElement('w:tblBorders')
    for side,val,sz in (('top','single','12'),('left','nil','0'),('bottom','single','12'),('right','nil','0'),('insideH','single','4'),('insideV','single','4')):
        e=OxmlElement('w:'+side); e.set(qn('w:val'),val); e.set(qn('w:sz'),sz); e.set(qn('w:space'),'0'); e.set(qn('w:color'),'000000'); bd.append(e)
    t._tbl.tblPr.append(bd)
    for ri,row in enumerate(rows):
        for ci,v in enumerate(row):
            c=t.rows[ri].cells[ci]; c.width=Cm(widths[ci]); tcPr=c._tc.get_or_add_tcPr()
            va=OxmlElement('w:vAlign'); va.set(qn('w:val'),'center'); tcPr.append(va)
            if ri==0:
                sh=OxmlElement('w:shd'); sh.set(qn('w:val'),'clear'); sh.set(qn('w:fill'),'D9D9D9'); tcPr.append(sh)
            p=c.paragraphs[0]; p.paragraph_format.line_spacing=1.1; p.paragraph_format.space_after=Pt(1)
            if ri==0: p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            r=p.add_run(v); r.font.size=Pt(8.5); r.font.bold=(ri==0)
            trPr=t.rows[ri]._tr.get_or_add_trPr(); trPr.append(OxmlElement('w:cantSplit'))

# ===== 제목부
P('디자인 컴퓨팅 연구계획서',9.5,False,WD_ALIGN_PARAGRAPH.CENTER,sa=2,first=0,color='666666')
P('연구계획서 제목',8.5,False,WD_ALIGN_PARAGRAPH.CENTER,sa=0,first=0,color='808080')
P('온톨로지 기반 AI 에이전트를 활용한 데이터센터 초기 설계 검토 프레임워크 연구',15,True,WD_ALIGN_PARAGRAPH.CENTER,sa=2,first=0)
P('— 실무자가 개발한 검토 Micro-App의 통합과 종합 검토의견서 도출을 중심으로 —',10.5,False,WD_ALIGN_PARAGRAPH.CENTER,sa=2,first=0)
P('A Framework for Early-Stage Data Center Design Review Using an Ontology-Based AI Agent: Integrating Practitioner-Developed Review Micro-Apps to Derive Comprehensive Review Reports',9.5,False,WD_ALIGN_PARAGRAPH.CENTER,sa=2,first=0,color='404040')
P('한양대학교 공학대학원 건축학전공  임상철 (2026160492)  |  담당교수 김미정',9.5,False,WD_ALIGN_PARAGRAPH.CENTER,sa=6,first=0)

H('1. 연구 동기','관련 이슈에 관심을 가진 동기')
P('AI 기술의 발전으로 기존 건축 설계 시스템의 불합리한 부분을 보완하고 발전시킬 수 있다고 생각한 것이 본 연구의 동기이다. 필자는 건축설계 실무에서 데이터센터 프로젝트를 수행하며, 기획·계획설계 단계에서 전기·설비 분야의 검토가 늦어 건축 규모를 가정으로 결정해야 하는 경우를 반복해서 겪었다. 이 단계는 협력업체와의 계약 전인 경우가 많아 유사 사례를 유추하거나 비공식적인 도움을 받아 규모를 잡았고, 이후 정식 검토 결과가 달라지면 전기실, 발전기실, 데이터홀의 규모와 층고가 바뀌어 설계가 변경되었다. 이 문제를 극복하고자 분야별 전문가(협력업체)와 협의하며 축적한 도메인 지식(검토 방법)과 AI 바이브 코딩 기술로 앱을 만들어 실무에 시범 적용하였다(전력 이중화, 데이터홀 단면, 발전기실 급·배기 검토 앱 3종, <그림 1>). 앱을 사용하면서 계산 자체는 빨라졌지만, 수전용량이나 냉각 방식이 바뀔 때 앱들 사이의 영향 관계를 해석하고 어떤 순서로 검토할지는 여전히 설계자의 경험에 남아 있다는 점이 새로운 문제로 드러났다. 따라서 본 연구는 앱을 만들어 온 과정을 지식 이론으로 학술적으로 보완·점검하고, 앱의 지속적인 발전과 진화를 거쳐 온톨로지와 AI 에이전트 기반의 통합 지능을 구현하는 것을 목표로 하며, 그 효과를 비교 평가로 검증한다.')

blank()
p=P('',first=0,align=WD_ALIGN_PARAGRAPH.CENTER,sa=0,sb=2); p.paragraph_format.keep_with_next=True; p.paragraph_format.line_spacing=1.0
p.add_run().add_picture(FIG+'fig_plan_apps.png',width=Cm(14.0))
cap('<그림 1> 개발한 검토 앱 3종의 실행 화면: (a) 전력 이중화[[사례 A 전력 이중화 검토 앱: https://power-redundancy-calculator.vercel.app]], (b) 데이터홀 단면[[사례 B 데이터홀 단면 검토 앱: https://datahall-section-check.vercel.app]], (c) 발전기실 급·배기[[사례 C 발전기실 급·배기 계산 앱: https://generator-calc.vercel.app (접속 주소는 모두 2026년 12월 기준)]]',False)
SRC('자료: 저자 개발 앱 실행 화면, 2026.11 (시범 적용 단계)')
blank()

H('2. 연구 문제',"What's the research problem to be addressed? (해결하고 싶은 문제)")
P('본 연구가 해결하고자 하는 문제는 초기 기획설계에서 분야 간 검토가 맞물리지 않는 부정합과, 그로 인해 이후에 생기는 설계 변경의 위험이다. 개별 앱으로 검토는 빨라졌지만 앱 사이가 연결되지 않아 이 부정합이 남아 있으므로, 필자는 바이브 코딩으로 만든 앱을 검증·통합하여 초기 설계의 정합성을 높이고 그 이론적 근거를 명확히 하고자 한다. 이를 위해 본 연구에 앞서 앱 3종을 Nonaka와 Takeuchi(1995)의 지식 변환 4단계(SECI)를 분석틀로 하여 점검하였다. 공동화(암묵지에서 암묵지로)는 앱의 출발점이 된 협력업체 협의와 실무 경험으로 기술만 하고, 표출화(암묵지에서 형식지로)는 노하우가 앱의 변수, 산식, 근거와 출력으로 옮겨졌는지, 연결화(형식지에서 형식지로)는 앱의 지식이 설명 문서, 기준 사례, 별도의 지식 원본과 맞물려 검증·관리되는지, 내면화(형식지에서 암묵지로)는 사용자가 앱을 쓰며 익히고 의견이 되돌아오는지를 본다. 각 단계의 세부 요소가 앱의 화면과 소스코드에서 분명하게 확인되는지(충족), 일부만 확인되는지(부분 충족), 확인되지 않는지(미흡)를 근거와 함께 기록하였다. 이는 연구자 한 사람의 예비 점검이므로 수치로 집계하지 않고 단계별 발견 사항으로 정리하였으며, 본 연구에서 실무 전문가의 검증을 받는다(5장). 2026년 11월 버전을 점검한 결과 각 앱 안의 요소에는 미흡 항목이 없었으나, 근거·가정 표시, 기준 사례 시험, 지식 원본 관리, 의견 수집·처리가 부분 충족이었다(<표 1>). 그러나 앱과 앱 사이를 보면 연결화가 각 앱 안에서만 이루어지고 앱 사이의 지식은 결합되지 않았다.')
blank()
cap('<표 1> SECI 4단계에 따른 앱 3종의 예비 점검 결과(연구자)')
TABLE([['SECI 단계','지식 변환','세부 요소','예비 점검 결과'],
 ['공동화','암묵지 → 암묵지','협력업체 협의, 실무 경험(기술 항목)','앱 3종 모두 협의와 실무 경험에서 출발(판정 제외)'],
 ['표출화','암묵지 → 형식지','전문 검토 영역, 적정 변수·단위 입력, 산식·규칙 근거, 근거·가정 표시, 출력·공간 표현','근거·가정 표시는 A·B 부분 충족, 나머지는 모두 충족'],
 ['연결화','형식지 → 형식지','문서-코드 일치, 기준 사례 시험, 자체 점검, 지식 원본 관리','문서-코드 일치는 모두 충족, 기준 사례 시험은 A·B 부분 충족(C 해당 없음), 자체 점검은 A·B 충족(C 해당 없음), 지식 원본 관리는 A·B 부분 충족, 앱 사이의 결합은 없음'],
 ['내면화','형식지 → 암묵지','배포·접근, 의견 수집·처리','배포·접근은 모두 충족, 의견 수집·처리는 모두 부분 충족']],[2.0,2.6,5.4,6.6])
SRC('자료: Nonaka & Takeuchi(1995)의 SECI 모형을 참고하여 재구성; 2026.11 버전 기준, 연구자 예비 점검(전문가 검증 전)')
blank()
P('이 결과를 지식 유형으로 진단하면 다음과 같다. 설계 지식은 유형에 따라 선언적(입력값·기준), 절차적(산식·계산 순서), 상황적(조건과 연결 관계), 전략적(검토 순서와 판단) 지식으로 구분된다(de Jong & Ferguson-Hessler, 1996; 이병수, 2016). 앱 3종은 선언적·절차적 지식을 명시화하였지만, 상황적·전략적 지식은 앱 사이에서 연결되지 않아 설계자가 직접 해석해야 한다. 이것이 개별 앱의 질적 한계이며, 본 연구는 이를 온톨로지와 AI 에이전트로 통합·확장하는 방향을 제안한다.')
P('본 연구는 이 문제를 다음 세 가지 연구 질문으로 다룬다.')
for q in ('RQ1. 개별 검토 앱의 지식을 온톨로지로 통합하면 설비·공간 사이의 상황적 지식(영향 관계)을 어떻게 표현할 수 있는가?','RQ2. LLM 기반 AI 에이전트가 앱과 온톨로지를 호출하여 근거와 산식이 담긴 종합 검토의견을 도출할 수 있는가?','RQ3. 이 방식은 수작업 검토나 앱만 쓰는 방식에 비해 검토 항목 식별, 영향 경로 추적, 근거 설명에서 어떤 차이를 보이는가?'):
    P(q,first=0).paragraph_format.left_indent=Cm(0.5)

H('3. 연구의 필요성','Why does it need addressing (significance)? (왜 해결이 필요한지)')
P('초기 계획설계 단계의 결정은 건물의 성능과 생애주기 비용에 미치는 영향이 가장 크다(Bragança et al., 2014). 기획설계가 부정확하면 사업의 진행 여부를 잘못 판단할 수 있고, 진행하더라도 초기 기획과의 간극 때문에 예상하지 못한 설계 변경과 사업비 증가가 생긴다. 특히 데이터센터처럼 설비·전기 공간의 비중이 큰 특수 시설은 메인 층의 서버 공간과 기계·전기실 면적이 일반적으로 1:1로 요구되어(김재성·이원재, 2018), 초기 가정이 달라지면 건축 규모와 계획이 함께 바뀐다. 전 세계 데이터센터 전력 수요가 2030년까지 두 배 이상 늘어날 전망이어서(International Energy Agency, 2025) 이러한 초기 검토의 정확성과 신속성에 대한 요구도 커지고 있다. 현재는 경험과 유사 사례, 비공식 협조에 기대고 있어 검토의 일관성과 근거를 확인하기 어렵다. 본 연구의 앱 3종은 이 가운데 층고를 정하는 데이터홀(볼륨)과 서포팅 인프라를 검토한다(<그림 2>).')
blank()
p=P('',first=0,align=WD_ALIGN_PARAGRAPH.CENTER,sa=0,sb=2); p.paragraph_format.keep_with_next=True; p.paragraph_format.line_spacing=1.0
p.add_run().add_picture(FIG+'fig_2_1_space.png',width=Cm(12.0))
cap('<그림 2> 데이터센터의 공간구성과 앱 3종의 검토 위치',False)
SRC('자료: 이명진(2021)의 그림 1을 참고하여 재구성, 면적 비율은 김재성·이원재(2018)')
blank()

H('4. 연구 동향','How are the current existing research? (연구동향 파악)')
P('관련 선행연구는 설계 자동화 연구를 중심으로 크게 네 방향으로 이루어져 왔다. 첫째, 설계 지식을 BIM 등의 도구로 구조화하는 연구로, 이병수 외(2016)는 매스 규모산정 지식을 지식기반 BIM 시스템으로 재현하였고 이용주(2020)는 전문가 시스템을 친환경 설계지원에 적용하였다. 둘째, AI를 활용한 설계 대안 생성(김혜정 외, 2019)이 있다. 셋째, 대규모 언어 모델을 활용한 연구로, Chen et al.(2024)은 LLM, 딥러닝, 온톨로지를 결합해 BIM 모델의 법규·규정 적합성 검토를 자동화하였고 Dong et al.(2025)은 LLM 다중 에이전트로 BIM 코디네이터의 역할을 대신하는 설계 조정 시스템을 제안하였다. 넷째, 데이터센터 분야에서는 국내 사례의 실 프로그램과 공간구성(김재성·이원재, 2018; 이명진, 2021)과 냉각 전략(Cai & Gou, 2026)이 정리되었다. 다만 설비 용량의 산정을 공간 영향의 검토로 잇고, 실무자가 개발한 계산 도구를 온톨로지와 에이전트로 통합하는 연구는 확인되지 않았다. 선행연구와 본 연구의 비교는 <표 2>와 같다.')
blank()
cap('<표 2> 선행연구 비교')
TABLE([['저자(연도)','주요 내용','본 연구의 차용점','본 연구와의 차이'],
 ['이병수 외(2016)','매스 규모산정 지식의 BIM 구조화','설계 지식을 도구로 구조화','건축 내부 지식 중심, 설비 연계는 다루지 않음'],
 ['김혜정 외(2019)','AI 기반 디자인 대안 생성','대안 생성의 자동화','형태 대안 중심, 설비·공간 영향 검토는 대상 아님'],
 ['이용주(2020)','전문가 시스템 기반 친환경 설계지원','전문 분야 지식의 시스템화','친환경 분야 중심'],
 ['Chen et al.(2024)','LLM·딥러닝·온톨로지 결합 규정 검토','온톨로지와 LLM의 결합 구조','규정 문서 해석 중심, 계산 도구 연동은 다루지 않음'],
 ['Dong et al.(2025)','LLM 다중 에이전트의 BIM 설계 조정','에이전트의 도구 호출 구조','BIM 조작 중심, 설비 용량 산정은 대상 아님'],
 ['김재성·이원재(2018), 이명진(2021)','데이터센터의 실 프로그램·공간구성','스페이스 프로그램의 구성 요소','용량 산정과 조건 변경 검토 방법은 제시하지 않음'],
 ['Cai & Gou(2026)','데이터센터 냉각 전략 종합','냉각과 건축 요소(층고, 랙 배치)의 관계','냉각 효율 중심, 전력·공간 계획과의 연결은 다루지 않음']],[3.2,4.4,4.0,5.0])
blank()

H('5. 연구 방법','How was the problem be addressed? (연구방법)')
P('연구는 분야별 전문가 협의로 얻은 도메인 지식을 바탕으로 바이브 코딩 앱을 만들어 정량적 검토 결과를 산출하고, 이를 지식 이론으로 검증하여 통합하는 과정이다. 설계과학연구(Peffers et al., 2007)의 절차를 전체 수행 절차로 삼아 산출물을 설계·개발하고 평가하며, 다음 네 단계로 진행한다(<그림 3>).')
for t in ('1단계 앱 통합과 지식 원본 정리: 개발된 앱 3종의 입력값, 산식, 기준값, 출처를 Markdown 지식 문서로 정리해 지식 원본을 단일화하고, 앱의 계산 함수를 호출 가능한 형태(API)로 정리한다. 이때 중복 산식을 없애고 기준값의 근거 수준(확인·가정)을 기록한다.',
 '2단계 경량 온톨로지 구축: 설계 가정, 전문 시스템, 계산 결과, 공간, 제약, 근거, 설계 결정을 핵심 개념으로 정의한다. 지식 문서에서 LLM이 클래스·속성·관계의 후보를 생성하고 연구자와 전문가가 수정·승인하며(OWL/RDF), 역량 질문에 대한 SPARQL 응답과 SHACL 검사로 검증한다.',
 '3단계 AI 에이전트 구성: 입력 조건의 누락을 확인하고 앱을 도구로 호출하며, 수치 계산은 앱이, 관계 조회는 온톨로지가 맡고 LLM은 결과를 확인된 사실, 가정에 의존한 추정, 미확정 사항으로 구분해 설명한다. 최종 산출물은 입력 가정, 산정 결과와 근거, 영향받는 공간, 추가 확인 사항을 담은 검토의견서이다.',
 '4단계 비교 평가: 실제 데이터센터 시나리오(수전용량 증설, 냉각 방식 변경)에서 세 조건을 비교한다. A는 수작업과 자료 검색, B는 LLM과 앱 연동(온톨로지 없음), C는 LLM·앱·온톨로지 결합이며, B와 C는 계산 엔진(앱)과 참고 자료 접근 조건을 같게 하여 온톨로지의 추가 효과를 분리한다. 참가자는 건축 실무자 15명 이상이 세 조건을 모두 수행하는 반복측정 설계(조건 순서 상쇄)로 계획하고, 검토 항목 식별률, 영향 경로 정확도, 근거 제시의 적합성, 소요 시간을 측정한다. 식별률과 정확도는 시나리오별 정답 항목·경로 중 맞힌 비율로 정의하고, 근거 제시의 적합성은 사전에 정한 평가 기준표에 따라 두 명 이상의 평가자가 판정하며 평가자 간 일치도를 함께 보고한다. 조건 간 차이는 반복측정 분산분석(자료 분포에 따라 혼합효과모형 또는 비모수 검정)으로 검증하고 효과크기와 신뢰구간을 함께 보고한다. 연구 가설은 B와 C가 A보다 항목 식별률과 효율이 높고(H1), C가 B보다 영향 관계 추적성과 근거 설명가능성이 높으며(H2), C가 A보다 주요 공간 제약의 탐지 정확도가 높다(H3)는 것이다.'):
    p=P(t,first=0); p.paragraph_format.left_indent=Cm(0.4)
P('RQ1은 1·2단계, RQ2는 3단계, RQ3은 4단계에서 다룬다(<그림 3>). 지식 이론에 따른 검증은 SECI 점검표로 수행한다. 예비 점검에서 부분 충족으로 판정된 항목은 1~3단계의 설계 요구사항으로 반영하고, 개발 전후의 버전마다 분야별 실무 전문가 2~3인이 같은 점검표로 각자 판정하며 판정마다 근거를 서술한다. 엇갈린 판정은 협의로 합의하고 그 과정을 기록하며, 결과는 점수로 합산하지 않고 SECI 단계별 발견 사항으로 논문에 서술한다. 개발 후의 검증은 연결화의 공백이 온톨로지로 메워졌는지를 확인하므로 RQ1의 평가를 겸하며, 공통으로 지적된 공백은 다음 개선 주기의 요구사항이 된다. 앱은 사용자 의견을 반영해 지속적으로 개선되므로 점검과 평가는 시점별로 버전을 고정하여 수행하며, 검증을 거친 앱과 에이전트는 실제 프로젝트의 초기 검토에 시범 적용할 계획이다.')
blank()
p=P('',first=0,align=WD_ALIGN_PARAGRAPH.CENTER,sa=0,sb=2); p.paragraph_format.keep_with_next=True; p.paragraph_format.line_spacing=1.0
p.add_run().add_picture(FIG+'fig_dsrm_process.png',width=Cm(15.0))
cap('<그림 3> 연구 과정(DSRM 6단계)',False)
SRC('자료: Peffers et al.(2007)의 DSRM 6단계를 참고하여 재구성')
blank()
P('온톨로지의 관계는 설계 지식의 표현이지 물리적 인과관계의 실증이 아니므로, 에이전트가 관계망만으로 수치적 결론을 만들지 않도록 하고 근거 없이 단정한 답변은 오답으로 분류한다. 예비 단계로 필자는 자체 개발한 계산 앱을 에이전트의 도구로 연결하고(본 연구의 사례 3종 포함) 수전용량 검토 사례의 관계를 JSON 형식의 지식 파일로 정리한 임시 시제품[[DC 통합검토 온톨로지 시제품(설계검토 에이전트): https://dc-infra-ontolog.vercel.app (평가 범위 제외)]]을 만들어 도구 호출이 동작하는 수준까지 확인하였다(<그림 4>). 다만 OWL/RDF와 SHACL 기반의 구현은 본 연구에서 수행할 계획이며, 시제품은 평가 범위에 포함하지 않고 검토의견서의 품질도 아직 검증하지 않았다.')

blank()
p=P('',first=0,align=WD_ALIGN_PARAGRAPH.CENTER,sa=0,sb=2); p.paragraph_format.keep_with_next=True; p.paragraph_format.line_spacing=1.0
p.add_run().add_picture(FIG+'fig_plan_proto.png',width=Cm(14.0))
cap('<그림 4> 임시 시제품의 온톨로지 기록 예(왼쪽)와 실행 화면(오른쪽)',False)
SRC('자료: 저자 개발 시제품의 운영 안내서(수치는 예시)와 실행 화면(가상 조건 질의), 2026.12')
blank()

H('6. 기대 결과','What are the expected outcomes of the research? (기대하는 결과)')
P('연구의 산출물은 앱 3종의 통합 지식 문서(지식 사전), 설비·공간 관계를 담은 경량 온톨로지 스키마, 앱을 호출하는 AI 에이전트 프로토타입, 그리고 근거와 산식, 가정, 미확정 사항이 구분된 추적형 검토의견서 양식이다. 전문가 검증 결과로 보완한 앱은 다시 배포하여 실무에서 함께 쓰고, 이를 통합한 온톨로지와 에이전트를 설계 검토에 반영하여 설계 시스템을 개선하며, 조건 입력에서 종합 검토의견서까지 자동으로 작성되는 흐름을 구현하고자 한다. 전문가 검증에서는 SECI 단계별로 보완할 지식의 목록을 얻고, 비교 평가에서는 온톨로지를 결합한 조건에서 영향 경로의 추적과 근거 설명이 향상될 것으로 기대한다(차이가 없더라도 개선 근거로 분석).')

H('7. 연구의 기여','What are the contributions to the area? (분야에 대한 기여)')
P('학문적으로는 첫째, 실무자가 생성형 AI로 개발한 도구의 지식을 선언적·절차적 단계에서 상황적·전략적 단계까지 확장하는 통합 모델을 제시하고, 둘째, 계산은 결정론적 도구가, 관계는 온톨로지가, 설명은 LLM이 맡는 하이브리드 구조의 검증 방법을 제안한다. 실무적으로는 데이터센터 기획설계에서 사업성 판단의 바탕이 되는 전력·설비 규모 검토를 자동화하여 막대한 자본이 투입되는 사업의 초기 판단을 더 정확하고 신속하게 할 수 있고, 협력업체 검토 전에도 근거 있는 종합 검토로 설계 변경과 재작업의 위험을 줄이며, 개인의 검토 경험을 조직의 자산으로 남길 수 있다. 이 방식은 다른 용도의 건물에도 응용할 수 있으나, 본 연구는 데이터센터 한 분야와 필자가 개발한 앱을 대상으로 하므로 다른 용도로의 확장은 후속 연구로 남긴다.')

H('참고문헌')
REFS=['김재성, 이원재. (2018). 2000년대 이후 국내 데이터센터의 실(room) 프로그램과 공간구성에 관한 연구. *한국문화공간건축학회논문집, 61*, 149–157.',
'김혜정, 김미경, 전한종. (2019). 인공지능 기술을 활용한 BIM 설계의 디자인 대안 생성 프로세스에 관한 기초적 연구. *대한건축학회 학술발표대회 논문집, 39*(2), 136–139.',
'이명진. (2021). 데이터센터의 공간구성. *대한설비공학회 동계학술발표대회 논문집*, 160–163.',
'이병수. (2016). *건축기획단계 매스 규모산정을 위한 지식기반 BIM 시스템 구현* [석사학위논문, 한양대학교 대학원].',
'이병수, 지승열, 전한종. (2016). 건축기획 매스 규모산정의 설계지식 재현을 위한 지식기반 BIM 시스템 구현. *한국CDE학회 논문집, 21*(3), 252–266. https://doi.org/10.7315/CDE.2016.252',
'이용주. (2020). *인공지능 기술의 전문가 시스템을 활용한 BIM 기반 친환경 건축 설계지원에 관한 연구* [박사학위논문, 한양대학교].',
'Bragança, L., Vieira, S. M., & Andrade, J. B. (2014). Early stage design decisions: The way to achieve sustainable buildings at lower costs. *The Scientific World Journal, 2014*, Article 365364. https://doi.org/10.1155/2014/365364',
'Cai, S., & Gou, Z. (2026). Towards energy-efficient data centers: A comprehensive review of passive and active cooling strategies. *Energy and Built Environment, 7*, 206–226. https://doi.org/10.1016/j.enbenv.2024.08.009',
'Chen, N., Lin, X., Jiang, H., & An, Y. (2024). Automated building information modeling compliance check through a large language model combined with deep learning and ontology. *Buildings, 14*(7), Article 1983. https://doi.org/10.3390/buildings14071983',
'de Jong, T., & Ferguson-Hessler, M. G. M. (1996). Types and qualities of knowledge. *Educational Psychologist, 31*(2), 105–113.',
'Dong, Y., Zhan, Z., Hu, Y., Doe, D. M., & Han, Z. (2025). AI BIM coordinator for non-expert interaction in building design using LLM-driven multi-agent systems. *Automation in Construction, 180*, Article 106563. https://doi.org/10.1016/j.autcon.2025.106563',
'International Energy Agency. (2025). *Energy and AI*. https://www.iea.org/reports/energy-and-ai',
'Nonaka, I., & Takeuchi, H. (1995). *The knowledge-creating company: How Japanese companies create the dynamics of innovation*. Oxford University Press.',
'Peffers, K., Tuunanen, T., Rothenberger, M. A., & Chatterjee, S. (2007). A design science research methodology for information systems research. *Journal of Management Information Systems, 24*(3), 45–77. https://doi.org/10.2753/MIS0742-1222240302']
for ref in REFS:
    p=d.add_paragraph(); pf=p.paragraph_format; pf.left_indent=Cm(0.9); pf.first_line_indent=Cm(-0.9); pf.line_spacing=1.0; pf.space_after=Pt(1)
    for k,part in enumerate(ref.split('*')):
        if part: r=p.add_run(part); r.font.size=Pt(8.5); r.font.italic=(k%2==1)
P('※ 사례 앱은 Claude Code로 개발하였으며, 본 계획서의 초안 작성과 정리에 생성형 AI를 활용하였다.',8.5,first=0,sb=3,color='404040')
from docx.opc.part import Part
from docx.opc.packuri import PackURI
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from xml.sax.saxutils import escape
W='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
def _fn(i,txt):
    return (f'<w:footnote w:id="{i}"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
            f'<w:r><w:rPr><w:vertAlign w:val="superscript"/><w:sz w:val="16"/></w:rPr><w:footnoteRef/></w:r>'
            f'<w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t xml:space="preserve"> {escape(txt)}</w:t></w:r></w:p></w:footnote>')
xml=(f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {W}>'
     '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
     '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
     + ''.join(_fn(i+1,t) for i,t in enumerate(FNS)) + '</w:footnotes>')
fpart=Part(PackURI('/word/footnotes.xml'),'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',xml.encode('utf-8'),d.part.package)
d.part.relate_to(fpart,RT.FOOTNOTES)
cp=d.core_properties; cp.author='임상철'; cp.last_modified_by='임상철'; cp.title='온톨로지 기반 AI 에이전트를 활용한 데이터센터 초기 설계 검토 프레임워크 연구'; cp.subject='디자인 컴퓨팅 연구계획서'
d.save('디자인컴퓨팅_연구계획서_2026160492_임상철.docx'); print('ok')
