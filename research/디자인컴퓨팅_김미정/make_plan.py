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
n=d.styles['Normal']; n.font.size=Pt(9.5); fonts(n.element.get_or_add_rPr(),'Times New Roman','바탕'); n.paragraph_format.line_spacing=1.15; n.paragraph_format.space_after=Pt(2)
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
    t._tbl.tblPr.append(bd); t.autofit=False
    tw=t._tbl.tblPr.find(qn('w:tblW'))
    if tw is None: tw=OxmlElement('w:tblW'); t._tbl.tblPr.append(tw)
    tw.set(qn('w:type'),'dxa'); tw.set(qn('w:w'),str(int(sum(widths)*567)))
    for gc,wd in zip(t._tbl.tblGrid.findall(qn('w:gridCol')),widths): gc.set(qn('w:w'),str(int(wd*567)))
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


def FIGB(name,w):
    p=P('',first=0,align=WD_ALIGN_PARAGRAPH.CENTER,sa=0,sb=2); p.paragraph_format.keep_with_next=True; p.paragraph_format.line_spacing=1.0
    p.add_run().add_picture(FIG+name,width=Cm(w))
def B(t):  # 굵은 소제목(단계·연구 질문)
    p=P(t,bold=True,first=0,sa=1); p.paragraph_format.keep_with_next=True; return p
def LBL(lab,t):  # 굵은 머리표 + 본문
    p=P('',first=0); p.runs[0]._r.getparent().remove(p.runs[0]._r)
    r=p.add_run(lab+' '); r.font.bold=True; p.add_run(t); p.paragraph_format.left_indent=Cm(0.5); return p

H('1. 연구 동기','관련 이슈에 관심을 가진 동기')
P('AI 기술의 발전으로 기존 건축설계 과정에서 발생하는 불합리한 부분을 개선하고, 건축가의 전문 분야 검토 영역을 확장할 수 있다는 점에서 본 연구를 시작하였다.')
P('연구자는 데이터센터 설계 실무를 진행하면서 초기 기획·계획설계 단계에 전기·기계설비 등 전문 분야의 검토가 필요한 경우를 다수 경험하였다. 프로젝트 초기에는 전문 협력업체와 계약이 이루어지지 않은 경우가 많아 유사 사례를 통한 유추, 건축가의 경험 및 협력업체의 비공식적인 도움을 기반으로 건축 규모를 산정하였다. 이후 전문 분야의 검토 결과에 따라 전기실, 발전기실, 데이터홀의 규모 및 층고가 변경되는 문제가 발생하였다.')
P('이를 개선하기 위해 전문 협력업체와의 협의 과정에서 습득한 도메인 지식과 검토 방법을 기반으로 AI 바이브 코딩 기술을 활용하여 앱을 개발하였다. 개발한 앱은 전력 이중화 검토, 데이터홀 단면 검토, 발전기실 급·배기 검토 등 3가지이며, 현재 실무에 시범 적용 중이다(<그림 1>).')
P('개별 앱을 활용한 정량적 검토는 가능하였으나, 설계 조건의 변경에 따른 검토 항목 간의 영향 관계와 종합적인 판단은 여전히 건축가의 지식과 경험에 의존하고 있다. 이에 본 연구에서는 기존 앱의 개발 과정과 구성 원리를 지식 이론을 기반으로 분석하고, 개별 앱의 검증 및 통합을 통해 온톨로지 기반 AI 에이전트로 발전시키는 프레임워크를 연구하고자 한다.')
blank()
FIGB('fig_plan_apps.png',12.5)
cap('<그림 1> 개발한 검토 앱 3종의 실행 화면: (a) 전력 이중화[[사례 A 전력 이중화 검토 앱: https://power-redundancy-calculator.vercel.app]], (b) 데이터홀 단면[[사례 B 데이터홀 단면 검토 앱: https://datahall-section-check.vercel.app]], (c) 발전기실 급·배기[[사례 C 발전기실 급·배기 계산 앱: https://generator-calc.vercel.app (접속 주소는 모두 2026년 12월 기준)]]',False)
SRC('자료: 저자 개발 앱 실행 화면, 2026.11 (시범 적용 단계)')
blank()

H('2. 연구 문제',"What's the research problem to be addressed? (해결하고 싶은 문제)")
P('본 연구에서 해결하고자 하는 문제는 초기 기획설계 단계에서 전문 분야 간 검토의 부정합으로 인해 발생하는 설계 변경의 리스크이다. 기존에 개발한 앱은 개별 전문 분야에 대한 정량적 검토가 가능하다는 점에서 기존 방식보다 개선되었으나, 앱 간의 지식 연결 및 종합적인 검토에는 한계가 있다. 이에 개발된 3가지 앱을 대상으로 Nonaka와 Takeuchi(1995)의 지식 변환 이론(SECI)을 기반으로 예비 분석을 진행하였다.')
P('공동화 단계는 전문 협력업체와의 협의 및 실무 경험을 통해 지식을 습득하는 과정으로, 별도의 판정 없이 기술하였다. 표출화 단계는 습득한 전문 지식이 앱의 입력 변수, 산식, 근거 및 결과값으로 명시화되었는지를 분석하였다. 연결화 단계는 명시화된 지식과 설명 문서, 기준 사례 및 지식 원본 간의 정합성과 관리 체계를 분석하였다. 내면화 단계는 앱의 배포 및 활용을 통한 지식 습득과 사용자 의견의 반영 여부를 분석하였다.')
P('분석은 앱의 실행 화면과 소스코드를 기반으로 하였으며, 세부 요소별로 충족, 부분 충족, 미흡으로 구분하여 판정 근거를 기록하였다. 본 분석은 연구자에 의한 예비 분석으로, 결과를 점수화하지 않고 지식 변환 단계별 보완 사항을 도출하였으며, 이후 연구에서 전문 분야 실무자의 검증을 진행하고자 한다.')
P('2026년 11월 버전을 기준으로 분석한 결과, 개별 앱의 분석 요소 중 근거 및 가정의 표시(사례 B)와 사용자 의견 수렴(사례 C)은 미흡으로, 문서와 코드의 일치, 기준 사례를 통한 검증, 지식 원본 관리 등의 항목은 부분 충족으로 나타났다(<표 1>). 특히 연결화 단계에서는 개별 앱 내부의 지식은 구조화되어 있으나, 앱 간의 지식 연결은 이루어지지 않은 것으로 분석되었다.')
blank()
cap('<표 1> SECI 4단계에 따른 앱 3종의 예비 분석 결과(연구자)')
TABLE([['SECI 단계','지식 변환','세부 요소','예비 분석 결과'],
 ['공동화','암묵지 → 암묵지','협력업체 협의, 실무 경험(기술 항목)','앱 3종 모두 협의와 실무 경험에서 출발(판정 제외)'],
 ['표출화','암묵지 → 형식지','전문 검토 영역, 적정 변수·단위 입력, 산식·규칙 근거, 근거·가정 표시, 출력·공간 표현','근거·가정 표시는 A 부분 충족, B 미흡, C 충족이며, 나머지는 모두 충족'],
 ['연결화','형식지 → 형식지','문서-코드 일치, 기준 사례 시험, 자체 점검, 지식 원본 관리','문서-코드 일치는 A 충족, B·C 부분 충족, 기준 사례 시험은 모두 부분 충족, 자체 점검은 모두 충족, 지식 원본 관리는 A·B 부분 충족, C 충족이며, 앱 사이의 결합은 없음'],
 ['내면화','형식지 → 암묵지','배포·접근, 의견 수집·처리','배포·접근은 모두 충족, 의견 수집·처리는 A·B 부분 충족, C 미흡']],[1.8,2.7,4.6,7.5])
SRC('자료: Nonaka & Takeuchi(1995)의 SECI 모형을 참고하여 재구성; 2026.11 버전 기준, 연구자 예비 분석(전문가 검증 전)')
blank()
P('설계 지식은 지식 유형에 따라 선언적(입력값·기준), 절차적(산식·계산 순서), 상황적(설계 조건과 연결 관계), 전략적(검토 순서와 종합 판단) 지식으로 구분할 수 있다(de Jong & Ferguson-Hessler, 1996; 이병수, 2016). 기존 앱은 선언적·절차적 지식의 명시화 및 구현에 해당하며, 상황적·전략적 지식은 시스템에 충분히 반영되지 않은 것으로 판단된다. 이러한 지식 유형의 확장을 위해 개별 앱의 지식을 온톨로지로 구조화하고, AI 에이전트를 활용하여 종합적인 검토가 가능한 시스템을 구축하고자 한다. 이를 위한 연구 질문은 다음과 같다.')
LBL('RQ1.','개별 검토 앱의 지식을 온톨로지로 통합할 경우 설비와 건축 공간 간의 상황적 지식을 어떻게 표현할 수 있는가?')
LBL('RQ2.','LLM 기반 AI 에이전트를 통해 개별 앱과 온톨로지를 연계하고, 산식과 근거를 기반으로 한 종합 검토의견서를 도출할 수 있는가?')
LBL('RQ3.','기존 수작업 검토 방식 및 온톨로지 없이 LLM과 앱을 연동한 방식에 대비하여 검토 항목의 식별, 영향 관계의 추적 및 근거 설명에 어떠한 차이가 있는가?')

H('3. 연구의 필요성','Why does it need addressing (significance)? (왜 해결이 필요한지)')
P('건축설계의 단계 중 초기 기획·계획설계 단계는 사업의 규모와 설계 방향을 결정하는 중요한 과정이며, 초기 단계의 결정은 건축물의 성능과 생애주기 비용에 큰 영향을 미친다(Bragança et al., 2014). 일반 시설의 경우 발주처의 요구 사항, 건축물 용도에 따른 설계 각론, 유사 사례 및 건축가의 경험을 기반으로 기획설계안의 도출이 가능하다. 하지만 데이터센터와 같은 특수 시설은 전문 분야의 공간 비중이 크고, 설비 시스템에 따른 건축계획의 변화가 많아 초기 단계에서 건축가의 검토 영역에 한계가 있다.')
P('데이터센터의 메인 층(서버실·항온항습실) 연면적과 기계·전기실 연면적의 비율은 일반적으로 1:1로 구성된다(김재성·이원재, 2018). 따라서 전문 분야의 검토 결과는 건축물의 규모 및 공간 구성에 직접적인 영향을 미친다. 또한 전 세계 데이터센터의 전력 수요는 2030년까지 두 배 이상 증가할 것으로 전망되고 있으며(International Energy Agency, 2025), 이에 따라 데이터센터 초기 계획설계에서 전문 분야 검토의 중요성도 증가하고 있다.')
P('전문 분야의 검토가 충분히 이루어지지 않은 상태에서 도출된 기획설계안은 사업 진행 여부에 대한 판단뿐만 아니라 이후 설계 변경 및 사업비 증가에도 영향을 미칠 수 있다. 이에 전문 협력업체의 정식 검토 이전에 건축가가 전문 분야의 검토 항목을 식별하고, 근거를 기반으로 정량적인 검토를 수행할 수 있도록 지식을 확장하는 방법에 대한 연구가 필요하다. 본 연구에서는 데이터센터의 공간 구성 중 건축물의 볼륨(층고)과 서포팅 인프라의 규모에 영향을 미치는 전문 분야의 검토 요소를 연구 대상으로 한다(<그림 2>).')
blank()
FIGB('fig_2_1_space.png',10.5)
cap('<그림 2> 데이터센터의 공간구성과 앱 3종의 검토 위치',False)
SRC('자료: 이명진(2021)의 그림 1을 참고하여 재구성, 면적 비율은 김재성·이원재(2018)')
blank()

H('4. 연구 동향','How are the current existing research? (연구동향 파악)')
P('건축 기획설계 단계의 설계 자동화 및 지식 구조화와 관련하여 BIM, 전문가 시스템 및 인공지능 기술을 활용한 다양한 연구가 선행되었다. 이병수 외(2016)는 건축기획 단계의 매스 규모산정을 위한 설계 지식을 지식기반 BIM 시스템으로 구현하였으며, 이용주(2020)는 전문가 시스템을 활용한 BIM 기반 친환경 건축설계 지원에 관한 연구를 진행하였다. 김혜정 외(2019)는 인공지능 기술을 활용한 BIM 설계의 디자인 대안 생성 프로세스를 연구하였다. LLM과 온톨로지를 활용한 연구로는 Chen et al.(2024)의 LLM·딥러닝·온톨로지 기반 BIM 규정 검토 자동화 연구와 Dong et al.(2025)의 LLM 기반 다중 에이전트를 활용한 BIM 설계 조정 연구가 있다. 데이터센터와 관련된 선행연구에서는 국내 데이터센터의 실 프로그램 및 공간 구성(김재성·이원재, 2018; 이명진, 2021)과 에너지 효율을 고려한 냉각 전략(Cai & Gou, 2026) 등이 연구되었다.')
P('선행연구를 통해 설계 지식의 구조화, 전문 분야의 검토 자동화 및 LLM과 온톨로지의 연계 가능성을 확인할 수 있었다. 하지만 조사한 선행연구의 범위에서는 건축설계 실무자가 전문 분야의 지식을 기반으로 검토 앱을 개발하고, 이를 검증 및 통합하여 설비 용량의 변화에 따른 건축 공간의 영향을 종합적으로 검토하는 프레임워크에 관한 연구는 확인되지 않았다. 본 연구에서는 선행연구의 지식 구조화 방법과 LLM 및 온톨로지의 활용 방법을 참고하여 개별 검토 앱의 지식을 통합하는 연구를 진행하고자 한다. 선행연구의 주요 내용과 본 연구의 차이점은 <표 2>와 같다.')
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
P('연구의 방법은 문헌조사, 사례 분석, 전문가 검증, 프레임워크 개발 및 비교 평가를 기반으로 한다. 전체 연구 과정은 Peffers et al.(2007)의 설계과학연구 방법론(DSRM)을 기반으로 구성하였으며, 구체적인 개발 및 평가 과정은 다음의 4단계로 진행한다(<그림 3>).')
B('1단계. 앱 통합 및 지식 원본 정리')
P('기존에 개발한 3가지 앱의 입력 변수, 산식, 기준값 및 출처를 분석하고, 이를 Markdown 형식의 지식 문서로 정리한다. 개별 앱에서 사용하고 있는 중복 산식을 정리하고, 전문 분야의 확인을 거친 기준값과 기획설계를 위해 가정한 값을 구분하여 명시화한다. 또한 AI 에이전트에서 개별 앱의 계산 기능을 활용할 수 있도록 API 형태로 구성한다.')
B('2단계. 온톨로지 구축')
P('개별 앱의 지식 문서를 기반으로 설계 가정, 전문 시스템, 계산 결과, 건축 공간, 설계 제약, 검토 근거 및 설계 결정 등의 주요 개념을 정의한다. LLM을 활용하여 클래스, 속성 및 관계의 후보를 도출하고, 연구자와 전문 분야 실무자의 검토를 통해 수정 및 확정한다. 온톨로지는 OWL/RDF를 기반으로 구축하며, 사전에 설정한 역량 질문에 대한 SPARQL 질의 결과와 SHACL 검사를 통해 지식 구조 및 관계의 적합성을 검증한다.')
B('3단계. AI 에이전트 구성')
P('사용자가 입력한 설계 조건을 기반으로 검토에 필요한 입력값을 확인하고, 개별 앱을 호출하여 결과값을 도출할 수 있도록 AI 에이전트를 구성한다. 수치적 검토는 앱의 산식을 기반으로 하며, 검토 항목 간의 영향 관계는 온톨로지를 통해 확인한다. LLM은 개별 검토 결과와 영향 관계를 취합하여 종합적인 검토의견을 도출하는 역할을 한다. 검토의견서는 입력 조건, 산정 결과 및 근거, 건축 공간에 미치는 영향, 추가 검토 사항으로 구성한다. 검토 결과는 확인된 사항, 가정을 기반으로 산정한 사항 및 미확정 사항으로 구분하여 표현한다.')
B('4단계. 비교 평가')
P('데이터센터의 초기 계획설계에서 발생할 수 있는 수전용량 증설 및 냉각 방식 변경을 검토 시나리오로 설정하고, 조건 A(기존 검토 방식: 수작업 및 자료 검색), 조건 B(LLM과 개별 검토 앱의 연계, 온톨로지 미적용), 조건 C(LLM·검토 앱·온톨로지의 통합)의 3가지 검토 조건을 비교한다. 조건 B와 C의 경우 동일한 계산 앱과 참고 자료 접근 조건을 적용하여 온톨로지의 적용 여부에 따른 차이를 분석한다.')
P('평가 대상은 건축설계 실무자 15명 이상으로 계획하며, 동일한 참가자가 3가지 검토 조건을 수행하는 반복측정 방식으로 진행한다. 검토 순서에 따른 학습 효과를 최소화하기 위해 조건별 수행 순서를 상쇄한다. 평가 지표는 검토 항목 식별률, 영향 경로 정확도, 근거 제시의 적합성 및 검토 소요 시간으로 구성한다. 검토 항목 식별률과 영향 경로 정확도는 시나리오별 정답 항목 및 영향 경로 중 정확하게 도출된 항목의 비율로 산정한다. 근거 제시의 적합성은 사전에 마련한 평가 기준표를 기반으로 2명 이상의 평가자가 판정하고, 평가자 간 일치도를 확인한다. 조건별 평가 결과는 반복측정 분산분석을 기반으로 분석하며, 자료의 분포에 따라 혼합효과모형 또는 비모수 검정을 적용한다. 분석 결과는 효과크기 및 신뢰구간과 함께 제시한다. 연구 가설은 다음과 같이 설정하였다.')
LBL('H1.','조건 B와 C는 조건 A에 비해 검토 항목 식별률이 높고 검토 소요 시간이 짧을 것이다.')
LBL('H2.','조건 C는 조건 B에 비해 영향 관계의 추적 정확도 및 근거 설명의 적합성이 높을 것이다.')
LBL('H3.','조건 C는 조건 A에 비해 주요 건축 공간의 제약 사항에 대한 탐지 정확도가 높을 것이다.')
P('연구 질문과 연구 단계의 관계는 RQ1의 경우 1·2단계, RQ2는 3단계, RQ3는 4단계에서 분석하도록 구성하였다. 기존 앱의 예비 분석에서 부분 충족 및 미흡으로 판정된 요소는 앱의 보완 및 프레임워크 개발 과정에 반영한다.')
blank()
FIGB('fig_dsrm_process.png',14.0)
cap('<그림 3> 연구 과정(DSRM 6단계)',False)
SRC('자료: Peffers et al.(2007)의 DSRM 6단계를 참고하여 재구성')
blank()
P('지식 변환 이론을 기반으로 한 검증은 개발 전후의 앱을 대상으로 분야별 실무 전문가 2~3인이 동일한 SECI 점검표를 활용하여 진행한다. 세부 요소별 판정 근거를 기록하고, 전문가 간 판정에 차이가 있는 경우 협의 과정 및 결과를 기록한다. 분석 결과는 점수로 합산하지 않고 지식 변환 단계별 보완 사항과 개선 내용을 중심으로 기술한다. 특히 연결화 단계에서 나타난 앱 간의 지식 연결에 대한 한계가 온톨로지의 적용을 통해 개선되었는지를 분석한다. 앱의 경우 웹 배포 이후 지속적인 의견 수렴 및 업데이트가 이루어지는 구조이므로, 분석 및 비교 평가에서는 대상 앱의 버전을 고정하여 진행한다.')
P('온톨로지에 표현된 관계는 설계 지식의 구조화를 위한 것으로, 물리적 인과관계가 실증된 것을 의미하지 않는다. 따라서 수치적 결과는 검토 앱의 산식을 기반으로 도출하도록 하며, 근거 없이 도출된 결과는 오답으로 분류한다. 현재 예비 개발 단계에서는 기존 검토 앱을 AI 에이전트와 연계하고, 수전용량 검토와 관련된 지식을 JSON 형식으로 구조화한 임시 시제품[[DC 통합검토 온톨로지 시제품(설계검토 에이전트): https://dc-infra-ontolog.vercel.app (평가 범위 제외)]]을 개발하였다(<그림 4>). 현재 시제품은 개별 앱의 호출 및 연계 가능성을 확인한 단계이며, OWL/RDF 및 SHACL 기반의 온톨로지 구현과 종합 검토의견서의 품질 검증은 본 연구에서 진행한다. 임시 시제품은 비교 평가의 대상에서 제외한다.')
blank()
FIGB('fig_plan_proto.png',13.0)
cap('<그림 4> 임시 시제품의 온톨로지 기록 예(왼쪽)와 실행 화면(오른쪽)',False)
SRC('자료: 저자 개발 시제품의 운영 안내서(수치는 예시)와 실행 화면(가상 조건 질의), 2026.12')
blank()

H('6. 기대 결과','What are the expected outcomes of the research? (기대하는 결과)')
P('본 연구의 산출물은 개별 검토 앱의 통합 지식 문서, 설비 시스템과 건축 공간 간의 관계를 표현한 온톨로지, AI 에이전트 프로토타입 및 종합 검토의견서 양식으로 구성한다. 전문가 검증을 통해 기존 앱의 지식 변환 단계별 보완 요소를 도출하고, 이를 반영하여 개별 앱의 완성도를 높이고자 한다. 또한 개별 앱에 명시화된 지식을 온톨로지로 구조화하고, AI 에이전트를 통해 설계 조건의 입력에서 종합 검토의견서의 도출까지 이루어질 수 있는 프레임워크를 구현하고자 한다. 비교 평가에서는 온톨로지의 적용 여부에 따른 검토 항목의 식별, 영향 관계의 추적, 근거 설명 및 검토 소요 시간의 차이를 확인한다. 개선 효과가 확인되지 않은 항목의 경우에도 그 원인을 분석하여 이후 프레임워크의 보완 및 발전을 위한 자료로 활용한다.')

H('7. 연구의 기여','What are the contributions to the area? (분야에 대한 기여)')
P('학문적 측면에서 본 연구는 건축설계 실무자가 전문 분야의 지식을 기반으로 개발한 검토 앱의 구성 및 발전 과정을 지식 이론을 통해 분석하고, 이를 통합하는 프레임워크를 제안한다는 점에 의의가 있다. 개별 앱에 명시화된 선언적·절차적 지식을 상황적·전략적 지식으로 확장하는 방법을 제시하고, 계산 앱, 온톨로지 및 LLM의 역할을 구분한 설계 검토 시스템의 구성과 검증 방법을 제안한다.')
P('실무적 측면에서는 데이터센터의 초기 기획설계 단계에서 건축가의 전문 분야 검토 영역을 확장하고, 설비 용량 및 건축 공간의 규모에 대한 정량적인 검토를 지원할 수 있다는 점에 의의가 있다. 이를 통해 초기 기획설계의 정확도를 높이고, 전문 분야의 검토 결과에 따라 발생할 수 있는 설계 변경 및 재작업의 리스크를 감소시키는 데 기여할 수 있을 것으로 판단된다. 또한 개인의 실무 경험을 통해 습득한 전문 분야의 지식을 앱과 지식 문서로 구조화하여 조직 내에서 공유하고, 지속적으로 발전시킬 수 있는 설계 지식 관리 체계로 활용할 수 있다. 다만 본 연구는 데이터센터라는 한정된 시설 유형과 연구자가 개발한 앱을 대상으로 한다는 한계가 있다. 산업시설 등 전문 분야의 검토 비중이 높은 다른 특수 시설로의 적용 가능성에 대한 검증은 후속 연구의 범위로 한다.')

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
        if part: r=p.add_run(part); r.font.size=Pt(8); r.font.italic=(k%2==1)
P('※ 사례 앱은 Claude Code로 개발하였으며, 본 계획서의 초안 작성 및 문장 정리에 생성형 AI를 활용하였다.',8.5,first=0,sb=3,color='404040')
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
