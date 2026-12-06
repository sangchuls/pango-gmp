import copy, docx, sys
from docx.shared import Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
SRC='/home/user/pango-gmp/research/final/과제보고서_양식반영.docx'
OUT='/home/user/pango-gmp/research/final/과제보고서_양식반영_업데이트.docx'
FIG='/home/user/pango-gmp/research/figures/fig_plan_proto.png'
d=docx.Document(SRC); P=d.paragraphs

def rep(p,old,new):
    """run 서식을 유지하며 문단 안의 old를 new로 바꾼다"""
    runs=p.runs; txt=''.join(r.text for r in runs); k=txt.find(old)
    assert k>=0 and txt.count(old)==1,(old[:30],txt[:60])
    pos=0; first=None
    for r in runs:
        a,b=pos,pos+len(r.text); pos=b
        if b<=k or a>=k+len(old): continue
        s=max(k,a)-a; e=min(k+len(old),b)-a
        if first is None: r.text=r.text[:s]+new+r.text[e:]; first=r
        else: r.text=r.text[:s]+r.text[e:]
def clone_after(p,text):
    """p의 서식을 복제한 새 문단을 p 뒤에 만들고 text로 채운다"""
    n=copy.deepcopy(p._p); p._p.addnext(n); q=docx.text.paragraph.Paragraph(n,p._parent)
    rs=q.runs
    for r in rs[1:]: r._r.getparent().remove(r._r)
    rs[0].text=text; return q

# 1.1 배경: 사업 판단과 사업비
rep(P[47],'공간계획의 변경과 재작업이 발생할 수 있다.','공간계획의 변경과 재작업이 발생할 수 있다. 또한 기획 단계의 검토가 부정확하면 사업 진행 여부에 대한 판단이 달라질 수 있고, 사업을 진행하더라도 초기 기획과의 간극으로 예상하지 못한 설계 변경과 사업비 증가가 발생할 수 있다.')
# 3.2 판정 요약 방식
rep(P[107],'판정 결과는 사례별 ●·◐·○의 빈도로 요약하고, 분석 관점별로','판정 결과는 점수로 합산하지 않고 판정 근거와 함께 기록하여, 분석 관점별로')
# 4.4 판정 빈도 문장
p=P[154]; t=p.text
rep(p,t,'사례별로 보면 미흡으로 판정된 요소는 사례 B의 ④ 근거·가정 표시와 사례 C의 ⑪ 의견 수집·처리였으며, 세 사례에 공통으로 부분 충족으로 나타난 요소는 ⑧ 기준 사례 시험이었다. 판정은 연구자 1인이 수행한 것이므로 수치로 합산하지 않고, 분석 관점별 발견 사항으로 정리하면 다음과 같다.')
# 표 4-1 판정 빈도 3행 삭제
T=d.tables[15]
assert T.rows[-3].cells[0].text.strip()=='판정 빈도'
for r in list(T.rows)[-3:]: r._tr.getparent().remove(r._tr)
# 5.4 DSRM·SECI 연결 문단
clone_after(P[174],'후속 연구는 Peffers 외(2007)의 설계과학연구 절차(문제 식별, 목표 정의, 설계·개발, 시연, 평가, 소통)를 전체 수행 절차로 삼고, 본 보고서의 분석 관점을 Nonaka와 Takeuchi(1995)의 지식 변환 4단계(SECI)로 다시 묶어 분석틀로 사용한다. 지식 명시화의 요소(①~④, ⑥)는 표출화, 검증의 요소와 지식 원본 관리(⑦~⑨, ⑫)는 연결화, 배포와 의견 수집(⑩, ⑪)은 내면화에 해당하며, 앱의 출발점이 된 협력업체 협의와 실무 경험은 공동화로 기술한다. 이 관점에서 사례분석의 핵심 발견은 연결화가 각 앱 안에서만 이루어지고 앱 사이에서는 이루어지지 않았다는 점이며, 이를 지식 유형으로 진단한 결과가 상황적·전략적 지식의 부재(4.5절)이다. 개발 전후의 앱은 분야별 실무 전문가 2~3인이 같은 점검표로 각자 판정하고, 판정이 엇갈린 항목은 협의하여 그 과정을 기록하며, 결과는 점수로 합산하지 않고 지식 변환 단계별 보완 사항으로 서술한다.')
# 5.4 시제품: 주소와 그림
rep(P[191],'임시 시제품(테스트 앱)을 만들어, 도구 등록과 계산 호출이 동작하는 수준까지 확인하였다.','임시 시제품(테스트 앱, dc-infra-ontolog.vercel.app)을 만들어, 도구 등록과 계산 호출이 동작하는 수준까지 확인하였다(그림 5-3).')
cap=clone_after(P[191],'그림 5-3  임시 시제품의 온톨로지 기록 예(왼쪽)와 실행 화면(오른쪽)')
# 캡션·자료 서식은 그림 5-2의 것을 복제
cap._p.getparent().remove(cap._p)
c2=copy.deepcopy(P[188]._p); P[191]._p.addnext(c2); capp=docx.text.paragraph.Paragraph(c2,P[191]._parent)
for r in capp.runs[1:]: r._r.getparent().remove(r._r)
capp.runs[0].text='그림 5-3  임시 시제품의 온톨로지 기록 예(왼쪽)와 실행 화면(오른쪽)'
s2=copy.deepcopy(P[189]._p); c2.addnext(s2); srcp=docx.text.paragraph.Paragraph(s2,P[191]._parent)
for r in srcp.runs[1:]: r._r.getparent().remove(r._r)
srcp.runs[0].text='자료: 저자 개발 시제품의 운영 안내서(수치는 예시, 프로젝트명은 별칭)와 실행 화면(가상 조건 질의), 2026.12 (분석 대상 제외)'
# 그림 문단 (캡션 앞)
fp=copy.deepcopy(P[188]._p); P[191]._p.addnext(fp); figp=docx.text.paragraph.Paragraph(fp,P[191]._parent)
for r in figp.runs[1:]: r._r.getparent().remove(r._r)
figp.runs[0].text=''; figp.runs[0].add_picture(FIG,width=Cm(15.5)); figp.paragraph_format.keep_with_next=True
# 5.5 한계: 객관성 보완 계획
rep(P[193],'이를 보완하기 위해 판정 근거를 공개 저장소와 실행 화면처럼 다시 확인할 수 있는 자료로 한정하였다.','이를 보완하기 위해 판정 근거를 공개 저장소와 실행 화면처럼 다시 확인할 수 있는 자료로 한정하였으며, 후속 연구에서는 분야별 실무 전문가의 독립 판정과 협의 기록으로 판정의 객관성을 보완할 계획이다.')
for i,o,n in [(38,'\t27','\t28'),(39,'\t28','\t29'),(40,'\t30','\t31')]: rep(P[i],o,n)
rep(P[6],'2026년 11월 23일','2026년 12월 6일')
d.save(OUT); print('saved')
