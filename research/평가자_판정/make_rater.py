import docx, openpyxl
from docx.shared import Pt, Cm
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

CAT=['●','◐','○','해당 없음']
EL=[('①','전문 검토 영역','지식 명시화','앱이 다루는 전문 분야의 검토 항목과 그것이 영향을 주는 건축 공간이 분명한가',
     '검토 항목과 공간 영향이 화면이나 설명에 모두 명시됨','검토 항목은 있으나 공간 영향이 불분명하거나 일부 항목이 모호함','검토 항목이 불분명함','화면 첫 부분, 설명 문구'),
    ('②','적정 변수·단위 입력','지식 명시화','입력 변수에 단위와 허용 범위가 정해져 있는가',
     '모든 입력 변수에 단위와 범위(기본값·한계)가 있음','일부 변수의 단위나 범위가 없음','단위나 범위가 대부분 없음','입력 화면, 입력 검사 코드'),
    ('③','산식·규칙 근거','지식 명시화','계산식과 판단 규칙이 화면이나 코드에서 확인되는가',
     '계산식이 화면에 보이거나 코드에서 바로 추적됨','일부 계산만 확인되고 나머지는 불투명함','계산 과정을 확인할 수 없음','계산식 표시 영역, 계산 코드'),
    ('④','근거·가정 표시','지식 명시화','기준값의 출처와 가정이 사용자에게 보이는가',
     '핵심 기준값 모두에 출처 또는 가정이 화면에 표시됨','일부만 표시되거나 코드에서만 확인됨','표시가 없음','기준값 옆 설명, 주석, 도움말'),
    ('⑥','출력·공간 표현','도구 구현','결과가 평면·단면·입면·다이어그램 같은 공간으로 표현되는가',
     '핵심 결과가 도면이나 다이어그램으로 자동 표현됨','수치 표와 일부 도식만 있음','수치만 있음','결과 화면'),
    ('⑦','문서-코드 일치','검증','설명 문서의 산식·기준값이 실제 코드나 화면의 값과 맞는가',
     '표본 3곳 이상을 대조해 모두 일치함','대조한 곳 중 일부가 다르거나 확인하지 못한 부분이 있음','다수가 일치하지 않음','설명 문서와 계산 코드 또는 화면 값'),
    ('⑧','기준 사례 시험','검증','결과를 알려진 기준 사례와 비교하는 시험이 있는가',
     '저장소나 앱에 기준 사례 시험이 있고 통과함','수동으로 비교한 기록만 있음','시험이 없음','저장소의 시험 파일, 비교 기록. 계산이 제조사 카탈로그값 조회 중심이라 시험 대상이 아니면 "해당 없음"(사유 기재)'),
    ('⑨','자체 점검','검증','개발자가 결과를 다른 방법이나 도구로 교차 확인했는가',
     '다른 LLM 또는 기존 사례와 교차 확인한 기록이 있음','일부 항목만 확인함','확인 기록이 없음','교차 확인 기록. 점검 대상이 되는 계산이 없으면 "해당 없음"(사유 기재)'),
    ('⑩','배포·접근','공유·개선','설치 없이 링크로 접속해 쓸 수 있는가',
     '링크로 바로 접속되고 기능이 동작함','접속은 되나 제한이 있음','접속할 수 없음','접속 주소 직접 확인'),
    ('⑪','의견 수집·처리','공유·개선','사용자 의견을 받고 반영한 체계적인 이력이 있는가',
     '의견 수집 경로와 반영 이력이 모두 기록됨','비공식 경로로 일부만 반영함','수집·반영 이력이 없음','업데이트 이력, 이슈, 메모'),
    ('⑫','지식 원본 관리','공유·개선','기준값·카탈로그 같은 지식 원본이 코드와 분리되어 갱신·관리되는가',
     '원본이 별도 파일이나 문서로 관리되고 갱신 이력이 있음','일부만 분리되어 있거나 이력이 불완전함','코드 안에 섞여 있고 관리 이력이 없음','저장소의 데이터 파일, 커밋 이력')]
APPS=[('A','전력 이중화 검토','power-redundancy-calculator.vercel.app'),
      ('B','데이터홀 단면 검토','datahall-section-check.vercel.app'),
      ('C','발전기실 급·배기 계산','generator-calc.vercel.app')]
AUTH={'A':'●●●◐●●◐●●◐◐','B':'●●●◐●●◐●●◐◐','C':'●●●●●●NN●◐●'}
def auth(app,i):
    ch=AUTH[app][i]; return '해당 없음' if ch=='N' else ch

# ---------- 1. 평가자용 지침 (docx)
d=docx.Document(); s=d.sections[0]; s.left_margin=s.right_margin=Cm(2); s.top_margin=s.bottom_margin=Cm(1.8)
n=d.styles['Normal']; n.font.size=Pt(10); n.font.name='맑은 고딕'
n.element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'맑은 고딕')
def para(t,b=False,sz=None):
    p=d.add_paragraph(); r=p.add_run(t); r.bold=b
    if sz: r.font.size=Pt(sz)
    return p
para('앱 분석틀 판정 기준표 (평가자용)',True,15)
para('연구: 건축 초기 계획설계의 지식 확장을 위한 Micro-App 분석',False,10)
para('1. 부탁드리는 일',True,12)
for t in ['아래 3개 앱(사례 A, B, C)을 11개 요소별로 판정해 주세요. 앱은 링크에서 직접 써 보시고, 필요하면 저장소(코드)를 확인해 주세요.',
 '판정은 연구자의 판정을 보지 않은 상태에서 독립적으로 해 주세요. 판정 결과는 두 사람의 일치도(kappa)를 계산하는 데만 쓰입니다.',
 '판정 칸에는 ● 충족, ◐ 부분 충족, ○ 미흡, 해당 없음 중 하나를 고르고, 근거 메모에는 확인한 위치나 이유를 한 줄 적어 주세요.',
 '소요 시간은 앱당 약 20~30분 예상입니다.']:
    d.add_paragraph(t,style='List Bullet')
para('2. 대상 앱',True,12)
t=d.add_table(rows=1,cols=3); t.style='Table Grid'
for i,h in enumerate(['사례','앱','접속 주소']): t.rows[0].cells[i].text=h
for a,b,c in APPS:
    r=t.add_row().cells; r[0].text=a; r[1].text=b; r[2].text='https://'+c
para('3. 판정 단계',True,12)
t=d.add_table(rows=1,cols=2); t.style='Table Grid'
t.rows[0].cells[0].text='표시'; t.rows[0].cells[1].text='의미'
for a,b in [('●','충족: 해당 요소가 분명하게 갖춰져 있고 확인됨'),('◐','부분 충족: 일부만 갖춰졌거나 확인이 불완전함'),('○','미흡: 갖춰져 있지 않음'),('해당 없음','요소의 성격상 이 앱에는 적용되지 않음. 이유를 근거 메모에 꼭 적을 것')]:
    r=t.add_row().cells; r[0].text=a; r[1].text=b
para('')
para('4. 요소별 판정 기준',True,12)
t=d.add_table(rows=1,cols=6); t.style='Table Grid'
for i,h in enumerate(['요소','확인할 질문','● 충족','◐ 부분 충족','○ 미흡','확인 위치']): t.rows[0].cells[i].text=h
for no,nm,_,q,f,p_,o,w in EL:
    r=t.add_row().cells
    for i,v in enumerate([f'{no} {nm}',q,f,p_,o,w]): r[i].text=v
for row in t.rows:
    for c in row.cells:
        for p in c.paragraphs:
            p.paragraph_format.space_after=Pt(0)
            for r in p.runs: r.font.size=Pt(8.5)
para('')
para('5. 참고',True,12)
for x in ['⑤ 구현 형태(정적 웹앱, API 등)는 판정하지 않고 기술만 하므로 이 표에 없습니다.',
 '이 기준표는 연구자가 정한 것입니다. 기준이 모호해 판단이 어려운 칸은 억지로 정하지 말고 근거 메모에 이유를 적어 주세요.',
 '실제 프로젝트명이나 협력업체 정보는 이 기준표와 판정 시트에 적지 않습니다.']:
    d.add_paragraph(x,style='List Bullet')
d.save('판정기준표_평가자용.docx')

# ---------- 2. 평가자용 시트 (blank)
thin=Side(style='thin',color='999999'); bd=Border(left=thin,right=thin,top=thin,bottom=thin)
hf=PatternFill('solid',fgColor='D9D9D9')
wb=openpyxl.Workbook(); ws=wb.active; ws.title='판정'
hdr=['번호','사례','앱','요소','관점','판정','근거 메모']
ws.append(hdr); rows=[]
k=1
for a,an,_ in APPS:
    for no,nm,view,*_ in EL:
        ws.append([k,a,an,f'{no} {nm}',view,None,None]); rows.append((a,no)); k+=1
dv=DataValidation(type='list',formula1='"'+','.join(CAT)+'"',allow_blank=True); ws.add_data_validation(dv); dv.add(f'F2:F{k}')
for c in ws[1]: c.font=Font(bold=True); c.fill=hf
for row in ws.iter_rows(min_row=1,max_row=k):
    for c in row: c.border=bd; c.alignment=Alignment(vertical='center',wrap_text=True)
for col,w in zip('ABCDEFG',[6,6,22,22,12,12,60]): ws.column_dimensions[col].width=w
ws.freeze_panes='A2'
wb.save('판정시트_평가자용.xlsx')

# ---------- 3. 분석용 (연구자 판정 + kappa)
wb=openpyxl.Workbook(); ws=wb.active; ws.title='일치도'
ws.append(['번호','사례','요소','연구자 판정','평가자 판정','일치','비고'])
N=len(rows)
for i,(a,no) in enumerate(rows):
    r=i+2; idx=[e[0] for e in EL].index(no)
    ws.append([i+1,a,f'{no} '+EL[idx][1],auth(a,idx),None,f'=IF(E{r}="","",IF(D{r}=E{r},"일치","불일치"))',None])
last=N+1
ws['I1']='교차표 (행: 연구자, 열: 평가자)'; ws['I1'].font=Font(bold=True)
for j,c in enumerate(CAT): ws.cell(row=2,column=10+j,value=c); ws.cell(row=3+j,column=9,value=c)
ws.cell(row=2,column=14,value='합계'); ws.cell(row=7,column=9,value='합계')
for i in range(4):
    for j in range(4):
        ws.cell(row=3+i,column=10+j,value=f'=COUNTIFS($D$2:$D${last},$I{3+i},$E$2:$E${last},{openpyxl.utils.get_column_letter(10+j)}$2)')
    ws.cell(row=3+i,column=14,value=f'=SUM(J{3+i}:M{3+i})')
for j in range(4):
    L=openpyxl.utils.get_column_letter(10+j); ws.cell(row=7,column=10+j,value=f'=SUM({L}3:{L}6)')
ws.cell(row=7,column=14,value='=SUM(N3:N6)')
ws['I9']='판정 수 (N)'; ws['J9']='=N7'
ws['I10']='관찰 일치율 (po)'; ws['J10']='=IF(N7=0,"",(J3+K4+L5+M6)/N7)'
ws['I11']='우연 일치율 (pe)'; ws['J11']='=IF(N7=0,"",(N3*J7+N4*K7+N5*L7+N6*M7)/(N7*N7))'
ws['I12']="Cohen's kappa"; ws['J12']='=IF(N7=0,"",IF(J11=1,"계산 불가",(J10-J11)/(1-J11)))'
ws['I14']='해석 기준 (Landis & Koch, 1977): 0.61~0.80 상당한 일치, 0.81 이상 거의 완전한 일치'
ws['I15']='사용법: E열에 평가자의 판정을 그대로 붙여 넣으면 자동 계산됩니다. 불일치 칸은 F열에서 확인하세요.'
for c in ws[1]: c.font=Font(bold=True); c.fill=hf
for col,w in zip('ABCDEFGHIJKLMN',[6,6,24,12,12,8,24,3,22,10,10,10,12,8]): ws.column_dimensions[col].width=w
ws.column_dimensions['I'].width=26
ws['J10'].number_format='0.0%'; ws['J11'].number_format='0.0%'; ws['J12'].number_format='0.00'
wb.save('분석용_일치도_연구자전용.xlsx'); print('ok',N)
