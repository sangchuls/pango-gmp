# 사용자 편집본(계획서)에서 평가 지표를 5장 기준(요건 입력, 과정·결과 정합성, 근거·산식 적합성, 소요 시간, 변경 대응속도)으로 통일
import docx, io, sys
from PIL import Image
SRC=sys.argv[1]; OUT=sys.argv[2]
d=docx.Document(SRC)
def setp(p, parts):
    """parts: [(text,bold)] ; 첫 run 서식 유지"""
    rs=p.runs
    for r in rs[1:]: r._r.getparent().remove(r._r)
    rs[0].text=parts[0]
    return p
def find(prefix):
    for p in d.paragraphs:
        if p.text.strip().startswith(prefix): return p
    raise KeyError(prefix)
# RQ3 : 라벨 run(굵게) + 본문 run
p=find('RQ3.'); p.runs[1].text='기존 수작업 검토 방식 및 온톨로지 없이 LLM과 앱을 연동한 방식에 대비하여 요건 입력, 과정과 결과의 정합성, 근거·산식의 적합성, 검토 소요 시간 및 변경 대응속도에 어떠한 차이가 있는가?'
for r in p.runs[2:]: r._r.getparent().remove(r._r)
# 5장 지표 문장 (내용 유지, 문장부호만 정리)
p=find('평가 지표는'); setp(p,['평가 지표는 요건 입력, 과정과 결과의 정합성, 근거·산식의 적합성, 검토 소요 시간, 변경에 따른 대응속도로 한다.'])
# 가설 : 5개 지표에 맞춤
setp(find('H1.'),['H1. 조건 B와 C는 조건 A에 비해 요건 입력이 명확하고, 검토 소요 시간과 변경 대응속도가 우수할 것이다.'])
setp(find('H2.'),['H2. 조건 C는 조건 B에 비해 설계자의 종합결론 소요 시간이 짧고, 과정과 결과의 정합성이 높을 것이다.'])
setp(find('H3.'),['H3. 조건 C는 조건 A에 비해 근거·산식의 적합성이 높고, 정량적인 검토를 기반으로 신속한 공간 산정이 가능할 것이다.'])
# 6장 마지막 문장
p=find('연구 방법은')
setp(p,['평가에서는 검토 조건(A·B·C)에 따른 요건 입력, 과정과 결과의 정합성, 근거·산식의 적합성, 검토 소요 시간 및 변경 대응속도의 차이를 확인한다.'])
# 그림 3 교체
fig=Image.open('../figures/fig_dsrm_process.png')
for rel in d.part.rels.values():
    if rel.reltype.endswith('/image'):
        im=Image.open(io.BytesIO(rel.target_part.blob))
        if abs(im.size[0]/im.size[1]-fig.size[0]/fig.size[1])<0.05 and im.size[0]>2000:
            b=io.BytesIO(); fig.save(b,'PNG'); rel.target_part._blob=b.getvalue(); print('figure replaced',rel.target_ref)
d.save(OUT)
