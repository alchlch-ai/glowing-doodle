from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
import os
LOGO=os.environ.get('LOGO',os.path.join(os.path.dirname(os.path.abspath(__file__)),'ega_logo.png'))
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
F='맑은 고딕'
DATE='2026년 12월 17일 (목요일)'
ITEMS=[
("공사현장 확인 및 점검",[
"공정현황 확인: 전체 누계 공정률 및 토목 착수 현황 확인 (11/23 기준 전체 0.70%, 토목 0.00%)",
"PHC 파일 항타 진행 현황 확인 (#1~3구간 본항타, 11/30 주간 계획 공삭공 390/1,057본)",
"제1회 기성검사(11/24~25) 후속 조치 및 차기 기성 계획 확인",
"지하구조물 완료 절대준수일(2027.08.27) 대비 토목 공정 계획 확인",
]),
("토목공사 관련",[
"토공 및 가시설 시공계획서 승인 여부, 흙막이(C.I.P+SGR, STRUT·RAKER) 착수 준비 확인",
"사토 반출 확인: 12/12 반출 예정분 실적 및 사토장 확정 여부 확인 (주간 보고 12/21, 검토의견 비고 2027.01로 일정이 서로 달라 일정 정리 요청)",
"설계도서 검토의견(2차, 7건) 후속 조치 확인: CAP BEAM 상세도(C-617), 복공계획 GATE2 변경(C-637, 북측 GATE3 12월 폐쇄), 투수기층 재료(C-404), 사토장 거리, 세륜시설 자동식(C-114), 콘크리트 빗물받이·출입구 배수 트렌치(C-203)",
"복공판 설치 시 PHC 파일과 간섭 여부 확인 및 조정 결과 확인",
"계측관리계획서 승인 및 굴착 전 초기치 측정 계획 확인 (지중경사계·지하수위계 각 8개소, 변형률계 17개소, 지표침하계 8개소, 건물경사계·균열측정계 각 5개소)",
]),
("안전관리",[
"복공판 위 장비 운행 및 항타기 운행 시 신호수 배치 확인",
"최초 위험성평가 및 반입 장비 작업계획서 작성·이행 확인",
"굴착면 주변 상재하중(13.0 kN/m²) 초과 자재 적치 및 대형 장비 근접 작업 금지 지도",
"보온 양생 구간 질식·일산화탄소 중독 예방(가스 측정, 환기, 출입 통제) 및 화재 예방(소화기 비치, 열풍기 주변 가연물 관리)",
]),
("품질관리",[
"동절기 레미콘 배합설계 28일 강도 확인 결과 검토",
"동계 콘크리트 품질관리 철저: 타설 온도(5~20℃), 보온 양생, 압축강도 5 MPa 확보 전 동결 방지, 양생 온도 기록(하루 2회 이상)",
"파일 시멘트 페이스트 시험 결과 확인",
"동결토 되메우기·성토 금지 및 다짐 전 동결층 제거",
]),
("환경관리",[
"항타 작업 소음·진동 기준치 준수 (인접 화서주공3단지 등 민원 대비)",
"비산먼지 억제, 세륜시설(자동식) 설치·운영 및 동파 방지",
"사토 운반 차량 적재함 덮개 및 도로 오염 관리",
"폐콘크리트 등 건설폐기물 분리 보관 및 적법 반출 확인",
]),
("계절별 유의사항 (동절기)",[
"한중콘크리트 적용(일평균 기온 4℃ 이하) 및 승인된 동절기 시공계획서 준수",
"결빙 예상 구간(통로, 경사로, 복공판) 제설 및 결빙 방지(모래, 제설제 살포)",
"배수로·집수정·침사지 결빙 및 세륜시설·가설 급수관 동파 점검",
"한파 시 작업 중지 기준 운영, 근로자 한랭 질환 예방(휴게 시설, 방한 장구)",
"해빙기(2~3월) 대비 지반 및 흙막이 변위 관찰 계획 수립",
]),
("연휴 기간 현장관리 유의사항 (성탄절 12/25~27, 신정 1/1~3)",[
"대상 연휴: 성탄절 12/25(금)~12/27(일), 신정 1/1(금)~1/3(일) 각 3일 연휴 (2027년 설은 2월 초로 이번 기간에 해당 없음)",
"연휴 전 합동 점검: 연휴 전 마지막 작업일(12/24, 12/31)에 시공사·건설사업관리단 합동으로 가설 시설, 전기, 화기, 굴착부 일제 점검",
"비상연락망 정비: 연휴 중 당직자 지정(현장대리인, 안전관리자, 건설사업관리단), 비상연락망과 비상 출동 체계를 게시하고 발주처에 보고",
"동파·화재 예방: 가설 급수관·세륜시설 퇴수, 보온 양생 열풍기 등 화기 사용 최소화 및 무인 가동 금지, 소화기 비치, 사용하지 않는 전원 차단",
"가설 시설 관리: 복공판 고정 상태, 가설울타리 강풍 대비 결속, 결빙 예상 구간(통로, 경사로, 복공판) 사전 제설제 비치",
"흙막이·계측 관리: 굴착부가 있을 경우 연휴 전후 계측 실시, 연휴 중 순찰 시 흙막이 변위·지반 침하·배수 상태 육안 확인",
"출입 통제: 출입문 시건, 굴착부·개구부 추락 방지 덮개와 안전난간 확인, 장비 키 회수 및 장비 정위치 주차, 자재 도난 방지",
"콘크리트 타설 조정: 연휴 직전 타설은 피하고, 불가피한 경우 양생 온도 관리 인원 배치 및 온도 기록 유지",
"연휴 후 작업 재개: 재개 전 현장 일제 점검(동결·결빙, 흙막이, 전기, 장비) 후 작업 착수, 근로자 특별 안전교육(동절기 위험요인, 질식·추락 예방) 실시",
]),
("기타사항",[
"설계도서 검토 결과 후속 조치: 설계변경 반영 현황(도면, 내역서) 제출 요청",
"혹한기 대비 현장 관리 철저",
"2027년 1월 중 차기 기술지원 방문 예정",
]),
]
BLANK=os.environ.get('BLANK')=='1'
OUT=os.environ.get('OUT','/mnt/project-files/journals/2026-12-17_수원화서_업무일지.docx')
if BLANK:
    DATE='        년      월      일 (     요일)'
    ITEMS=[(t,['','']) for t in ['공사현장 확인 및 점검','토목공사 관련','안전관리','품질관리','환경관리','계절별 유의사항 (    철)','연휴 기간 현장관리 유의사항','기타사항']]
def rf(run,size=10.5,bold=False):
    run.font.name=F; run.font.size=Pt(size); run.bold=bold
    rpr=run._element.get_or_add_rPr(); r=rpr.find(qn('w:rFonts'))
    if r is None: r=OxmlElement('w:rFonts'); rpr.insert(0,r)
    for a in ('w:ascii','w:hAnsi','w:eastAsia','w:cs'): r.set(qn(a),F)
def para(cell_or_doc,text,size=10.5,bold=False,align=None,first=False,indent=0,after=2):
    p=cell_or_doc.paragraphs[0] if first else cell_or_doc.add_paragraph()
    if text: rf(p.add_run(text),size,bold)
    if align is not None: p.alignment=align
    pf=p.paragraph_format; pf.space_after=Pt(after); pf.space_before=Pt(0); pf.line_spacing=1.15
    if indent: pf.left_indent=Cm(indent); pf.first_line_indent=Cm(-0.4)
    return p
def borders(tbl,inside=True):
    tblPr=tbl._tbl.tblPr; b=OxmlElement('w:tblBorders')
    for e in ('top','left','bottom','right')+(('insideH','insideV') if inside else ()):
        el=OxmlElement('w:'+e); el.set(qn('w:val'),'single'); el.set(qn('w:sz'),'8'); el.set(qn('w:color'),'000000'); b.append(el)
    tblPr.append(b)
def fix(tbl,ws):
    tbl.autofit=False
    tblPr=tbl._tbl.tblPr
    lay=OxmlElement('w:tblLayout'); lay.set(qn('w:type'),'fixed'); tblPr.append(lay)
    for gc,w in zip(tbl._tbl.tblGrid.findall(qn('w:gridCol')),ws): gc.set(qn('w:w'),str(int(w.twips)))
    for row in tbl.rows:
        for tc in row._tr.tc_lst:
            pass
def cb(cell,**sides):
    tcPr=cell._tc.get_or_add_tcPr(); b=OxmlElement('w:tcBorders')
    for k,v in sides.items():
        el=OxmlElement('w:'+k); el.set(qn('w:val'),v); el.set(qn('w:sz'),'8'); el.set(qn('w:color'),'000000'); b.append(el)
    tcPr.append(b)
d=Document()
st=d.styles['Normal']; st.font.name=F; st.font.size=Pt(10.5)
st.element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),F)
s=d.sections[0]; s.page_width=Cm(21); s.page_height=Cm(29.7)
s.left_margin=s.right_margin=Cm(1.8); s.top_margin=Cm(1.5); s.bottom_margin=Cm(1.5)
para(d,'<"갑"지>',10,align=WD_ALIGN_PARAGRAPH.RIGHT)
W=Cm(17.4)
# header table: 4 rows x 3 cols (title | label | value)
t=d.add_table(rows=4,cols=3); borders(t); t.alignment=WD_TABLE_ALIGNMENT.CENTER
widths=[Cm(11.2),Cm(2.2),Cm(4.0)]
for row in t.rows:
    row.height=Cm(1.0)
    for i,c in enumerate(row.cells): c.width=widths[i]; c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
fix(t,widths)
a=t.cell(0,0).merge(t.cell(3,0))
lp=a.paragraphs[0]; lp.paragraph_format.space_after=Pt(6)
lp.add_run().add_picture(LOGO,height=Cm(1.15))
lp.paragraph_format.tab_stops.add_tab_stop(Cm(10.9),WD_TAB_ALIGNMENT.RIGHT)
rf(lp.add_run('\t'+DATE),11)
lp.paragraph_format.space_after=Pt(18)
para(a,'(토목)분야 기술지원 건설사업관리 업무일지',15,bold=True,align=WD_ALIGN_PARAGRAPH.CENTER,after=24)
h=t.cell(0,1).merge(t.cell(0,2)); para(h,'작   성   자',11,align=WD_ALIGN_PARAGRAPH.CENTER,first=True,after=0)
for i,(k,v) in enumerate([('직 책','토목수석'),('성 명','이 광 춘'),('서 명','')],start=1):
    para(t.cell(i,1),k,10.5,align=WD_ALIGN_PARAGRAPH.CENTER,first=True,after=0)
    para(t.cell(i,2),v,11,align=WD_ALIGN_PARAGRAPH.CENTER,first=True,after=0)
# body table
b=d.add_table(rows=3,cols=2); borders(b); b.alignment=WD_TABLE_ALIGNMENT.CENTER
bw=[Cm(3.0),Cm(14.4)]
for row in b.rows:
    for i,c in enumerate(row.cells): c.width=bw[i]
fix(b,bw)
top=b.cell(0,0).merge(b.cell(0,1))
para(top,'',4,first=True,after=0)
para(top,'○ 공 사 명 :   수원화서 창업지원주택 건설공사',11,after=4)
para(top,'○ 확 인 자 :   책임 건설사업관리기술인          최  달  업',11,after=4)
para(b.cell(1,0),'시간대별',11,align=WD_ALIGN_PARAGRAPH.CENTER,first=True,after=0)
para(b.cell(1,1),'업   무   내   용 (6하 원칙에 의거)',11,bold=True,align=WD_ALIGN_PARAGRAPH.CENTER,first=True,after=0)
for c in b.rows[1].cells: c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
body=b.cell(2,1); para(b.cell(2,0),'',10,first=True)
first=True
for n,(title,lines) in enumerate(ITEMS,1):
    para(body,f'{n}. {title}',11,bold=True,first=first,after=2); first=False
    body.paragraphs[-1].paragraph_format.space_before=Pt(0 if n==1 else 6)
    for l in lines: para(body,'- '+l,10,indent=0.8,after=1)
d.save(OUT)
if BLANK: raise SystemExit
# markdown
md=['![(주)이가에이씨엠건축사사무소](../templates/ega_logo.png)','','# (토목)분야 기술지원 건설사업관리 업무일지','','<"갑"지>','',f'| 일자 | {DATE} |','| --- | --- |',
'| 작성자 직책 | 토목수석 |','| 작성자 성명 | 이광춘 |','| 작성자 서명 | |','| 공사명 | 수원화서 창업지원주택 건설공사 |','| 확인자 | 책임 건설사업관리기술인 최달업 |','','## 업무 내용 (6하 원칙에 의거)','']
for n,(title,lines) in enumerate(ITEMS,1):
    md.append(f'### {n}. {title}'); md.append('')
    md+=['- '+l for l in lines]; md.append('')
open('/home/user/glowing-doodle/journals/2026-12-17_수원화서.md','w').write('\n'.join(md))
