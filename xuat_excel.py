"""Xuất file Excel tổng quan bill đang giữ T1-T12 (Tổng quan, Bill NB, Bill TD, Data).
Cách dùng: python xuat_excel.py <file TransportVoucher.xlsx> [file_ket_qua.xlsx]
"""
import json,re,datetime,collections
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.utils import get_column_letter as L
from openpyxl.drawing.image import Image as XImg

TODAY=datetime.date.today()
E=json.load(open(os.path.join(HERE,'trang','nhan_vien.json')))
G={"Nhóm Kho Chi Nhánh - ĐMX - THỢ DienmayXanh":"Kho Chi Nhánh","Nhóm Kho Trung Tâm - TGDĐ/ĐMX/AVA - THỢ DienmayXanh":"Kho Trung Tâm","Nhóm Giao Nhận TGDĐ/ĐMX/AVA - THỢ DienmayXanh":"Giao Nhận","Nhóm Tài Xế TGDĐ/ĐMX/AVA - THỢ DienmayXanh":"Giao Nhận"}
OFF={"37652":"Mai Huỳnh Minh Tuấn","170742":"Lê Tuấn Vũ","290914":"Thạch Hoàng Diệu","196286":"Trần Ngọc Toàn"}
EX={"191470":["Trương Thái Lâm","Giao Nhận"]}
ST0=["Bill mới tạo, chờ chuyển GN","GN nhận hàng"]
# T1-T6 rows (from logistic export 01/01-30/06/2026)
single=[("02393NB2605375716",0,"37652","202605211720","2393"),("02393NB2604373569",0,"185861","202604291210","2393"),("02393NB2604373568",0,"185861","202604291207","2393"),("13322NB2604079952",0,"76080","202604241429","13322"),("02393NB2604372733",0,"185861","202604221701","2393"),("02393NB2604372013",0,"189310","202604171609","2393"),("02393NB2603370023",0,"185861","202603311908","2393"),("02393NB2603370022",0,"222013","202603311636","2393"),("03879NB2603031048",1,"136864","202603281210","3879"),("02393NB2603369181",0,"179588","202603231521","2393"),("02393NB2603369161",0,"179588","202603231323","2393"),
("02393NB2603367404",0,"185861","202603091732","2393"),("02393NB2601363867",0,"58423","202601311518","2393"),("02393NB2601363749",0,"222013","202601301931","2393"),("02393NB2601363262",0,"222013","202601271755","2393"),("02393NB2601362324",0,"234405","202601231051","2393"),("02393NB2601362258",0,"222013","202601230750","2393"),("02393NB2601361902",0,"58423","202601191722","2393"),("02393NB2601361768",0,"58423","202601190849","2393"),("06978NB2601004729",0,"212983","202601161154","6978"),("02393NB2601360892",0,"222013","202601111548","2393"),("02393NB2601360886",0,"175681","202601111051","2393"),("02393NB2601360880",0,"58423","202601101558","2393"),("02393NB2601360244",0,"222013","202601081934","2393"),("02393NB2601358940",0,"222013","202601041002","2393")]
rows=[]
def add(bill,st,uid,dt,src):
    rows.append(dict(bill=bill,st=st,uid=uid,dt=dt,src=src))
import openpyxl
import sys,os
SRC=sys.argv[1]
HERE=os.path.dirname(os.path.abspath(__file__))
seen=set()
for i,r in enumerate(openpyxl.load_workbook(SRC,read_only=True).active.iter_rows(values_only=True)):
    if i==0 or not r[0] or r[0] in seen: continue
    seen.add(r[0]); m=re.search(r'\d{3,}',str(r[4] or '')); u=m.group() if m else ''
    dt=datetime.datetime.strptime(str(r[5]).strip()[:16],'%d/%m/%Y %H:%M') if r[5] else None
    add(str(r[0]).strip(),str(r[2] or '').strip(),u,dt,str(r[6] or '').split(' - ')[0].strip())
def info(u):
    e=E['e'].get(u)
    if u in OFF: return OFF[u],"Nhân viên đã OFF"
    if u in EX: return EX[u]
    if e: return e[0],G.get(E['d'][e[2]],"Khác")
    return "","Ngoài DS nhân viên"
for r in rows:
    r['type']=re.sub(r'^\d+([A-Z]+)\d+$',r'\1',r['bill'])
    r['name'],r['dep']=info(r['uid'])
    r['days']=(TODAY-r['dt'].date()).days if r['dt'] else None
    r['late']='Trễ' if r['days'] is not None and r['days']>3 else 'Trong hạn'
    r['mo']=r['dt'].month if r['dt'] else None
print(collections.Counter(r['type'] for r in rows), len(rows))
stc=collections.Counter(r['st'] for r in rows); STS=[s for s,_ in stc.most_common()]

F='Arial'; HF=Font(name=F,bold=True,color='FFFFFF'); BF=Font(name=F); BB=Font(name=F,bold=True)
HFILL=PatternFill('solid',fgColor='1D2F8F'); TFILL=PatternFill('solid',fgColor='FFF4B3'); RED=Font(name=F,bold=True,color='D7263D')
thin=Side(style='thin',color='C9CEDF'); BD=Border(left=thin,right=thin,top=thin,bottom=thin)
CEN=Alignment(horizontal='center',vertical='center',wrap_text=True)
wb=Workbook()
# Data sheet
wd=wb.active; wd.title='Data'
hdr=['Mã bill','Loại bill','Tháng nhận','Tình trạng','User','Người đang giữ','Bộ phận','Thời gian nhận','Số ngày giữ','Cảnh báo','Nơi gửi (mã kho)']
wd.append(hdr)
for r in sorted(rows,key=lambda x:(x['dt'] or datetime.datetime.min)):
    wd.append([r['bill'],r['type'],r['mo'],r['st'],int(r['uid']) if r['uid'].isdigit() else r['uid'],r['name'],r['dep'],r['dt'],r['days'],r['late'],int(r['src']) if r['src'].isdigit() else r['src']])
N=wd.max_row
for c in wd[1]: c.font=HF;c.fill=HFILL;c.alignment=CEN
for row in wd.iter_rows(min_row=2):
    for c in row: c.font=BF
    row[7].number_format='dd/mm/yyyy hh:mm'
    if row[9].value=='Trễ': row[9].font=Font(name=F,color='D7263D')
for i,w in enumerate([20,9,10,28,9,24,18,17,11,11,14],1): wd.column_dimensions[L(i)].width=w
wd.freeze_panes='A2'; wd.auto_filter.ref=f"A1:K{N}"
R=lambda col:f"Data!${col}$2:${col}${N}"

def title(ws,t,sub):
    ws['A1']=t; ws['A1'].font=Font(name=F,bold=True,size=15,color='1D2F8F')
    ws['A2']=sub; ws['A2'].font=Font(name=F,italic=True,size=9,color='5B6283')

def style_table(ws,r0,r1,c1):
    for row in ws.iter_rows(min_row=r0,max_row=r1,min_col=1,max_col=c1):
        for c in row:
            c.border=BD
            if c.font is None or c.font.name!=F or not c.font.bold: c.font=BF
    for c in ws[r0][:c1]: c.font=HF;c.fill=HFILL;c.alignment=CEN
    for c in ws[r1][:c1]: c.font=BB;c.fill=TFILL

SUB=f"Căn cứ THỜI GIAN NHẬN của người đang giữ, năm 2026 · Nguồn: file {os.path.basename(SRC)} ({len(rows):,} bill) · Trễ = quá N+3 ngày tính đến {TODAY:%d/%m/%Y}".replace("6,306","6.306")
# Tổng quan
wo=wb.create_sheet('Tổng quan',0); title(wo,'TỔNG QUAN BILL ĐANG GIỮ THEO THÁNG (T1 → T12/2026)',SUB)
h=['Tháng','Bill NB - Treo','Bill NB - Trễ','Bill TD - Treo','Bill TD - Trễ','Bill AK - Treo','Bill AK - Trễ','Tổng treo','Tổng trễ','% trễ']
r0=4; wo.append([]); 
for i,v in enumerate(h,1): wo.cell(r0,i,v)
for m in range(1,13):
    rr=r0+m; wo.cell(rr,1,f"Tháng {m}")
    for j,(t,late) in enumerate([('NB',0),('NB',1),('TD',0),('TD',1),('AK',0),('AK',1)]):
        f=f'COUNTIFS({R("B")},"{t}",{R("C")},{m}'+(f',{R("J")},"Trễ"' if late else '')+')'
        wo.cell(rr,2+j,'='+f)
    wo.cell(rr,8,f"=B{rr}+D{rr}+F{rr}"); wo.cell(rr,9,f"=C{rr}+E{rr}+G{rr}")
    wo.cell(rr,10,f'=IF(H{rr}=0,0,I{rr}/H{rr})')
rt=r0+13; wo.cell(rt,1,'Tổng')
for c in range(2,10): wo.cell(rt,c,f"=SUM({L(c)}{r0+1}:{L(c)}{r0+12})")
wo.cell(rt,10,f'=IF(H{rt}=0,0,I{rt}/H{rt})')
style_table(wo,r0,rt,10)
for rr in range(r0+1,rt+1):
    wo.cell(rr,10).number_format='0.0%;-0.0%;-'
    for c in range(2,10): wo.cell(rr,c).number_format='#,##0;-#,##0;-'
    for c in (3,5,7,9): wo.cell(rr,c).font=Font(name=F,bold=rr==rt,color='D7263D')
wo.column_dimensions['A'].width=12
for c in range(2,11): wo.column_dimensions[L(c)].width=13
wo.row_dimensions[r0].height=32
n=rt+2
notes=["Ghi chú:",
 "• Bill NB = Nội bộ hệ thống · Bill TD = Kinh doanh ngoài (phân loại theo ký tự trong mã bill).",
 "• Bill AK (mã có 'AK') không thuộc NB/TD nên tách riêng để đối chiếu.",
 f"• Nguồn dữ liệu: file {os.path.basename(SRC)}.",
 "• Tháng không có số: không còn bill đang giữ có thời gian nhận trong tháng đó.",
 "• Số liệu là công thức COUNTIFS lấy từ sheet Data."]
for i,t in enumerate(notes): c=wo.cell(n+i,1,t); c.font=Font(name=F,bold=i==0,size=9,color='5B6283')
try:
    img=XImg(os.path.join(HERE,'logo.png')); img.width,img.height=60,40; img.anchor='A1'; wo['B1']=wo['A1'].value; wo['B1'].font=Font(name=F,bold=True,size=15,color='1D2F8F'); wo['A1']=None; wo['B2']=wo['A2'].value; wo['B2'].font=Font(name=F,italic=True,size=9,color='5B6283'); wo['A2']=None; wo.row_dimensions[1].height=32; wo.add_image(img)
except Exception as e: print('logo',e)

def type_sheet(name,t,label):
    ws=wb.create_sheet(name); title(ws,f'BILL {t} – {label.upper()} · TRẠNG THÁI THEO THÁNG',SUB)
    r0=4
    STS=[x for x,_ in collections.Counter(r['st'] for r in rows if r['type']==t).most_common()]
    hh=['Tháng']+STS+['Tổng treo','Trễ','Trong hạn','% trễ']
    for i,v in enumerate(hh,1): ws.cell(r0,i,v)
    nS=len(STS)
    for m in range(1,13):
        rr=r0+m; ws.cell(rr,1,f"Tháng {m}")
        for j,s in enumerate(STS):
            ws.cell(rr,2+j,f'=COUNTIFS({R("B")},"{t}",{R("C")},{m},{R("D")},"{s}")')
        ct=2+nS
        ws.cell(rr,ct,f"=SUM(B{rr}:{L(ct-1)}{rr})")
        ws.cell(rr,ct+1,f'=COUNTIFS({R("B")},"{t}",{R("C")},{m},{R("J")},"Trễ")')
        ws.cell(rr,ct+2,f"={L(ct)}{rr}-{L(ct+1)}{rr}")
        ws.cell(rr,ct+3,f"=IF({L(ct)}{rr}=0,0,{L(ct+1)}{rr}/{L(ct)}{rr})")
    rt=r0+13; ws.cell(rt,1,'Tổng'); ct=2+nS
    for c in range(2,ct+3): ws.cell(rt,c,f"=SUM({L(c)}{r0+1}:{L(c)}{r0+12})")
    ws.cell(rt,ct+3,f"=IF({L(ct)}{rt}=0,0,{L(ct+1)}{rt}/{L(ct)}{rt})")
    style_table(ws,r0,rt,ct+3)
    for rr in range(r0+1,rt+1):
        for c in range(2,ct+3): ws.cell(rr,c).number_format='#,##0;-#,##0;-'
        ws.cell(rr,ct+3).number_format='0.0%;-0.0%;-'
        ws.cell(rr,ct+1).font=Font(name=F,bold=rr==rt,color='D7263D')
    ws.row_dimensions[r0].height=45; ws.column_dimensions['A'].width=12
    for c in range(2,ct+4): ws.column_dimensions[L(c)].width=13
    # by department
    d0=rt+3; ws.cell(d0-1,1,'Theo bộ phận đang giữ').font=Font(name=F,bold=True,size=12,color='1D2F8F')
    deps=["Kho Chi Nhánh","Kho Trung Tâm","Giao Nhận","Khác","Nhân viên đã OFF","Ngoài DS nhân viên"]
    for i,v in enumerate(['Bộ phận','Treo','Trễ','Trong hạn','% trễ'],1): ws.cell(d0,i,v)
    for k,dname in enumerate(deps,1):
        rr=d0+k; ws.cell(rr,1,dname)
        ws.cell(rr,2,f'=COUNTIFS({R("B")},"{t}",{R("G")},A{rr})')
        ws.cell(rr,3,f'=COUNTIFS({R("B")},"{t}",{R("G")},A{rr},{R("J")},"Trễ")')
        ws.cell(rr,4,f"=B{rr}-C{rr}"); ws.cell(rr,5,f"=IF(B{rr}=0,0,C{rr}/B{rr})")
    dt=d0+len(deps)+1; ws.cell(dt,1,'Tổng')
    for c in (2,3,4): ws.cell(dt,c,f"=SUM({L(c)}{d0+1}:{L(c)}{dt-1})")
    ws.cell(dt,5,f"=IF(B{dt}=0,0,C{dt}/B{dt})")
    style_table(ws,d0,dt,5)
    for rr in range(d0+1,dt+1):
        for c in (2,3,4): ws.cell(rr,c).number_format='#,##0;-#,##0;-'
        ws.cell(rr,5).number_format='0.0%;-0.0%;-'; ws.cell(rr,3).font=Font(name=F,bold=rr==dt,color='D7263D')
    ws.column_dimensions['A'].width=20
    ws.freeze_panes='B5'
type_sheet('Bill NB - Nội bộ','NB','Nội bộ hệ thống')
type_sheet('Bill TD - KD Ngoài','TD','Kinh doanh ngoài')
wb.move_sheet('Data',offset=len(wb.sheetnames)-1-wb.sheetnames.index('Data'))
wb.save(sys.argv[2] if len(sys.argv)>2 else 'Bao cao bill dang giu BD T1-T12.xlsx')
