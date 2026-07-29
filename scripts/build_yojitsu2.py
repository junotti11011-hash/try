# -*- coding: utf-8 -*-
"""FY2027 予実管理 本体シート + Summary"""
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.chart import BarChart, LineChart, Reference

L = json.load(open('output/_layout.json'))
ASM, OTHR = L['asm'], L['othr']
PF, PL_, PT, VT = L['pipe_first'], L['pipe_last'], L['pipe_total_row'], L['v_total_row']
VF, VL = 5, VT - 1
VF, VL = 5, VT-1
COMPANIES = L['companies']
MON = ['4月','5月','6月','7月','8月','9月','10月','11月','12月','1月','2月','3月']
ACT_N = 2

FONT='Arial'; NAVY='1F3864'; BLUE='0000FF'; GREEN='008000'; GREY='808080'; RED='C00000'
FILL_H  = PatternFill('solid', fgColor='1F3864')
FILL_S  = PatternFill('solid', fgColor='D9E2F3')
FILL_T  = PatternFill('solid', fgColor='F2F2F2')
FILL_K  = PatternFill('solid', fgColor='FFF2CC')
FILL_AC = PatternFill('solid', fgColor='E2EFDA')
NUM='#,##0;(#,##0);-'; PCT='0.0%;(0.0%);-'
THIN=Side('thin', color='D0D0D0'); MED=Side('medium', color='1F3864')

def f(sz=10,b=False,color='000000',it=False):
    return Font(name=FONT,size=sz,bold=b,color=color,italic=it)
def put(ws,r,c,v,*,font=None,fmt=None,fill=None,align=None,border=None,wrap=False):
    cell=ws.cell(row=r,column=c,value=v)
    cell.font=font or f()
    if fmt: cell.number_format=fmt
    if fill: cell.fill=fill
    if align: cell.alignment=Alignment(horizontal=align,vertical='center',wrap_text=wrap)
    elif wrap: cell.alignment=Alignment(vertical='center',wrap_text=True)
    if border: cell.border=border
    return cell

wb = openpyxl.load_workbook('output/_stage1.xlsx')
ws = wb.create_sheet('予実管理')
ws.sheet_view.showGridLines = False

MC = list(range(4,16))              # D..O = 4月..3月
COL_ADJ, COL_TOT = 16, 17           # P=決算整理, Q=合計

put(ws,1,1,'CATALIST FY2027 予実管理（2026年4月〜2027年3月）',font=f(16,True,NAVY))
put(ws,2,1,'単位: 円 / 売上パイプライン Jul-26 revision / 外注費 2026-07-06 出力 / 4月・5月は実績反映、6月以降は計画',font=f(9,color=GREY))

# --- 区分行 ---
put(ws,3,3,'区分',font=f(9,True,GREY),align='right')
for i,c in enumerate(MC):
    lab = '実績' if i < ACT_N else '計画'
    put(ws,3,c,lab,font=f(9,True,GREEN if i<ACT_N else GREY),align='center',
        fill=FILL_AC if i<ACT_N else None)

# --- ヘッダ ---
HDR=[None,'勘定科目','補助科目']+MON+['決算整理','合計']
for j,h in enumerate(HDR):
    put(ws,4,1+j,h if h else '',font=f(10,True,'FFFFFF'),fill=FILL_H,align='center',
        border=Border(top=MED,bottom=MED))
ws.freeze_panes='D5'

def section(r,label):
    for c in range(1,COL_TOT+1):
        ws.cell(r,c).fill=FILL_S
    put(ws,r,1,label,font=f(11,True,NAVY),fill=FILL_S)
    return r+1

def total_col(r,bold=True):
    put(ws,r,COL_TOT,f'=SUM(D{r}:P{r})',font=f(10,bold),fmt=NUM)

def rowline(r,label_col,label,formula_fn,*,font=None,fill=None,top=False,fmt=NUM):
    put(ws,r,label_col,label,font=font or f(10),fill=fill)
    for c in MC+[COL_ADJ]:
        put(ws,r,c,formula_fn(c),font=font or f(10),fmt=fmt,fill=fill,
            border=Border(top=MED) if top else None)
    put(ws,r,COL_TOT,f'=SUM(D{r}:P{r})',font=font or f(10,True),fmt=fmt,fill=fill,
        border=Border(top=MED) if top else None)
    if fill:
        for c in (1,2,3):
            ws.cell(r,c).fill=fill
    if top:
        for c in range(1,COL_TOT+1):
            ws.cell(r,c).border=Border(top=MED)
    return r+1

# =============== 売上高 ===============
r = section(5,'売上高')
rev_parent = r; r += 1
rev_first = r
for co in COMPANIES:
    put(ws,r,3,co,font=f(10))
    for i,c in enumerate(MC):
        put(ws,r,c,f"=SUMIF('売上明細'!$A${PF}:$A${PL_},$C{r},'売上明細'!{CL(7+i)}${PF}:{CL(7+i)}${PL_})",
            font=f(10,color=GREEN),fmt=NUM)
    put(ws,r,COL_ADJ,0,font=f(10,color=BLUE),fmt=NUM)
    total_col(r,bold=False)
    r += 1
rev_last = r-1
put(ws,rev_parent,2,'売上高',font=f(10,True))
for c in MC+[COL_ADJ]:
    put(ws,rev_parent,c,f'=SUM({CL(c)}{rev_first}:{CL(c)}{rev_last})',font=f(10,True),fmt=NUM)
total_col(rev_parent)

# =============== 売上原価 ===============
r = section(r,'売上原価')
cogs_parent = r
put(ws,r,2,'業務委託料（当期仕入高）',font=f(10,True))
for c in MC+[COL_ADJ]:
    put(ws,r,c,f"='前提・注記'!$B${OTHR['売上原価（当期仕入高）月次']}",font=f(10,True,GREEN),fmt=NUM)
total_col(r); r += 1

gp = r
rowline(r,1,'売上総利益',lambda c: f'={CL(c)}{rev_parent}-{CL(c)}{cogs_parent}',
        font=f(10,True,NAVY),fill=FILL_T,top=True)
r += 1

# =============== 販管費 ===============
r = section(r,'販売費及び一般管理費')
sga_rows = []

# 業務委託料（外注） ─ 外注費明細から
gyomu = r
put(ws,r,2,'業務委託料（外注）',font=f(10,True))
for i,c in enumerate(MC):
    put(ws,r,c,f"='外注費明細'!{CL(3+i)}{VT}",font=f(10,True,GREEN),fmt=NUM)
put(ws,r,COL_ADJ,0,font=f(10,color=BLUE),fmt=NUM)
total_col(r); sga_rows.append(r); r += 1
for kbn in ('法人','個人'):
    put(ws,r,3,f'うち {kbn}',font=f(9,it=True))
    for i,c in enumerate(MC):
        put(ws,r,c,f"=SUMIF('外注費明細'!$B${VF}:$B${VL},\"{kbn}\",'外注費明細'!{CL(3+i)}${VF}:{CL(3+i)}${VL})",
            font=f(9,color=GREEN,it=True),fmt=NUM)
    put(ws,r,COL_ADJ,0,font=f(9,color=BLUE,it=True),fmt=NUM)
    put(ws,r,COL_TOT,f'=SUM(D{r}:P{r})',font=f(9,it=True),fmt=NUM)
    r += 1

for name in ['役員報酬','給料賃金','退職給与','法定福利費','その他人件費相当費用','広告宣伝費',
             '接待交際費','旅費交通費','通信費','水道光熱費','備品・消耗品費','車両費','地代家賃',
             '租税公課','支払手数料','支払報酬','会議費','新聞図書費','雑費','諸会費']:
    put(ws,r,2,name,font=f(10))
    for c in MC+[COL_ADJ]:
        put(ws,r,c,f"='前提・注記'!$B${ASM[name]}",font=f(10,color=GREEN),fmt=NUM)
    total_col(r,bold=False); sga_rows.append(r); r += 1

sga_total = r
put(ws,r,1,'販売費及び一般管理費合計',font=f(10,True,NAVY),fill=FILL_T)
expr = lambda c: '=' + '+'.join(f'{CL(c)}{x}' for x in sga_rows)
for c in MC+[COL_ADJ]:
    put(ws,r,c,expr(c),font=f(10,True,NAVY),fmt=NUM,fill=FILL_T,border=Border(top=MED))
put(ws,r,COL_TOT,f'=SUM(D{r}:P{r})',font=f(10,True,NAVY),fmt=NUM,fill=FILL_T,border=Border(top=MED))
for c in range(1,COL_TOT+1):
    ws.cell(r,c).fill=FILL_T; ws.cell(r,c).border=Border(top=MED)
r += 1

op = r
rowline(r,1,'営業利益',lambda c: f'={CL(c)}{gp}-{CL(c)}{sga_total}',
        font=f(11,True,NAVY),fill=FILL_K,top=True)
r += 1

# =============== 営業外 ===============
r = section(r,'営業外収益')
put(ws,r,2,'受取利息',font=f(10))
for c in MC+[COL_ADJ]:
    put(ws,r,c,f"='前提・注記'!$B${OTHR['受取利息 月次']}",font=f(10,color=GREEN),fmt=NUM)
total_col(r,bold=False); nonop_i=r; r += 1
noi_tot = r
rowline(r,1,'営業外収益合計',lambda c: f'={CL(c)}{nonop_i}',font=f(10,True),fill=FILL_T); r += 1

r = section(r,'営業外費用')
put(ws,r,2,'支払利息',font=f(10))
for c in MC+[COL_ADJ]:
    put(ws,r,c,f"='前提・注記'!$B${OTHR['支払利息 月次']}",font=f(10,color=GREEN),fmt=NUM)
total_col(r,bold=False); nonop_e=r; r += 1
noe_tot = r
rowline(r,1,'営業外費用合計',lambda c: f'={CL(c)}{nonop_e}',font=f(10,True),fill=FILL_T); r += 1

ord_p = r
rowline(r,1,'経常利益',lambda c: f'={CL(c)}{op}+{CL(c)}{noi_tot}-{CL(c)}{noe_tot}',
        font=f(11,True,NAVY),fill=FILL_K,top=True); r += 1

r = section(r,'特別損益')
sp_i = r
rowline(r,1,'特別利益合計',lambda c: 0,font=f(10,True),fill=FILL_T); r += 1
sp_e = r
rowline(r,1,'特別損失合計',lambda c: 0,font=f(10,True),fill=FILL_T); r += 1

pre = r
rowline(r,1,'税引前当期純利益',lambda c: f'={CL(c)}{ord_p}+{CL(c)}{sp_i}-{CL(c)}{sp_e}',
        font=f(10,True,NAVY),fill=FILL_T,top=True); r += 1
put(ws,r,2,'法人税等',font=f(10))
for c in MC+[COL_ADJ]:
    put(ws,r,c,f"='前提・注記'!$B${OTHR['法人税等 月次']}",font=f(10,color=GREEN),fmt=NUM)
total_col(r,bold=False); tax=r; r += 1
ni = r
rowline(r,1,'当期純利益',lambda c: f'={CL(c)}{pre}-{CL(c)}{tax}',
        font=f(11,True,NAVY),fill=FILL_K,top=True); r += 2

# =============== 参考指標 ===============
r = section(r,'参考指標')
gpm = r
put(ws,r,1,'売上総利益率',font=f(10))
for c in MC+[COL_ADJ,COL_TOT]:
    put(ws,r,c,f'=IF({CL(c)}{rev_parent}=0,"",{CL(c)}{gp}/{CL(c)}{rev_parent})',font=f(10),fmt=PCT)
r += 1
put(ws,r,1,'営業利益率',font=f(10))
for c in MC+[COL_ADJ,COL_TOT]:
    put(ws,r,c,f'=IF({CL(c)}{rev_parent}=0,"",{CL(c)}{op}/{CL(c)}{rev_parent})',font=f(10),fmt=PCT)
r += 1
cum_op = r
put(ws,r,1,'営業利益 累計',font=f(10))
for i,c in enumerate(MC):
    put(ws,r,c, f'={CL(c)}{op}' if i==0 else f'={CL(c-1)}{r}+{CL(c)}{op}',font=f(10),fmt=NUM)
r += 1
cash = r
put(ws,r,1,'現預金残高（簡易試算）',font=f(10,True))
for i,c in enumerate(MC):
    prev = f"'前提・注記'!$B${OTHR['期首現預金残高']}" if i==0 else f'{CL(c-1)}{r}'
    put(ws,r,c,f'={prev}+{CL(c)}{ni}',font=f(10,True,GREEN if i==0 else '000000'),fmt=NUM)
put(ws,r,COL_TOT,f'={CL(15)}{r}',font=f(10,True),fmt=NUM)
r += 1

ws.column_dimensions['A'].width=26
ws.column_dimensions['B'].width=24
ws.column_dimensions['C'].width=28
for c in MC+[COL_ADJ,COL_TOT]:
    ws.column_dimensions[CL(c)].width=14

json.dump(dict(rev=rev_parent,cogs=cogs_parent,gp=gp,sga=sga_total,op=op,ordp=ord_p,
               ni=ni,cash=cash,cum_op=cum_op,gyomu=gyomu,last=r),
          open('output/_pl.json','w'))
wb.save('output/_stage2.xlsx')
print('stage2 ok: 予実管理 rows 1..%d' % r)
