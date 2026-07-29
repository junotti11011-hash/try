# -*- coding: utf-8 -*-
"""Summary シート + シート順整理"""
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.chart import BarChart, LineChart, Reference, Series

L=json.load(open('output/_layout.json')); P=json.load(open('output/_pl.json'))
PF,PL_,PT = L['pipe_first'],L['pipe_last'],L['pipe_total_row']
MON=['4月','5月','6月','7月','8月','9月','10月','11月','12月','1月','2月','3月']; ACT_N=2
FONT='Arial'; NAVY='1F3864'; GREEN='008000'; GREY='808080'
FILL_H=PatternFill('solid',fgColor='1F3864'); FILL_T=PatternFill('solid',fgColor='F2F2F2')
FILL_K=PatternFill('solid',fgColor='FFF2CC'); FILL_AC=PatternFill('solid',fgColor='E2EFDA')
NUM='#,##0;(#,##0);-'; PCT='0.0%;(0.0%);-'; MED=Side('medium',color='1F3864')
def f(sz=10,b=False,color='000000',it=False): return Font(name=FONT,size=sz,bold=b,color=color,italic=it)
def put(ws,r,c,v,*,font=None,fmt=None,fill=None,align=None,border=None,wrap=False):
    cell=ws.cell(row=r,column=c,value=v); cell.font=font or f()
    if fmt: cell.number_format=fmt
    if fill: cell.fill=fill
    if align: cell.alignment=Alignment(horizontal=align,vertical='center',wrap_text=wrap)
    elif wrap: cell.alignment=Alignment(vertical='center',wrap_text=True)
    if border: cell.border=border
    return cell

wb=openpyxl.load_workbook('output/_stage2.xlsx')
ws=wb.create_sheet('Summary'); ws.sheet_view.showGridLines=False
Y='予実管理'; S='売上明細'

put(ws,1,1,'CATALIST FY2027 予実管理 ─ サマリー',font=f(18,True,NAVY))
put(ws,2,1,'2026年4月〜2027年3月 / 売上パイプライン Jul-26 revision / 外注費実績 2026-07-06 出力',font=f(10,color=GREY))

# ---------- 通期サマリ（3シナリオ） ----------
put(ws,4,1,'■ 通期サマリ（3シナリオ）',font=f(12,True,NAVY))
CASES=['パイプライン総額','確度加重','契約締結のみ']
put(ws,5,1,'項目',font=f(10,True,'FFFFFF'),fill=FILL_H,align='center',border=Border(top=MED,bottom=MED))
for j,c in enumerate(CASES):
    put(ws,5,2+j,c,font=f(10,True,'FFFFFF'),fill=FILL_H,align='center',border=Border(top=MED,bottom=MED))
put(ws,5,5,'補足',font=f(10,True,'FFFFFF'),fill=FILL_H,align='center',border=Border(top=MED,bottom=MED))

rev_e = [f"='{Y}'!Q{P['rev']}",
         f"='{S}'!T{PT}",
         f"=SUMIF('{S}'!$E${PF}:$E${PL_},\"契約締結\",'{S}'!$S${PF}:$S${PL_})"]
rows=[('売上高',rev_e,NUM,'確度掛け目なし / normalized 準拠の加重 / 確度100%案件のみ'),
      ('売上原価',[f"='{Y}'!Q{P['cogs']}"]*3,NUM,'FY2027 データ未受領のため 0（注記6）'),
      ('売上総利益',None,NUM,'売上高 − 売上原価'),
      ('販売費及び一般管理費',[f"='{Y}'!Q{P['sga']}"]*3,NUM,'外注費は実績+据置き、他は FY2026 run-rate'),
      ('営業利益',None,NUM,'売上総利益 − 販管費'),
      ('営業利益率',None,PCT,''),
      ('期末現預金残高（簡易）',None,NUM,'期首 74,850,620 + 当期純利益累計')]
r=6; ref={}
for name,exprs,fmt,note in rows:
    bold = name in ('営業利益','売上総利益')
    fill = FILL_K if name=='営業利益' else (FILL_T if bold else None)
    put(ws,r,1,name,font=f(10,True) if bold else f(10),fill=fill)
    for j in range(3):
        col=CL(2+j)
        if name=='売上総利益':   e=f'={col}{ref["売上高"]}-{col}{ref["売上原価"]}'
        elif name=='営業利益':   e=f'={col}{ref["売上総利益"]}-{col}{ref["販売費及び一般管理費"]}'
        elif name=='営業利益率': e=f'=IF({col}{ref["売上高"]}=0,"",{col}{ref["営業利益"]}/{col}{ref["売上高"]})'
        elif name.startswith('期末現預金'):
            e=f"='前提・注記'!$B${L['othr']['期首現預金残高']}+{col}{ref['営業利益']}"
        else: e=exprs[j]
        put(ws,r,2+j,e,font=f(10,True) if bold else f(10),fmt=fmt,fill=fill)
    put(ws,r,5,note,font=f(9,color=GREY))
    ref[name]=r; r+=1

# ---------- 月次推移 ----------
r+=1
put(ws,r,1,'■ 月次推移（パイプライン総額ベース）',font=f(12,True,NAVY)); r+=1
hdr_row=r
put(ws,r,1,'項目',font=f(10,True,'FFFFFF'),fill=FILL_H,align='center',border=Border(top=MED,bottom=MED))
for i,m in enumerate(MON):
    put(ws,r,2+i,m,font=f(10,True,'FFFFFF'),fill=FILL_H,align='center',border=Border(top=MED,bottom=MED))
put(ws,r,14,'通期',font=f(10,True,'FFFFFF'),fill=FILL_H,align='center',border=Border(top=MED,bottom=MED))
r+=1
put(ws,r,1,'区分',font=f(9,True,GREY),align='right')
for i in range(12):
    lab='実績' if i<ACT_N else '計画'
    put(ws,r,2+i,lab,font=f(9,True,GREEN if i<ACT_N else GREY),align='center',
        fill=FILL_AC if i<ACT_N else None)
r+=1

def mrow(label,fn,*,fmt=NUM,bold=False,fill=None,total=None):
    global r
    put(ws,r,1,label,font=f(10,bold),fill=fill)
    for i in range(12):
        put(ws,r,2+i,fn(i),font=f(10,bold),fmt=fmt,fill=fill)
    put(ws,r,14,total or f'=SUM(B{r}:M{r})',font=f(10,True),fmt=fmt,fill=fill)
    if fill:
        for c in range(1,15): ws.cell(r,c).fill=fill
    out=r; r+=1; return out

m_tot = mrow('売上高（パイプライン総額）',lambda i: f"='{Y}'!{CL(4+i)}{P['rev']}",bold=True)
m_wt  = mrow('売上高（確度加重）',
             lambda i: f"=SUMPRODUCT('{S}'!$F${PF}:$F${PL_},'{S}'!{CL(7+i)}${PF}:{CL(7+i)}${PL_})")
m_ct  = mrow('売上高（契約締結のみ）',
             lambda i: f"=SUMIF('{S}'!$E${PF}:$E${PL_},\"契約締結\",'{S}'!{CL(7+i)}${PF}:{CL(7+i)}${PL_})")
m_out = mrow('うち 外注費（業務委託料）',lambda i: f"='{Y}'!{CL(4+i)}{P['gyomu']}")
m_sga = mrow('販売費及び一般管理費',lambda i: f"='{Y}'!{CL(4+i)}{P['sga']}")
m_op  = mrow('営業利益',lambda i: f"='{Y}'!{CL(4+i)}{P['op']}",bold=True,fill=FILL_K)
m_opm = mrow('営業利益率',lambda i: f'=IF(B{m_tot}=0,"",{CL(2+i)}{m_op}/{CL(2+i)}{m_tot})'.replace('B%d'%m_tot,'%s%d'%(CL(2+i),m_tot)),
             fmt=PCT,total=f'=IF(N{m_tot}=0,"",N{m_op}/N{m_tot})')
m_cum = mrow('営業利益 累計',lambda i: f"='{Y}'!{CL(4+i)}{P['cum_op']}",total=f'=M{r-1}' if False else None)
ws.cell(m_cum,14).value=f'=M{m_cum}'
m_csh = mrow('現預金残高（簡易試算）',lambda i: f"='{Y}'!{CL(4+i)}{P['cash']}",bold=True)
ws.cell(m_csh,14).value=f'=M{m_csh}'
last=r

ws.column_dimensions['A'].width=30
for c in range(2,15): ws.column_dimensions[CL(c)].width=14
ws.column_dimensions['E'].width=14

# ---------- グラフ ----------
ch=BarChart(); ch.type='col'; ch.grouping='clustered'
ch.title='月次売上高（3シナリオ）'; ch.y_axis.title='円'; ch.height=8.5; ch.width=26
data=Reference(ws,min_col=1,max_col=13,min_row=m_tot,max_row=m_ct)
cats=Reference(ws,min_col=2,max_col=13,min_row=hdr_row)
ch.add_data(data,titles_from_data=True,from_rows=True); ch.set_categories(cats)
ws.add_chart(ch,f'A{last+2}')

ch2=LineChart(); ch2.title='営業利益 累計 / 現預金残高（簡易試算）'; ch2.y_axis.title='円'
ch2.height=8.5; ch2.width=26
d2=Reference(ws,min_col=1,max_col=13,min_row=m_cum,max_row=m_csh)
ch2.add_data(d2,titles_from_data=True,from_rows=True); ch2.set_categories(cats)
ws.add_chart(ch2,f'A{last+20}')

wb.move_sheet('Summary',offset=-(len(wb.sheetnames)-1))
wb.move_sheet('予実管理',offset=-2)
wb._sheets=[wb['Summary'],wb['予実管理'],wb['売上明細'],wb['外注費明細'],wb['前提・注記']]
wb.active=0
wb.save('output/CATALIST_FY2027_予実管理.xlsx')
print('saved:', wb.sheetnames)
