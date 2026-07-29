# -*- coding: utf-8 -*-
"""CATALIST FY2027 予実管理ブック生成（FY2026 予実管理と同一レイアウトを踏襲）"""
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.comments import Comment

D = json.load(open('output/_inputs.json'))
PIPE, VEND = D['pipeline'], D['vendors']
MON = ['4月','5月','6月','7月','8月','9月','10月','11月','12月','1月','2月','3月']
MONE = ['Apr-26','May-26','Jun-26','Jul-26','Aug-26','Sep-26','Oct-26','Nov-26','Dec-26','Jan-27','Feb-27','Mar-27']
ACT_N = 2                      # 4月・5月が実績（外注費CSV 2026/07/06 出力の対象期間）

FONT = 'Arial'
NAVY, BLUE, GREEN, GREY = '1F3864', '0000FF', '008000', '808080'
FILL_H  = PatternFill('solid', fgColor='1F3864')   # 見出し帯
FILL_S  = PatternFill('solid', fgColor='D9E2F3')   # セクション帯
FILL_T  = PatternFill('solid', fgColor='F2F2F2')   # 小計行
FILL_K  = PatternFill('solid', fgColor='FFF2CC')   # 主要利益行
FILL_IN = PatternFill('solid', fgColor='FFFF00')   # 入力セル
NUM  = '#,##0;(#,##0);-'
PCT  = '0.0%;(0.0%);-'
THIN = Side('thin', color='BFBFBF')
MED  = Side('medium', color='1F3864')

def f(sz=10, b=False, color='000000', it=False):
    return Font(name=FONT, size=sz, bold=b, color=color, italic=it)

def put(ws, r, c, v, *, font=None, fmt=None, fill=None, align=None, border=None, wrap=False):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = font or f()
    if fmt:    cell.number_format = fmt
    if fill:   cell.fill = fill
    if align:  cell.alignment = Alignment(horizontal=align, vertical='center', wrap_text=wrap)
    elif wrap: cell.alignment = Alignment(vertical='center', wrap_text=True)
    if border: cell.border = border
    return cell

wb = openpyxl.Workbook()

# =====================================================================
# 1. 前提・注記
# =====================================================================
ws_a = wb.active
ws_a.title = '前提・注記'
ws_a.sheet_view.showGridLines = False
put(ws_a, 1, 1, 'CATALIST FY2027 予実管理 ─ 前提・注記', font=f(15, True, NAVY))
put(ws_a, 2, 1, '対象期間: 2026年4月〜2027年3月（FY2027） / 売上パイプライン: Jul-26 revision / 外注費: 2026-07-06 出力', font=f(9, color=GREY))

put(ws_a, 4, 1, '■ 凡例', font=f(11, True, NAVY))
for i, (t, ft) in enumerate([
    ('青字', f(10, color=BLUE)), ('黒字', f(10)), ('緑字', f(10, color=GREEN)), ('黄色塗り', f(10))]):
    put(ws_a, 5+i, 1, t, font=ft)
for i, t in enumerate([
    '直接入力値（実績データ・手当て前提）。ここを書き換えて運用する',
    '同一シート内の数式（自動計算）',
    '他シートへの参照（売上明細 / 外注費明細 / 本シート前提）',
    '毎月の更新対象セル。実績確定後にこの色のセルを上書きする']):
    put(ws_a, 5+i, 2, t, font=f(10))
ws_a.cell(8, 1).fill = FILL_IN

# --- 販管費 月次前提 ---
put(ws_a, 11, 1, '■ 販管費 月次前提（FY2027 計画）', font=f(11, True, NAVY))
put(ws_a, 12, 1, '外注費（業務委託料）以外の販管費は、FY2026 予実管理の 3月時点 run-rate を FY2027 の月次計画として据置いている。', font=f(9, color=GREY))
hdr = ['勘定科目', '月次計画額 (円)', '年間 (円)', '根拠 / 備考']
for j, h in enumerate(hdr):
    put(ws_a, 13, 1+j, h, font=f(10, True, 'FFFFFF'), fill=FILL_H, align='center',
        border=Border(top=MED, bottom=MED))

# (勘定科目, 月次前提, 根拠)   ※業務委託料は外注費明細から取得するため除外
SGA = [
    ('役員報酬',            3250000, 'FY2026 予実管理 3月 run-rate'),
    ('給料賃金',            4166665, 'FY2026 予実管理 3月 run-rate'),
    ('退職給与',                  0, 'FY2027 は発生見込なし'),
    ('法定福利費',           783922, 'FY2026 予実管理 3月 run-rate'),
    ('その他人件費相当費用',    16500, 'FY2026 予実管理 3月 run-rate'),
    ('広告宣伝費',            30000, 'FY2026 予実管理 3月 run-rate（HP保守）'),
    ('接待交際費',           116551, 'FY2026 予実管理 3月 run-rate'),
    ('旅費交通費',           514416, 'FY2026 予実管理 3月 run-rate'),
    ('通信費',              1231003, 'FY2026 予実管理 3月 run-rate'),
    ('水道光熱費',            25570, 'FY2026 予実管理 3月 run-rate'),
    ('備品・消耗品費',        226500, 'FY2026 予実管理 3月 run-rate'),
    ('車両費',                    0, 'FY2026 実績僅少'),
    ('地代家賃',                  0, 'FY2026 予実管理では販管費合計に未算入。FY2027 の賃借契約が確定次第ここに入力'),
    ('租税公課',                  0, 'FY2026 実績僅少'),
    ('支払手数料',          1221836, 'FY2026 予実管理 3月 run-rate'),
    ('支払報酬',              30000, 'FY2026 予実管理 3月 run-rate（顧問会計事務所）'),
    ('会議費',                87432, 'FY2026 予実管理 3月 run-rate'),
    ('新聞図書費',                0, 'FY2026 実績僅少'),
    ('雑費',                  15000, 'FY2026 予実管理 3月 run-rate'),
    ('諸会費',                    0, 'FY2026 実績僅少'),
]
ASM = {}                                   # 勘定科目 -> 前提シートの行番号
r = 14
for name, amt, src in SGA:
    put(ws_a, r, 1, name, font=f(10))
    put(ws_a, r, 2, amt, font=f(10, color=BLUE), fmt=NUM, fill=FILL_IN)
    put(ws_a, r, 3, f'=B{r}*12', fmt=NUM)
    put(ws_a, r, 4, src, font=f(9, color=GREY))
    ASM[name] = r
    r += 1
sga_first, sga_last = 14, r-1
put(ws_a, r, 1, '小計（外注費を除く）', font=f(10, True))
put(ws_a, r, 2, f'=SUM(B{sga_first}:B{sga_last})', font=f(10, True), fmt=NUM)
put(ws_a, r, 3, f'=SUM(C{sga_first}:C{sga_last})', font=f(10, True), fmt=NUM)
for c in range(1, 5):
    ws_a.cell(r, c).fill = FILL_T
    ws_a.cell(r, c).border = Border(top=MED)
r += 2

# --- その他前提 ---
put(ws_a, r, 1, '■ その他前提', font=f(11, True, NAVY)); r += 1
for j, h in enumerate(['項目', '値', '', '根拠 / 備考']):
    put(ws_a, r, 1+j, h, font=f(10, True, 'FFFFFF'), fill=FILL_H, align='center',
        border=Border(top=MED, bottom=MED))
r += 1
OTH = [
    ('売上原価（当期仕入高）月次', 0,
     'FY2027 の売上原価データ未受領のため 0 円。外注費 CSV は前期の科目構成に合わせ販管費・業務委託料に計上している'),
    ('受取利息 月次', 0, 'FY2026 実績僅少'),
    ('支払利息 月次', 0, 'FY2026 は 7月以降ゼロ。借入条件確定後に入力'),
    ('法人税等 月次', 0, '繰越欠損金により当面は均等割のみ想定'),
    ('期首現預金残高', 74850620, 'FY2026 予実管理 3月末見込残高'),
]
OTHR = {}
for name, amt, src in OTH:
    put(ws_a, r, 1, name, font=f(10))
    put(ws_a, r, 2, amt, font=f(10, color=BLUE), fmt=NUM, fill=FILL_IN)
    put(ws_a, r, 4, src, font=f(9, color=GREY), wrap=True)
    OTHR[name] = r
    r += 1
r += 1

# --- 注記 ---
put(ws_a, r, 1, '■ 注記（データの出所と限界）', font=f(11, True, NAVY)); r += 1
NOTES = [
    '1. 売上高：アップロードいただいた「FY2027Catalist月次推移.xlsx」Jul26 シートの案件別月次金額をそのまま採用。'
    '本表の売上高はパイプライン総額（確度掛け目なし）ベース。確度加重・契約締結のみの 2 ケースは Summary シートに併記。',
    '2. 確度掛け目：同ファイル normalized シートの判定式に準拠（NDA締結/案件相談/面談予定=0%、面談実施=20%、'
    '提案実施=50%、見積提示=70%、契約合意=90%、契約締結=100%）。',
    '3. S010_SUZUKI「モビリティ連携基盤構築支援」は Jul26 シート上の確度が「案件相談」だが、'
    'normalized シートで「契約締結」に手動上書きされているため、本表もその上書きを踏襲している。',
    '4. 外注費：「合計/借方金額」CSV（2026-07-06 出力）の仕入先別 4月・5月実績を採用（4月 7,502,029 / 5月 6,566,933）。'
    '6月以降は仕入先ごとに 4-5月平均を据置いた見込値。',
    '5. 実績／計画の区分：仕訳ベースの実績が取得できているのは 4月・5月のみ。6月以降は全て計画値として扱っている。',
    '6. 未入手データ：FY2027 の売上原価、販管費（外注費以外）の月次実績、営業外損益、月次現預金残高。'
    'これらが入手でき次第、前提シートの黄色セルおよび予実管理シートの該当月を上書きすれば全社 PL が自動更新される。',
    '7. 現預金残高は「期首残高＋当期純利益の累計」による簡易試算であり、運転資本・投融資・借入返済は織り込んでいない。',
]
for n in NOTES:
    put(ws_a, r, 1, n, font=f(9), wrap=True)
    ws_a.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    ws_a.row_dimensions[r].height = 26
    r += 1

for col, w in [(1, 30), (2, 16), (3, 14), (4, 78)]:
    ws_a.column_dimensions[CL(col)].width = w

# =====================================================================
# 2. 売上明細
# =====================================================================
ws_s = wb.create_sheet('売上明細')
ws_s.sheet_view.showGridLines = False
put(ws_s, 1, 1, 'FY2027 売上明細 ─ 案件別月次（Jul-26 revision）', font=f(15, True, NAVY))
put(ws_s, 2, 1, '出所: FY2027Catalist月次推移.xlsx「Jul26」シート。金額は確度掛け目適用前の総額（円）。', font=f(9, color=GREY))

SH = ['会社名', 'プロジェクト名', '区分', '担当', '確度', '掛け目'] + MON + ['年計', '確度加重 年計']
for j, h in enumerate(SH):
    put(ws_s, 4, 1+j, h, font=f(10, True, 'FFFFFF'), fill=FILL_H, align='center',
        border=Border(top=MED, bottom=MED), wrap=True)
ws_s.row_dimensions[4].height = 30

r = 5
for p in PIPE:
    put(ws_s, r, 1, p['company'], font=f(10))
    put(ws_s, r, 2, p['project'], font=f(9), wrap=True)
    put(ws_s, r, 3, p['kubun'] or '', font=f(9))
    put(ws_s, r, 4, p['owner'] or '', font=f(9), align='center')
    put(ws_s, r, 5, p['kakudo'] or '', font=f(9), align='center')
    put(ws_s, r, 6, p['prob'], font=f(10, color=BLUE), fmt=PCT, align='center')
    for i, v in enumerate(p['months']):
        put(ws_s, r, 7+i, v, font=f(10, color=BLUE), fmt=NUM)
    put(ws_s, r, 19, f'=SUM(G{r}:R{r})', font=f(10, True), fmt=NUM)
    put(ws_s, r, 20, f'=$F{r}*$S{r}', font=f(10), fmt=NUM)
    r += 1
pipe_first, pipe_last = 5, r-1

put(ws_s, r, 1, '合計', font=f(10, True), fill=FILL_T)
for c in list(range(7, 21)):
    put(ws_s, r, c, f'=SUM({CL(c)}{pipe_first}:{CL(c)}{pipe_last})',
        font=f(10, True), fmt=NUM, fill=FILL_T, border=Border(top=MED))
for c in range(1, 7):
    ws_s.cell(r, c).fill = FILL_T
    ws_s.cell(r, c).border = Border(top=MED)
pipe_total_row = r

for col, w in [(1, 26), (2, 46), (3, 20), (4, 8), (5, 10), (6, 8), (19, 15), (20, 15)]:
    ws_s.column_dimensions[CL(col)].width = w
for c in range(7, 19):
    ws_s.column_dimensions[CL(c)].width = 13
ws_s.freeze_panes = 'G5'

# =====================================================================
# 3. 外注費明細
# =====================================================================
ws_v = wb.create_sheet('外注費明細')
ws_v.sheet_view.showGridLines = False
put(ws_v, 1, 1, 'FY2027 外注費（業務委託料）明細 ─ 仕入先別月次', font=f(15, True, NAVY))
put(ws_v, 2, 1, '出所: 合計/借方金額 CSV（2026-07-06 出力）。4月・5月は仕訳実績、6月以降は 4-5月平均の据置き見込。', font=f(9, color=GREY))

VH = ['仕入先', '区分'] + MON + ['年計']
for j, h in enumerate(VH):
    put(ws_v, 4, 1+j, h, font=f(10, True, 'FFFFFF'), fill=FILL_H, align='center',
        border=Border(top=MED, bottom=MED))
put(ws_v, 3, 3, '← 実績 →', font=f(9, True, GREEN), align='center')
ws_v.merge_cells(start_row=3, start_column=3, end_row=3, end_column=4)
put(ws_v, 3, 5, '← 計画（4-5月平均の据置き） →', font=f(9, True, GREY), align='center')
ws_v.merge_cells(start_row=3, start_column=5, end_row=3, end_column=14)

r = 5
for v in VEND:
    kbn = '法人' if v['name'].startswith('IC-') else ('個人' if v['name'].startswith('IP-') else '―')
    put(ws_v, r, 1, v['name'], font=f(10))
    put(ws_v, r, 2, kbn, font=f(9), align='center')
    put(ws_v, r, 3, v['apr'], font=f(10, color=BLUE), fmt=NUM, fill=FILL_IN)
    put(ws_v, r, 4, v['may'], font=f(10, color=BLUE), fmt=NUM, fill=FILL_IN)
    for i in range(2, 12):
        put(ws_v, r, 3+i, f'=ROUND(AVERAGE($C{r}:$D{r}),0)', font=f(10), fmt=NUM)
    put(ws_v, r, 15, f'=SUM(C{r}:N{r})', font=f(10, True), fmt=NUM)
    r += 1
v_first, v_last = 5, r-1
put(ws_v, r, 1, '合計', font=f(10, True), fill=FILL_T)
ws_v.cell(r, 2).fill = FILL_T
ws_v.cell(r, 1).border = Border(top=MED); ws_v.cell(r, 2).border = Border(top=MED)
for c in range(3, 16):
    put(ws_v, r, c, f'=SUM({CL(c)}{v_first}:{CL(c)}{v_last})',
        font=f(10, True), fmt=NUM, fill=FILL_T, border=Border(top=MED))
v_total_row = r

ws_v.column_dimensions['A'].width = 40
ws_v.column_dimensions['B'].width = 8
for c in range(3, 16):
    ws_v.column_dimensions[CL(c)].width = 13
ws_v.freeze_panes = 'C5'

json.dump(dict(pipe_first=pipe_first, pipe_last=pipe_last, pipe_total_row=pipe_total_row,
               v_total_row=v_total_row, asm=ASM, othr=OTHR,
               companies=sorted({p['company'] for p in PIPE},
                                key=lambda x: -sum(sum(q['months']) for q in PIPE if q['company'] == x))),
          open('output/_layout.json', 'w'), ensure_ascii=False)
wb.save('output/_stage1.xlsx')
print('stage1 ok: 前提・注記 / 売上明細 / 外注費明細')
