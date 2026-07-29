"""FY2027 予実管理 の入力データ抽出（売上パイプライン / 外注費実績）"""
import codecs, csv, json, openpyxl

UP = '/root/.claude/uploads/71cced3f-a745-5df6-a418-78fdafa4a5f9/'
PIPE = UP + '7e4292ca-FY2027Catalist____.xlsx'
CSV  = UP + '634304ed-______20260706_0344.csv'

# normalized シートの確度→掛け目マッピング
PROB = {'NDA締結':0.0,'案件相談':0.0,'面談予定':0.0,'面談実施':0.2,
        '提案実施':0.5,'見積提示':0.7,'契約合意':0.9,'契約締結':1.0}
# normalized!E5 で S010_SUZUKI のみ '契約締結' に手動上書きされている（原本踏襲）
OVERRIDE = {('S010_SUZUKI','モビリティ連携基盤構築支援'):'契約締結'}

wb = openpyxl.load_workbook(PIPE)
ws = wb['Jul26']
rows, prev_co = [], None
for r in range(3, 38):
    co = ws.cell(r,1).value
    if isinstance(co,str) and co.startswith('='):
        co = prev_co
    if not co:
        continue
    prev_co = co
    proj = ws.cell(r,2).value
    kubun = ws.cell(r,3).value
    owner = ws.cell(r,4).value
    kakudo = OVERRIDE.get((co,proj), ws.cell(r,5).value)
    months = []
    for c in range(6,18):                       # F..Q = Apr-26..Mar-27
        v = ws.cell(r,c).value
        months.append(float(v) if isinstance(v,(int,float)) else 0.0)
    if sum(months) == 0 and kakudo not in PROB:
        continue
    rows.append(dict(company=co, project=proj, kubun=kubun, owner=owner,
                     kakudo=kakudo, prob=PROB.get(kakudo,0.0), months=months,
                     note=ws.cell(r,21).value or ''))

# 仕入先別 外注費（4月・5月実績）
vendors = []
with codecs.open(CSV, encoding='cp932') as f:
    for i,row in enumerate(csv.reader(f)):
        if i < 2 or not row or not row[0] or row[0]=='総計':
            continue
        num = lambda s: float(s) if s.strip() else 0.0
        vendors.append(dict(name=row[0], apr=num(row[1]), may=num(row[2])))

json.dump(dict(pipeline=rows, vendors=vendors), open('output/_inputs.json','w'),
          ensure_ascii=False, indent=1)

MON = ['4月','5月','6月','7月','8月','9月','10月','11月','12月','1月','2月','3月']
print('=== 売上パイプライン（Jul26版）: %d案件 ===' % len(rows))
tot   = [sum(r['months'][i] for r in rows) for i in range(12)]
wtot  = [sum(r['months'][i]*r['prob'] for r in rows) for i in range(12)]
ctot  = [sum(r['months'][i] for r in rows if r['prob']==1.0) for i in range(12)]
for lbl,s in [('総額',tot),('確度加重',wtot),('契約締結のみ',ctot)]:
    print(f'{lbl:8s}', ' '.join(f'{m}:{v/1e6:6.2f}' for m,v in zip(MON,s)), '| 年計', f'{sum(s)/1e6:,.1f}百万')
print()
print('=== 会社別 年間合計（総額） ===')
byco = {}
for r in rows:
    byco[r['company']] = byco.get(r['company'],0)+sum(r['months'])
for k,v in sorted(byco.items(), key=lambda x:-x[1]):
    print(f'  {k:35s} {v:>14,.0f}')
print()
print('=== 外注費（仕入先別）: %d社 ===' % len(vendors))
print('  4月計 %,d / 5月計 %,d'.replace('%,d','{:,.0f}').format(
      sum(v['apr'] for v in vendors), sum(v['may'] for v in vendors)))
