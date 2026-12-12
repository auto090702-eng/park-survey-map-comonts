"""アンケートExcelとスタッフ用HTMLから data/parks.js を作る。
使い方: python3 tools/build_data.py アンケート結果_v3.xlsx staff.html
"""
import sys, re, json, openpyxl

CATS = ['よく見る（1週間に1回以上）', 'そこそこ見る（月に数回程度）', 'たまに見る（数ヶ月に１回程度）',
        'あまり見ない（半年～１年に１回程度）', '見たことがない', 'この公園を認知していなかった']

xlsx, html = sys.argv[1], sys.argv[2]
src = open(html, encoding='utf-8').read()
parks = json.loads(re.search(r'const PARKS=(\[.*?\]);', src).group(1))

ws = openpyxl.load_workbook(xlsx, data_only=True)['目撃頻度の分析用']
head = [c.value for c in ws[1]]
ci_park = 2
ci_freq = head.index('目撃頻度（分析用）')
counts = {}
for r in ws.iter_rows(min_row=2, values_only=True):
    if not r[ci_park] or not r[ci_freq]:
        continue
    no = int(str(r[ci_park]).split()[0])
    c = counts.setdefault(no, [0] * len(CATS))
    c[CATS.index(r[ci_freq])] += 1

out = []
for no, name, lat, lng in parks:
    n = int(no)
    if '補欠' in name:          # 配布していない公園は載せない
        continue
    out.append({'no': n, 'name': name, 'lat': lat, 'lng': lng,
                'counts': counts.get(n, [0] * len(CATS))})
missing = set(counts) - {p['no'] for p in out}
if missing:
    print('注意: 地図にない公園番号', missing)

with open('data/parks.js', 'w', encoding='utf-8') as f:
    f.write('// tools/build_data.py で自動生成。手で編集しないでください\n')
    f.write('const CATS=' + json.dumps(CATS, ensure_ascii=False) + ';\n')
    f.write('const PARKS=' + json.dumps(out, ensure_ascii=False, separators=(',', ':')) + ';\n')
print(len(out), '公園 /', sum(sum(c) for c in counts.values()), '件')
