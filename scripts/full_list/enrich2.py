"""Step 3 after enrich.py. Apply per-restaurant search facts (price per person, corkage, private room, kids,
booking method/lead) + 2026 Michelin / 500盤 awards; move closed and under-threshold restaurants to closed_or_excluded.
Usage: python3 enrich2.py <full_list.json> <search_facts.json> <out.json>
search_facts.json: data gathered 2026-12-14 from Google search AI summaries + Google Maps user price ranges,
each value reviewed by hand. price_pp = dinner per person incl. 10% service charge."""
import json, re, sys

src, facts_p, out_p = sys.argv[1:4]
D = json.load(open(src, encoding='utf-8'))
F = json.load(open(facts_p, encoding='utf-8'))
AS_OF = '2026-12-14'

MICHELIN = {  # 米其林指南台灣 2026（台中）
    '米其林三星': ['TC-302'],
    '米其林一星': ['TC-212', 'TC-148', 'TC-206', 'TC-229'],
    '米其林必比登': ['TC-226', 'TC-223'],
    '米其林入選': ['TC-043', 'TC-218', 'TC-205', 'TC-012', 'TC-002', 'TC-007', 'TC-112', 'TC-308', 'TC-001', 'TC-211',
               'TC-110', 'TC-209', 'TC-047', 'TC-288', 'TC-040', 'TC-005', 'TC-230', 'TC-048', 'TC-004', 'TC-207',
               'TC-214', 'TC-046'],
}
PLATES = {  # 500盤 2026（台中）
    '500盤 3盤': ['TC-206'],
    '500盤 2盤': ['TC-302'],
    '500盤 1盤': ['TC-005', 'TC-227', 'TC-217', 'TC-308', 'TC-234', 'TC-148', 'TC-092', 'TC-194', 'TC-213', 'TC-047', 'TC-012'],
}
AW = {}
for d in (MICHELIN, PLATES):
    for tag, ids in d.items():
        for i in ids: AW.setdefault(i, []).append(tag)


def level(pp):
    if pp is None: return '未知'
    if pp < 2000: return 'NT$1,000–1,999'
    if pp < 3000: return 'NT$2,000–2,999'
    if pp < 5000: return 'NT$3,000–4,999'
    return 'NT$5,000+'


keep, moved = [], []
seen = {c['name'] for c in D['closed_or_excluded']}
for r in D['restaurants']:
    f = F.get(r['id'])
    if not f:
        keep.append(r); continue
    m = re.match(r'\s*(\d\.\d)\s*\(([\d,]+)\)', r.get('google_rating') or '')
    if m: r['rating'], r['reviews'] = float(m.group(1)), int(m.group(2).replace(',', ''))
    r['awards'] = AW.get(r['id'], [])
    r['price_pp'] = f['price_pp']
    r['price_level'] = level(f['price_pp'])
    r['price_tier'] = r['price_level']
    r['price_basis'] = f['price_basis']
    r['price_src'] = f['price_src']
    r['price_near'] = bool(f['price_pp'] and f['price_pp'] <= 1100)
    for k in ('private_room', 'kids', 'corkage', 'booking_method', 'booking_lead'):
        r[k] = f[k]
    r['booking'] = f['booking_method'] + ('（需提前 ≥1 個月）' if f['booking_lead'] != '一般' else '')
    if 'closed' in f or 'exclude' in f:
        st = '已歇業' if 'closed' in f else '未達門檻'
        note = f.get('closed') or f['exclude']
        if r['awards']: note += '（' + '、'.join(r['awards']) + '）'
        if r['name'] not in seen:
            moved.append({'name': r['name'], 'district': r['district'], 'status': st, 'note': note,
                          'source': f'Google 搜尋 AI 摘要／Google 地圖（{AS_OF}）', 'id': r['id']})
        continue
    keep.append(r)

D['restaurants'] = keep
D['closed_or_excluded'] = [c for c in D['closed_or_excluded']] + moved
D['metadata'].update(total=len(keep), count=len(keep), facts_date=AS_OF,
                     price_method='晚餐人均（含 10% 服務費）＝最低晚餐套餐 +10%；無套餐者取人均區間中位 +10%，或 Google 地圖使用者回報每人消費區間中位；查無則標「未知」',
                     awards_source='米其林指南台灣 2026、500盤 2026')
json.dump(D, open(out_p, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
print(len(keep), 'kept;', sum(c['status'] == '未達門檻' for c in moved), 'under threshold;',
      sum(c['status'] == '已歇業' for c in moved), 'closed')
