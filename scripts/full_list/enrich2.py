"""Step 3 after enrich.py. Apply per-restaurant search facts (price per person, corkage, private room, kids,
booking method/lead) + 2026 Michelin / 500盤 awards; move closed and under-threshold restaurants to closed_or_excluded.
Usage: python3 enrich2.py <full_list.json> <search_facts.json> <google_price.json> <out.json>
search_facts.json: data gathered 2026-12-14 from Google search AI summaries, each value reviewed by hand
(its price_pp = menu-based dinner per person incl. 10% service charge).
google_price.json: Google Maps "每人消費金額" user-reported range per restaurant ({lo, hi|null, reports}).
Per-person price follows Google (Derek 2026-12-14): bounded range -> midpoint; "超過 NT$X" -> menu price splits
the 2k+ tiers; no Google data -> menu price. Midpoint < NT$1,000 -> moved to closed_or_excluded (未達門檻)."""
import json, re, sys

src, facts_p, gp_p, out_p = sys.argv[1:5]
D = json.load(open(src, encoding='utf-8'))
F = json.load(open(facts_p, encoding='utf-8'))
GP = json.load(open(gp_p, encoding='utf-8'))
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
    g, menu = GP.get(r['id']), f['price_pp']
    gnote = ''
    if g:
        n = f"{g['reports']:,} 人回報" if g.get('reports') else 'Google 地圖'
        if g['hi']:
            pp = round((g['lo'] + g['hi']) / 2)
            gtxt = f"NT${g['lo']:,}–{g['hi']:,}"
            basis = f"Google 地圖每人 {gtxt}（{n}），取中位"
        else:
            pp = max(g['lo'], menu or 0)
            gtxt = f"NT${g['lo']:,} 以上"
            basis = f"Google 地圖每人超過 NT${g['lo']:,}（{n}）" + (f"；級距依菜單細分：{f['price_basis']}" if menu and menu > g['lo'] else '')
        src = 'Google 地圖使用者回報'
        if g['hi'] and pp < 1000:
            gnote = f"未達門檻：Google 地圖每人 {gtxt}（{n}），中位 NT${pp:,}"
    else:
        pp, gtxt, src = menu, '', f['price_src']
        basis = f['price_basis'] + '（Google 地圖無每人消費資料，沿用菜單估算）'
    r['price_pp'] = pp
    r['price_google'] = gtxt
    r['price_google_n'] = (g or {}).get('reports')
    r['price_menu'] = menu
    r['price_level'] = level(pp)
    r['price_tier'] = r['price_level']
    r['price_basis'] = basis
    r['price_src'] = src
    r['price_near'] = bool(pp and pp <= 1100)
    for k in ('private_room', 'kids', 'corkage', 'booking_method', 'booking_lead'):
        r[k] = f[k]
    r['booking'] = f['booking_method'] + ('（需提前 ≥1 個月）' if f['booking_lead'] != '一般' else '')
    under = gnote or (not g and 'exclude' in f)
    if 'closed' in f or under:
        st = '已歇業' if 'closed' in f else '未達門檻'
        note = f.get('closed') or gnote or f['exclude']
        if r['awards']: note += '（' + '、'.join(r['awards']) + '）'
        if r['name'] not in seen:
            moved.append({'name': r['name'], 'district': r['district'], 'status': st, 'note': note,
                          'source': f"{'Google 地圖每人消費金額' if gnote else 'Google 搜尋 AI 摘要／Google 地圖'}（{AS_OF}）", 'id': r['id']})
        continue
    keep.append(r)

D['restaurants'] = keep
D['closed_or_excluded'] = [c for c in D['closed_or_excluded']] + moved
D['metadata'].update(total=len(keep), count=len(keep), facts_date=AS_OF,
                     price_method='人均＝Google 地圖使用者回報「每人消費金額」區間中位；Google 只標「超過 NT$2,000」者，以菜單晚餐套餐 +10% 服務費細分 2–3k／3–5k／5k+；Google 無資料者沿用菜單估算；中位低於 NT$1,000 移至避雷（未達門檻）',
                     awards_source='米其林指南台灣 2026、500盤 2026')
json.dump(D, open(out_p, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
print(len(keep), 'kept;', sum(c['status'] == '未達門檻' for c in moved), 'under threshold;',
      sum(c['status'] == '已歇業' for c in moved), 'closed')
