"""Step 2 after build.py. Merge Google Maps details + menu links into taichung_full_list.json.
Usage: python3 enrich.py <full_list.json> <gmaps_details.json> <menus.tsv> <out.json>"""
import json, re, sys
from urllib.parse import quote

src, det_p, menus_p, out_p = sys.argv[1:5]
D = json.load(open(src, encoding='utf-8'))
DET = json.load(open(det_p, encoding='utf-8'))
MENUS = [l.rstrip('\n').split('\t') for l in open(menus_p, encoding='utf-8') if '\t' in l]

WD = {'星期日': 0, '星期一': 1, '星期二': 2, '星期三': 3, '星期四': 4, '星期五': 5, '星期六': 6}
STOP = set('台中臺中店餐廳料理館市區路街號樓')
BOOK = re.compile(r'inline\.app|menushop|eztable|opentable|tablecheck|booking')
SOCIAL = re.compile(r'facebook|instagram|line\.me|lin\.ee|linktr|lihi|forms\.gle|ppt\.cc|reurl|bit\.ly|google\.')

def core(s):
    return {c for c in re.sub(r'[\s|｜\-().（）·•．,、]', '', s.lower()) if c not in STOP}

def same(a, b):
    A, B = core(a), core(b)
    if not A or not B: return False
    return len(A & B) / min(len(A), len(B)) >= 0.5

def hours7(lst):
    h = [''] * 7
    for s in lst or []:
        m = re.match(r'(星期.)、(.*)', s)
        if m and m.group(1) in WD:
            h[WD[m.group(1)]] = re.sub(r'[（(].*?[)）]', '', m.group(2)).replace('、', '，').strip('， ')
    return h if all(h) else []

def cid(hexid):
    try: return str(int(hexid.split(':')[1], 16))
    except Exception: return ''

# verified by hand: same place, different naming on Google Maps
FORCE_OK = {'TC-111', 'TC-148', 'TC-208', 'TC-262', 'TC-267'}
stats = dict(matched=0, mismatch=[], miss=[], closed=[], menu_off=0, menu_book=0, menu_map=0, district_fix=0)
keep = []
for r in D['restaurants']:
    d = {k: (re.sub(r'[\ue000-\uf8ff]', '', v).strip() if isinstance(v, str) else v) for k, v in (DET.get(r['id']) or {}).items()}
    ok = bool(d.get('name')) and (same(r['name'], d['name']) or r['id'] in FORCE_OK)
    if d.get('name') and not ok: stats['mismatch'].append(f"{r['id']} {r['name']} <> {d['name']}")
    if not d.get('name'): stats['miss'].append(f"{r['id']} {r['name']}")
    if ok:
        stats['matched'] += 1
        if d.get('st'):
            stats['closed'].append(f"{r['id']} {r['name']} {d['st']}")
            D['closed_or_excluded'].append({'name': r['name'], 'status': d['st'], 'district': r['district'],
                                            'note': f"Google 地圖 2026/12/06 顯示{d['st']}", 'source': 'Google 地圖'})
            continue
        addr = re.sub(r'\s+', '', d.get('addr', ''))
        if addr:
            m = re.search(r'臺中市(\S{1,3}?區)', addr) or re.search(r'([^\s里,]{1,2}區)臺中市', addr)
            if m:
                if m.group(1) != r['district']: stats['district_fix'] += 1
                r['district'] = m.group(1); r['district_verified'] = True
            if re.match(r'^\d{3,6}臺中市', addr):
                r['address'] = re.sub(r'^\d{3,6}臺中市\S{1,3}?區(\S{1,3}?里)?', '', addr) or r['address']
        web = d.get('web', '')
        if web and BOOK.search(web): r['book_url'] = web
        elif web and not re.search(r'google\.', web): r['web'] = web
        if d.get('book') and not r.get('book_url'): r['book_url'] = d['book']
        if d.get('phone'): r['phone'] = d['phone']
        h = hours7(d.get('hours'))
        if h: r['hours'] = h
        if d.get('lat'): r['lat'], r['lng'] = round(float(d['lat']), 6), round(float(d['lng']), 6)
        c = cid(d.get('id', ''))
        if c: r['gmaps'] = f'https://www.google.com/maps?cid={c}'
        if d.get('rating'):
            sc, n = (d['rating'].split('|') + [''])[:2]
            r['google_rating'] = f'{sc} ({n})'
    ob = r.get('booking_url') or ''
    if ob and BOOK.search(ob) and not r.get('book_url'): r['book_url'] = ob
    elif ob and not r.get('web') and not SOCIAL.search(ob) and not BOOK.search(ob): r['web'] = ob
    # menu priority: official menu page > online booking page > Google Maps menu photos
    mu = next((u for k, u in MENUS if k and (k.lower() in r['name'].lower())), '')
    if mu: r['menu_url'], r['menu_src'] = mu, '官網'; stats['menu_off'] += 1
    elif r.get('book_url') and 'inline' in r['book_url']: r['menu_url'], r['menu_src'] = r['book_url'], 'inline'; stats['menu_book'] += 1
    else:
        r['menu_url'] = r['gmaps'] if 'cid=' in r['gmaps'] else 'https://www.google.com/maps/search/?api=1&query=' + quote(r['name'] + ' 台中 菜單')
        r['menu_src'] = 'Google 菜單照片'; stats['menu_map'] += 1
    keep.append(r)
D['restaurants'] = keep
D['metadata']['enriched'] = '2026-12-06 Google 地圖商家資料（官網／營業時間／地址／座標）＋菜單連結'
D['metadata']['total'] = len(keep)
json.dump(D, open(out_p, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
for k, v in stats.items():
    print(k, v if not isinstance(v, list) else f'{len(v)}\n  ' + '\n  '.join(v))
