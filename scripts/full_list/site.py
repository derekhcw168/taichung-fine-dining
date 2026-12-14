"""Step 4: write the web page data. Usage: python3 site.py <full_list.json> <site_dir>"""
import json, sys, os
src, out = sys.argv[1:3]
d = json.load(open(src, encoding='utf-8'))
KEYS = ['id', 'name', 'category', 'tier', 'district', 'district_verified', 'address', 'venue', 'occasion', 'price_tier',
        'price_range', 'price_google', 'price_google_n', 'price_menu', 'price_pp', 'price_level', 'price_basis', 'price_src', 'price_near', 'google_rating', 'rating', 'reviews', 'awards', 'honors', 'lunch', 'lunch_price', 'private_room', 'kids', 'corkage', 'booking_method', 'booking_lead', 'parking', 'status',
        'web', 'book_url', 'menu_url', 'menu_src', 'phone', 'hours', 'lat', 'lng', 'gmaps', 'notes', 'detail']
rows = [{k: r[k] for k in KEYS if r.get(k) not in (None, '', [], False)} for r in d['restaurants']]
closed = [{'name': c['name'], 'status': c['status'], 'district': c['district'], 'note': c['note']}
          for c in d['closed_or_excluded'] + d.get('upcoming', [])]
ORD = {'未達門檻': 2, '即將開幕': 3}
closed.sort(key=lambda c: ORD.get(c['status'], 1))
def dump(obj, p):
    with open(os.path.join(out, p), 'w', encoding='utf-8') as f:
        f.write('[\n' + ',\n'.join(json.dumps(x, ensure_ascii=False) for x in obj) + '\n]\n')
dump(rows, 'data.json'); dump(closed, 'closed.json')
print(len(rows), 'restaurants,', len(closed), 'closed/upcoming')
