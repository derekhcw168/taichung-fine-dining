import json, csv, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
d=json.load(open('taichung_full_list.json',encoding='utf-8'))
COLS=[('id','編號'),('name','餐廳名稱'),('category','主類別'),('tier','定位'),('district','行政區'),('address','地址'),('venue','飯店／商場'),('occasion','適合場合'),
 ('price_google','Google 每人消費'),('price_pp','人均（取中位）'),('price_level','人均級距'),('price_basis','人均計算依據'),('price_src','價格來源'),('price_range','參考價格'),('rating','Google 評分'),('reviews','Google 評論數'),('awards_txt','米其林／500盤'),('honors','備註榮譽'),('lunch','平日午餐'),('private_room','包廂'),('kids','兒童'),
 ('parking','停車'),('corkage','開酒（開瓶費）'),('status','營業狀態'),('booking_method','訂位方式'),('booking_lead','訂位難度'),('book_url','線上訂位'),('web','官網'),('menu_url','菜單連結'),('menu_src','菜單來源'),('blog','食記搜尋'),('phone','電話'),('hours_txt','營業時間'),('gmaps','Google 地圖'),('notes','備註'),('source','資料來源')]
from urllib.parse import quote
import re as _re
W='日一二三四五六'
for r in d['restaurants']:
    r['blog']='https://www.google.com/search?tbs=qdr:y&q='+quote(_re.split(r'[|｜(（]',r['name'])[0].strip()+' 台中 食記')
    r['awards_txt']='、'.join(r.get('awards') or [])
    r['hours_txt']='；'.join(f'週{W[i]} {h}' for i,h in enumerate(r.get('hours') or []))
rows=[[('是' if r.get(k) is True else r.get(k,'')) for k,_ in COLS] for r in d['restaurants']]
hdr=[h for _,h in COLS]
with open('台中高檔餐廳完整清單.csv','w',encoding='utf-8-sig',newline='') as f:
    w=csv.writer(f); w.writerow(hdr); w.writerows(rows)
wb=openpyxl.Workbook(); ws=wb.active; ws.title='完整清單'
ws.append(hdr); [ws.append(r) for r in rows]
ws2=wb.create_sheet('避雷與未收錄'); ws2.append(['餐廳名稱','行政區','狀態','說明','來源'])
for c in d['closed_or_excluded']: ws2.append([c['name'],c['district'],c['status'],c['note'],c['source']])
ws3=wb.create_sheet('即將開幕'); ws3.append(['餐廳名稱','行政區','狀態','說明','來源'])
for c in d['upcoming']: ws3.append([c['name'],c['district'],c['status'],c['note'],c['source']])
for s in (ws,ws2,ws3):
    for c in s[1]: c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='1F3864')
    s.freeze_panes='C2' if s is ws else 'A2'; s.auto_filter.ref=s.dimensions
    for i,col in enumerate(s.columns,1):
        s.column_dimensions[get_column_letter(i)].width=min(45,max(8,max(len(str(c.value or ''))for c in col)*1.1))
red=Font(color='C00000',bold=True)
for row in ws2.iter_rows(min_row=2):
    if any(k in str(row[2].value) for k in ['關閉','歇業','暫停','不明','結業']): row[2].font=red
wb.save('台中高檔餐廳完整清單.xlsx'); print(len(rows))
