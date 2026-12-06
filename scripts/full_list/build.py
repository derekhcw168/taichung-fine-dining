# -*- coding: utf-8 -*-
import json, re, sys, os
sys.path.insert(0, os.path.dirname(__file__))
from districts import district
W = '/mnt/project-files/work'
SRC = '/mnt/user-data/uploads/台中高檔餐廳整理清單/data/taichung_fine_dining.json'
VDATE = '2026-12-06'
old = json.load(open(SRC, encoding='utf-8'))

CAT = {'鐵板燒':'牛排與鐵板燒','牛排':'牛排與鐵板燒','燒肉':'頂級燒肉','日料':'日式無菜單與割烹','無菜單':'日式無菜單與割烹',
       '割烹':'日式無菜單與割烹','法式':'西式 Fine Dining','義西':'西式 Fine Dining','西式':'西式 Fine Dining','中餐':'中式','台菜':'中式',
       '粵菜':'港式與粵菜','鍋物':'高端鍋物','Buffet':'高檔 Buffet','餐酒館':'高端餐酒館','泰式':'泰式與東南亞','蔬食':'高檔蔬食','燒鳥':'燒鳥與串燒','韓式':'頂級燒肉'}
# Name-keyword overrides for category
CAT_OVR = {'公爵的廚房':'西式 Fine Dining','Et Puis':'西式 Fine Dining','Panslut':'西式 Fine Dining','茉芮':'西式 Fine Dining','PI RESTAURANT':'西式 Fine Dining',
  'La cuisine 料理廚房':'西式 Fine Dining','塞森':'西式 Fine Dining','穎法':'西式 Fine Dining','TROIS':'西式 Fine Dining','春間艸艸':'頂級燒肉','秋月燒烤鍋物':'高端鍋物',
  '万作 酒場':'燒鳥與串燒','隱 日式居酒屋':'燒鳥與串燒','太田和牛':'頂級燒肉','雲佃':'日式無菜單與割烹','Return 迴鮭':'西式 Fine Dining',
  'ABV':'高端餐酒館','西西里':'高端餐酒館','RISO RISO':'高端餐酒館','Wild Donkey':'高端餐酒館','Le Bistro Blanc':'高端餐酒館','CJSJ':'高端餐酒館',
  '日日好食':'高端餐酒館','Brasserie De Rhone':'高端餐酒館','les aqua':'西式 Fine Dining','明水然':'牛排與鐵板燒','金町':'日式無菜單與割烹',
  'V Di JA':'西式 Fine Dining','RICH19':'中式','德奧小館':'西式 Fine Dining','黑泉和牛':'頂級燒肉','燒肉割烹天皇':'頂級燒肉','鮨承':'日式無菜單與割烹','旭集':'高檔 Buffet'}
# Exclude: mass-market below threshold by public pricing, bars, or no evidence
EXCLUDE = {'ISOLABO PASTA':'低消每人 NT$500，未達門檻（店家於 Google 評論回覆）',
  '海底撈':'連鎖平價火鍋，公開人均約 NT$600–800，未達門檻','鼎王麻辣鍋':'公開人均約 NT$600–800，未達門檻','老常在麻辣鍋':'公開人均上限約 NT$800，未達門檻',
  '無老鍋':'公開人均約 NT$600–900，未達門檻','牛角日本燒肉':'吃到飽方案多低於 NT$1,000','金韓食':'雙人套餐 NT$1,330（人均約 NT$665），未達門檻',
  '三元花園':'公開人均低於 NT$1,000','時時香':'百貨連鎖，公開人均低於 NT$1,000','沁園春':'百貨連鎖，公開人均低於 NT$1,000',
  '克羅采':'Google 地圖資訊不完整','KOLEN':'Google 地圖資訊不完整','赤坂屋':'Google 地圖資訊不完整','月酉':'Google 地圖資訊不完整'}
MIDTIER = ['凱恩斯','傑克兄弟','德州鮮切','王品牛排','夏慕尼','屋馬','茶六','森森燒肉','大股','澄居','昭日堂','焼肉ショジョ','火火燒肉','月見里山','一頭牛','佐賀野仁',
  '知肉','樂樂燒肉','敘禾','精誠壹山','三山燒肉','六本木','燒肉本氣','好運燒肉','拾序','匠屋','肉肉燒肉','紅桧','川原痴','潼阪','柏 和牛','KANPAI','燒肉横綱',
  '饗食天堂','星饗道','新采','樂滿地','這一鍋','岩漿','月暮藏','森鄰','春囍','序 涮涮鍋','匠極緻','涮屋馬','NARA','蘭那','馨苑','厝秘','阿秋大肥鵝','稻鎮','千味',
  '全鴨坊','心潮','GOGOGA','春日宴','三希樓','新天地','漢來軒','耕壽司','元手壽司','本壽司','石井屋','櫻屋','吉祥屋','春精緻','後引','うなぎ','大巨人','豪品',
  '鐵F.f','藍帶米淇','莫登','原饌','金地氈','IGNIS','紅花鐵板燒','金磚鐵板燒','豐饡','夏登','明水然','微醺光廊','OHCA','諾 Akashi','紅盒子','西西里','RISO RISO',
  'CJSJ','日日好食','Restaurant Go','巧味爐','Gulu','菲菲花園','Infiore','ABV','Le Four','C\'est bon','Le Bistro Blanc','Et Puis','La cuisine','Panslut','穎法',
  '燒鳥屋','鳥梵','プロ燒鳥','天滿','酌月','酉喜','弦一郎','鸗','謙旬','燒鳥光一','酉匠','万作','隱 日式居酒屋','秋月','三次魚屋','海浪壽司','春山','德奧','靚食樂',
  '日月湖','桃太郎','四季彩','明園','萬月樓','澤村','本魚','禾惠','禾樂','春町','鮨 戎','僖壽司','田舍','喬町','樂軒','締藏','燒肉中山','老乾杯','黑毛屋','如嬌','東方喜悅']

def tags(cat, name, venue=''):
    t=set()
    if cat in ('西式 Fine Dining','日式無菜單與割烹','法式盤飾甜點','燒鳥與串燒'): t.add('約會')
    if cat in ('牛排與鐵板燒',): t.update(['約會','家庭'])
    if cat in ('中式','港式與粵菜','高檔 Buffet','高檔蔬食'): t.add('家庭')
    if cat in ('頂級燒肉','高端鍋物','高端餐酒館','燒鳥與串燒','泰式與東南亞','高檔 Buffet'): t.add('朋友')
    if cat in ('高端鍋物','頂級燒肉') and re.search(r'包廂|會所|私廚|鍋物', name): t.add('家庭')
    if cat=='西式 Fine Dining' and re.search(r'餐酒|bistro|Bistro|小館', name): t.add('朋友')
    return '、'.join(x for x in ['約會','家庭','朋友'] if x in t)

HOTEL = {'裕元':'台中裕元花園酒店','金典':'台中金典酒店','長榮':'長榮桂冠酒店（台中）','長園':'長榮桂冠酒店（台中）','冠品':'長榮桂冠酒店（台中）','林酒店':'台中林酒店',
  '李方艾美':'台中李方艾美酒店','新食譜':'台中李方艾美酒店','日月千禧':'台中日月千禧酒店','Soluna':'台中日月千禧酒店','極炙':'台中日月千禧酒店','栢麗':'台中金典酒店','蘿拉':'台中金典酒店',
  '金園':'台中金典酒店','溫莎':'台中裕元花園酒店','喆園':'台中裕元花園酒店','元膳':'台中裕元花園酒店','明娟樓':'臺中勤美洲際酒店','沐檸':'臺中勤美洲際酒店','IL Limone':'臺中勤美洲際酒店',
  '采月':'臺中勤美洲際酒店','葉與藤':'臺中勤美洲際酒店','星饗道':'星享道酒店','新采':'清新溫泉飯店','樂滿地':'台中港酒店'}
MALL = {'新光':'新光三越台中中港店','大遠百':'台中大遠百','LaLaport':'LaLaport 台中','漢神洲際':'漢神洲際購物廣場','中友':'中友百貨','廣三SOGO':'廣三SOGO','誠品生活480':'誠品480','市政路480':'誠品480','秀泰':'台中站前秀泰'}
def venue(name, addr):
    for k,v in HOTEL.items():
        if k in name: return v
    for k,v in MALL.items():
        if k in name or k in addr: return v
    if '301號' in addr and '臺灣大道三段' in addr: return '新光三越台中中港店'
    if '251號' in addr and '臺灣大道三段' in addr: return '台中大遠百'
    return '獨立餐廳'
def parking(v):
    return '有（飯店／商場附設，依館方規定）' if v!='獨立餐廳' else '未查'

def norm(s): return re.sub(r'[\s・．\.\-｜|（）()：:]','',s).lower()

# ---------- existing 85 ----------
REMOVE_OLD = {'TC-032':('暫時關閉','Google 地圖於 2026/12/06 顯示「暫時關閉」，同集團響海鮮已於 2026/11/20 停業'),
  'TC-080':('資訊不明','Google 地圖查無商家登錄（地址僅顯示為一般門牌），無法核實營業'),
  'TC-079':('移出（酒吧）','屬調酒吧，非正餐餐廳'),
  'TC-082':('未達門檻','雙人午茶約 NT$800–1,400，人均未達 NT$1,000；且 Google 地圖地址已改為瀋陽路三段99號'),
  'TC-085':('未達門檻','人均約 NT$600–1,200，多數消費未達 NT$1,000')}
OLD_NOTE = {'TC-067':'【2026/12 核實】中美街14號 Google 地圖現登錄為「脂 板前｜烟火橫丁 炭火料理」，品牌疑已轉型，訂位前請確認。',
  'TC-028':'【2026/12 核實】Google 地圖仍顯示忠明南路48號舊址，12 月遷址後請以官方 IG 為準。',
  'TC-084':'價位屬門檻邊界（萬象套餐 NT$1,100 起 +10%），森羅套餐未達門檻。',
  'TC-056':'Google 地圖登錄名稱為「金悅軒-旗艦店」。'}
rows=[]; closed=[]
for r in old['restaurants']:
    if r['id'] in REMOVE_OLD:
        st,note=REMOVE_OLD[r['id']]; closed.append({'name':r['name'],'district':r['district'],'status':st,'note':note,'source':'原清單'}); continue
    addr=re.search(r'（([^（）]*?\d+號[^（）]*)）', r['area']); addr=addr.group(1) if addr else ''
    v = r['venue_type']
    rows.append({'name':r['name'],'category':r['category'],'subcategory':r['subcategory'],'district':r['district'],'district_verified':True,'address':addr or r['area'],
      'venue':v,'tier':'高檔精緻' if not any(k in r['name'] for k in MIDTIER) else '中高價','price_tier':r['price_tier'],'price_range':r['price_range'],
      'status':'營業中（2026/12/06 Google 地圖核實）','google_rating':r['google_rating'],'honors':r['honors'],'lunch':r['weekday_lunch_status'],'lunch_price':r['lunch_price'],
      'occasion':tags(r['category'],r['name']),'private_room':'未查','kids':('有年齡限制：'+re.search(r'[^；，。]*歲[^；，。]*',r['deposit_policy']).group(0)) if '歲' in r['deposit_policy'] else '未查',
      'parking':parking('x' if ('飯店' in v or '酒店' in v or '百貨' in v or '三越' in v or '漢神' in v or '誠品' in v) else '獨立餐廳'),'corkage':'未查',
      'booking':r['booking_method'],'booking_url':r['booking_url'],'notes':(OLD_NOTE.get(r['id'],'')+' '+r['highlights']).strip(),'source':'原清單（2026/11 核實）＋ Google 地圖','detail':'完整'})
# ---------- Google Maps new ----------
existing_keys=[norm(x['name'])[:4] for x in rows]
existing_addr=[re.sub(r'\d*樓|\d+F|B1F?','',x['address'])[:8] for x in rows]
SKIP_DUP = ['響壽司','鹽之華','forchetta','FIRNS','enPure','地坊','法森','中山招待所','LAFETE','席樂','IL Limone','荳牛','史密斯','MEATGQ','KR Prime','茹絲葵','極炙','雅室','森鐵板燒','冠品','元膳','樂葵',
  '初魚','鮨承','ISAGI','鳥苑','銘心','船艙','俺達','樂軒','脂 板前炭火','老乾杯','締藏','燒肉中山','知肉','元紀','澀 Sur','滿堂','東方龍','江南村','膳馨','印月','明娟樓','喆園','海華樓','金園中餐廳',
  'JL STUDIO','蘭那','NARA Thai Cuisine 台中漢神','暮藏','黑毛屋本家','森林百匯','饗樂','新食譜','栢麗','溫莎','東方喜悅','飛花落院','元 YUAN','達磨','橘色']
for line in open(W+'/gmaps/raw.txt',encoding='utf-8'):
    p=line.rstrip('\n').split('|')
    if len(p)<5: continue
    name,rat,addr,st,q=p[:5]
    if any(k in name for k in SKIP_DUP): continue
    ex=[v for k,v in EXCLUDE.items() if k in name]
    if st:
        closed.append({'name':name,'district':district(addr),'status':'暫時關閉' if '關閉' in st or '停止' in st else st,'note':'Google 地圖於 2026/12/06 顯示「'+st+'」','source':'Google 地圖掃描'}); continue
    if ex:
        closed.append({'name':name,'district':district(addr),'status':'未收錄（未達門檻／資訊不足）','note':ex[0],'source':'Google 地圖掃描'}); continue
    cat=CAT.get(q,'西式 Fine Dining')
    for k,v in CAT_OVR.items():
        if k in name: cat=v
    v=venue(name,addr)
    rows.append({'name':name,'category':cat,'subcategory':'','district':district(addr),'district_verified':False,'address':addr,'venue':v,
      'tier':'中高價' if any(k in name for k in MIDTIER) else '高檔精緻','price_tier':'NT$1,000+（Google 地圖每人消費級距）','price_range':'',
      'status':'營業中（2026/12/06 Google 地圖核實）','google_rating':rat.replace('(',' (') ,'honors':'','lunch':'未查','lunch_price':'','occasion':tags(cat,name),
      'private_room':'有（包廂制）' if '包廂' in name else '未查','kids':'未查','parking':parking(v),'corkage':'未查','booking':'','booking_url':'',
      'notes':'','source':'Google 地圖「每人 NT$1,000+」篩選（2026/12/06）','detail':'基本'})
# ---------- web-found extras (price evidence from media) ----------
EXTRA=[('燒肉風間（台中老虎城店／公益店）','頂級燒肉','西屯區','老虎城／公益路二段171-1號','套餐 NT$1,980–5,380（2–4 人）','食尚玩家 2026 台中燒肉 TOP12'),
 ('札卡燒肉（漢口店）','頂級燒肉','北區','漢口路','雙人／三人套餐 NT$2,380–6,600','食尚玩家 2026 台中燒肉 TOP12'),
 ('绘馬別邸（台中水湳店）','頂級燒肉','北屯區','水湳','雙人套餐 NT$1,680–4,280','食尚玩家 2026 台中餐廳 TOP20'),
 ('從心和牛燒肉專門店','頂級燒肉','南區','','板前套餐 NT$1,780–3,840','造咖 2026 台中新開幕'),
 ('京浦私廚（創意粵菜宴席）','港式與粵菜','西區','精誠八街10巷2號','NT$2,580 起／人（6 人開桌，預約制）','鏡週刊 2026/10/21'),
 ('烏米 うみ 無菜單料理','日式無菜單與割烹','北區','','NT$1,280／1,980／2,580','DDnews 2026 台中日料'),
 ('旭集 和食集錦（台中大遠百店）','高檔 Buffet','西屯區','臺灣大道三段251號8樓','晚餐平日 NT$1,790／假日 NT$2,090（+10%）','食尚玩家（2026/07/09 開幕）')]
for n,c,d,a,pr,src in EXTRA:
    if any(norm(n)[:3] in norm(x['name']) for x in rows if x['detail']=='基本' and n.startswith('旭集')): 
        for x in rows:
            if x['name'].startswith('旭集'): x['price_range']=pr; x['notes']='2026/07/09 開幕'; x['district']='西屯區'
        continue
    rows.append({'name':n,'category':c,'subcategory':'','district':d,'district_verified':False,'address':a,'venue':venue(n,a),'tier':'高檔精緻','price_tier':'NT$1,000+（媒體公開價）','price_range':pr,
      'status':'營業中（媒體 2026 報導；Google 地圖待複核）','google_rating':'','honors':'','lunch':'未查','lunch_price':'','occasion':tags(c,n),'private_room':'未查','kids':'未查',
      'parking':parking(venue(n,a)),'corkage':'未查','booking':'','booking_url':'','notes':'','source':src,'detail':'基本'})
UPCOMING=[{'name':'天粵（雲品富貴天心特區 1F，掛爐烤鴨粵菜）','district':'北屯區','status':'即將開幕','note':'雲品國際公告 2026/12 底正式營運，價位未公布','source':'yam 2026/12/01'},
 {'name':'望岳 景觀鐵板燒（雲品富貴天心特區 3F）','district':'北屯區','status':'即將開幕','note':'雲品國際公告 2026/12 底正式營運，價位未公布','source':'yam 2026/12/01'}]
for e in old['excluded_or_closed_2025_2026']:
    closed.append({'name':e['name'],'district':'','status':e['status_2026'],'note':e['note'],'source':'原清單避雷'})
for i,r in enumerate(sorted(rows,key=lambda x:(['西式 Fine Dining','日式無菜單與割烹','牛排與鐵板燒','頂級燒肉','中式','港式與粵菜','高端鍋物','高檔 Buffet','燒鳥與串燒','高端餐酒館','泰式與東南亞','高檔蔬食','法式盤飾甜點'].index(x['category']) if x['category'] in ['西式 Fine Dining','日式無菜單與割烹','牛排與鐵板燒','頂級燒肉','中式','港式與粵菜','高端鍋物','高檔 Buffet','燒鳥與串燒','高端餐酒館','泰式與東南亞','高檔蔬食','法式盤飾甜點'] else 99, x['detail']!='完整', x['name']))):
    r['id']=f'TC-{i+1:03d}'
rows.sort(key=lambda x:x['id'])
for r in rows:
    r['gmaps']='https://www.google.com/maps/search/?api=1&query='+__import__('urllib.parse').parse.quote(r['name'].split('（')[0]+' 台中')
out={'metadata':{'title':'台中市高檔餐廳完整清單（人均 NT$1,000+）','verified_date':VDATE,'criteria':'台中市全 29 區；晚餐人均含服務費 ≥ NT$1,000','count':len(rows)},
     'restaurants':rows,'closed_or_excluded':closed,'upcoming':UPCOMING}
json.dump(out,open(W+'/build/taichung_full_list_base.json','w',encoding='utf-8'),ensure_ascii=False,indent=1)
from collections import Counter
print(len(rows),len(closed)); print(Counter(r['category'] for r in rows)); print(Counter(r['district'] for r in rows)); print(Counter(r['tier'] for r in rows))
