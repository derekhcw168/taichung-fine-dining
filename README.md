# 台中高檔餐廳完整清單

台中市全 29 區、晚餐人均含服務費 NT$1,000 以上的餐廳清單（2026/12 核實）。

- 網頁：`docs/`（GitHub Pages 由此發布）
- 資料：`data/taichung_full_list.json`（主資料）、`台中高檔餐廳完整清單.xlsx / .csv`
- 原始 85 家清單：`data/taichung_fine_dining.json` + `scripts/build_and_validate.py`

## 更新流程（完整清單）
1. `python3 scripts/full_list/build.py` → `data/taichung_full_list_base.json`
2. `python3 scripts/full_list/enrich.py data/taichung_full_list_base.json data/gmaps_details.json data/menus.tsv data/taichung_full_list.json`（併入 Google 地圖商家資料與菜單連結）
3. `python3 scripts/full_list/enrich2.py data/taichung_full_list.json data/search_facts.json data/taichung_full_list.json`（套用逐家實查：晚餐人均、開酒、包廂、兒童、訂位方式與難度、米其林／500盤；歇業與人均未達 NT$1,000 者移到避雷名單）
4. `cd data && python3 ../scripts/full_list/export.py && mv 台中高檔餐廳完整清單.* ..`（輸出 xlsx / csv）
5. `python3 scripts/full_list/site.py data/taichung_full_list.json docs`（輸出網頁資料）

改資料請改 JSON / menus.tsv 再重跑，不要直接改 csv / xlsx。

菜單連結優先序：官網菜單頁 → inline 訂位頁 → Google 地圖菜單照片。


## 晚餐人均（price_pp）計算法
- 含 10% 服務費。有套餐：最低晚餐套餐 +10%（雙人套餐 ÷2）。
- 無套餐：人均區間取中位 +10%；或 Google 地圖使用者回報每人消費區間取中位（來源標「Google 使用者回報」）。
- 入門套餐低於 NT$1,000 但一般消費 ≥ NT$1,000 時取一般消費；明確低於 NT$1,000 者移出（「未達門檻」）。查無價格標「未知」。
- `data/search_facts.json`：2026-12-14 Google 搜尋 AI 摘要與 Google 地圖價位逐家人工審核結果。
