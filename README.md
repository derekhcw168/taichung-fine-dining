# 台中高檔餐廳完整清單

台中市全 29 區、晚餐人均含服務費 NT$1,000 以上的餐廳清單（2026/12 核實）。

- 網頁：`docs/`（GitHub Pages 由此發布）
- 資料：`data/taichung_full_list.json`（主資料）、`台中高檔餐廳完整清單.xlsx / .csv`
- 原始 85 家清單：`data/taichung_fine_dining.json` + `scripts/build_and_validate.py`

## 更新流程（完整清單）
1. `python3 scripts/full_list/build.py` → `data/taichung_full_list_base.json`
2. `python3 scripts/full_list/enrich.py data/taichung_full_list_base.json data/gmaps_details.json data/menus.tsv data/taichung_full_list.json`（併入 Google 地圖商家資料與菜單連結）
3. `python3 scripts/full_list/export.py`（輸出 xlsx / csv）
4. `python3 scripts/full_list/site.py data/taichung_full_list.json docs`（輸出網頁資料）

改資料請改 JSON / menus.tsv 再重跑，不要直接改 csv / xlsx。

菜單連結優先序：官網菜單頁 → inline 訂位頁 → Google 地圖菜單照片。
