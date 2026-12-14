# 台中高檔餐廳完整清單

台中市全 29 區、人均 NT$1,000 以上（以 Google 地圖使用者回報每人消費為準）的餐廳清單（2026/12 核實）。

- 網頁：`docs/`（GitHub Pages 由此發布）
- 資料：`data/taichung_full_list.json`（主資料）、`台中高檔餐廳完整清單.xlsx / .csv`
- 原始 85 家清單：`data/taichung_fine_dining.json` + `scripts/build_and_validate.py`

## 更新流程（完整清單）
1. `python3 scripts/full_list/build.py` → `data/taichung_full_list_base.json`
2. `python3 scripts/full_list/enrich.py data/taichung_full_list_base.json data/gmaps_details.json data/menus.tsv data/taichung_full_list.json`（併入 Google 地圖商家資料與菜單連結）
3. `python3 scripts/full_list/enrich2.py data/taichung_full_list.json data/search_facts.json data/google_price.json data/taichung_full_list.json`（必須接在第 2 步之後執行；套用 Google 每人消費、開酒、包廂、兒童、訂位方式與難度、米其林／500盤；歇業與人均未達 NT$1,000 者移到避雷名單）
4. `cd data && python3 ../scripts/full_list/export.py && mv 台中高檔餐廳完整清單.* ..`（輸出 xlsx / csv）
5. `python3 scripts/full_list/site.py data/taichung_full_list.json docs`（輸出網頁資料）

改資料請改 JSON / menus.tsv 再重跑，不要直接改 csv / xlsx。

菜單連結優先序：官網菜單頁 → inline 訂位頁 → Google 地圖菜單照片。


## 人均（price_pp）計算法（2026-12-14 起以 Google 為準）
- `data/google_price.json`：Google 地圖「每人消費金額」使用者回報區間（lo／hi／回報人數），2026-12-14 逐家擷取。
- 有上下限的區間：取中位（例：NT$1,000–2,000 → 1,500）。中位 < NT$1,000 移出（「未達門檻」）。
- Google 只標「超過 NT$2,000」：人均取 max(2,000, 菜單估算)，用菜單細分 2–3k／3–5k／5k+。
- Google 無資料：沿用菜單估算（最低晚餐套餐 +10% 服務費；雙人套餐 ÷2），來源照舊標註。
- `data/search_facts.json`：2026-12-14 Google 搜尋 AI 摘要逐家人工審核結果（其 price_pp 為菜單估算）。
