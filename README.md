# New Taipei House — 建案看屋檢查清單自動化

每週自動搜尋鎖定建案（見 `references/projects.md`）的公開資訊與實價登錄，
依 47 項檢查清單（`references/checklist.md`）整理成六份格式化 Excel，
並自動上傳到 Google Drive「看房」資料夾。

目前追蹤 16 案：民生新埔、敦南之森、文德好境（台北內湖）、將捷MRT（中和景平站捷運聯開共構宅）、
晴空大地（三重仁義／重陽雙重劃區）、長虹MVP（台北萬華，只看 B6）、
新濠漾4-英倫公園（新北三重，依序看 A2→B2→A10）、福容雙捷A+（新北土城頂埔，地上權）、潤泰峘翠（新北板橋江子翠）、
新濠岳（新北土城頂埔，2026-12-05 加回）、淞暘潮（台北中山，只看 D-8F／E-8F）、松陽馥麗（新北土城，最小2房）、都廳PARK（新北三重，1房15坪）、嵐庭苑（新北汐止，1房17.6坪，汐東線SB11）、星河帝寶（新北三重仁義重劃區，1房15坪）、永富御（新北汐止，嵐庭苑隔壁新成屋，最小2房27坪）。

> 汐止星野之森已於 2026-08-29 移除（周邊交通機能不便，基隆捷運仍在環評）。
> 新濠漾、新濠岳已於 2026-11-03 移除（土城人潮人流發展慢、生活機能不便）；
> 2026-11-08 依使用者要求加回新濠漾第4期英倫公園（只看 1 房），新濠岳仍維持移除。
> 2026-11-14 新增恆悅麗山；2026-11-15 依使用者要求移除恆悅麗山、美麗湖，改為新增萬象の丘、文山學、福容雙捷A+（1房至多2房）。
> 2026-11-16 依使用者要求移除合康植芯、文山學、萬象の丘。
> 2026-11-25 新增敦北序（台北松山）。
> 2026-11-29 移除敦北序，新增潤泰峘翠（板橋江子翠）；同日移除櫻花心綻，潤泰峘翠與長虹MVP B6 列為關注。
> 2026-12-05 依使用者要求加回新濠岳，新增淞暘潮（台北中山）。
> 2026-12-07 新增松陽馥麗（新北土城）、都廳PARK（新北三重）。
> 2026-12-14 新增嵐庭苑（新北汐止）。
> 2026-12-26 潤泰峘翠現場看屋：價目表、付款表、工法寫入。
> 2026-12-26 民生新埔現場看屋：報價、付款方式、配置圖寫入。
> 2026-12-28 新增星河帝寶（新北三重）、永富御（新北汐止），追蹤增為 16 案、Excel 18 欄。

## 決策卡

- Dashboard 版：https://claude.ai/artifact/4onqhtQPnzwhbMh2Q91rz9 （資料來自 `data/negotiation_cards.json`）
- 公開版（純 HTML，可從頁面的分享選單公開）：https://claude.ai/artifact/6QtDtQ3svCUiWm7oNpp6U6
  更新方式：`python3 scripts/build_public_card.py` 產生 `public/decision_card.html` 後重新發佈到同一網址

## 檔案結構

- `SKILL.md` — 完整執行指南（搜尋 → 填表 → 產生五份 Excel → 上傳 Drive → 回存 repo）
- `references/projects.md` — 追蹤的建案清單與**看屋房型條件**（要增減建案改這裡）
- `references/checklist.md` — 47 項檢查清單內容（6 大分類）
- `references/sources.md` — 搜尋來源優先順序（591、樂居、樂屋網、5168、住展…）
- `scripts/build_xlsx.py` — 把整理好的 JSON 轉成格式化 `.xlsx`；
  `--categories` 只輸出指定分類、`--slim` 縮小檔案供 Drive 上傳
- `data/projects_data_*.json` — 每輪的完整資料，下一輪的增量更新起點
- `output/` — 每輪產出的 Excel（本機留存，正式檔案在 Google Drive「看房」資料夾）

## 每週排程

Claude Code Scheduled Task（Routine）每週五 09:00（台北時間）觸發，流程為：

1. `git pull` 本分支，以 `data/` 最新 JSON 當 baseline
2. 針對每個建案搜尋最新實價登錄與各項資訊，更新 47 項清單
3. 用 `--slim --categories 1,2` / `3` / `4` / `5` / `6` 產出五份 `.xlsx`
4. 五份逐一上傳 Google Drive「看房」資料夾（ID `12wETI6GI8F5arzLwg7ZkMXd5K5P4Swi-`），
   每份核對回傳 `fileSize` 與本機大小確認未損壞，再清掉上一輪舊檔
5. JSON 與 xlsx commit 回本分支

不需人工介入；若上傳失敗會在該次任務摘要中說明原因與檔案留存位置。

## 為什麼是五份而不是一份

Google Drive 連接器只接受內嵌的 base64 檔案內容，沒有本機路徑上傳，
base64 得由模型逐字元輸出，太長會被輸出上限截斷或掉字元。

| 實測長度 | 結果 |
|---|---|
| 24,000 字元（單一 18KB 檔） | 連續四次失敗 |
| 17,204 字元 | 被擋下「not a valid base64 string」 |
| 14,128 字元 | 輸出到一半被截斷 |
| 10,000~12,000 字元 | 穩定成功 |

五份各自保留全部建案欄位，只切分項目，橫向比較不受影響。
`--slim` 再移除 xlsx 的 theme 部件（約省 18%），顯示效果不變。
建案增加導致檔案再變大時，就繼續往下拆。

## 手動觸發

對話中說「更新看屋清單」或提到任一建案名稱即可依 `SKILL.md` 手動跑一次。

## 本機產生 Excel

```bash
pip install -r requirements.txt

# 單一完整檔（適合本機看，不適合上傳 Drive）
python3 scripts/build_xlsx.py --data data/projects_data_2026-08-24.json \
  --output "output/看屋檢查清單_完整.xlsx"

# 上傳用：五份精簡檔
python3 scripts/build_xlsx.py --data data/projects_data_2026-08-24.json \
  --slim --categories 1,2 \
  --output "output/看屋檢查清單_新北建案_2026-08-24_一_基本與建商.xlsx"
```

`--categories` 省略則輸出全部六大分類。JSON 格式見 `scripts/build_xlsx.py` 檔頭註解。
