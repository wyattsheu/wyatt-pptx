# wyatt-pptx

不套固定模板時用的簡報 skill。先把論證排好、鎖定一種視覺風格，再用 Python 積木做出每一頁都能在 PowerPoint 裡直接編輯的 `.pptx`，最後檢查、渲染、看過才交付。

要照 ACM Lab 模板做的進度報告、實作報告、論文報告，請用 [acm-pptx](https://github.com/wyattsheu/acm-pptx)。

## 它做什麼

1. **先問清楚**：聽眾是誰、要他們做什麼、多長、現場講還是自己讀、手上有什麼素材。
2. **選骨架**：結論先行、說故事、逐步講解、狀態簡報、成果展示；論文報告依論文類型排順序（`references/skeletons.md`）。
3. **先寫標題**：每一頁的標題都是一個主張，連起來讀就是整份簡報的故事。
4. **鎖定風格**：八種主題擇一，整份不混用。不確定就跑 `preview_themes.py`，直接看圖選。
5. **用積木組頁**：卡片、大數字、前後對照、流程、時間軸、分層架構、熱圖、表格、原生圖表、圖片、引言、程式碼。
6. **檢查與渲染**：`qa.py` 抓溢出、重疊、字太小、對比不足、術語不一致；`render.py` 輸出每頁圖片與總覽圖。

## 選用的精修流程（v0.2.0）

簡報做完後，如果覺得版面還是太制式、想再設計一次，可以請 agent 跑精修流程。**預設不會執行**，一般的建置流程完全不變。

```bash
R=~/.claude/skills/wyatt-pptx/scripts/refine.py
python $R snapshot talk.pptx --src deck.py --mode redesign   # 封存 V1，產生 talk-refine/
python $R plan    talk-refine                                # 檢查逐頁審查計畫 review.json
WP_OUT_DIR=talk-refine/v2 python talk-refine/v2/deck.py      # 重建修改過的副本
python $R compare talk-refine                                # V1 與 V2 比對內容
python $R pairs   talk-refine                                # 有變動的頁面，V1 | V2 並排渲染
python $R accept  talk-refine -o talk-final.pptx             # 通過就交付 V2，否則交付 V1
```

- **V1 不會被覆寫**。簡報、sidecar 與 `deck.py` 封存在 `talk-refine/v1/`，修改只動 `v2/` 裡的副本。
- **兩種模式**：`polish` 只調樣式，不搬動內容；`redesign` 才調整整份的視覺方向與個別頁面的構圖。
- **逐頁決定** `KEEP`、`REFINE` 或 `REDESIGN`。`REDESIGN` 要寫出看得見的問題、兩個不同的構圖草案、選哪一個、哪些內容必須保留。沒問題的頁面就 `KEEP`，刻意重複的比較版面不會被要求改掉。
- **只換外觀不算重新設計**。卡片拿掉底色、圖示圓點拿掉，但內容還在原位，比對結果會標成 `cosmetic-only`。
- **內容保真閘門**：標題、講稿、數值、圖表資料與誤差線、表格儲存格、圖片與裁切、連接線、程式碼，有任何遺失或新增都會擋下 V2。要放行必須在 `review.json` 寫明使用者同意的理由。
- **從自己的簡報取風格**：`python $R profile ref1.pptx ref2.pptx -o my.profile.json` 量測參考簡報（字型、字級、配色、圖片佔比），只存統計值，不存內容；`Deck(Theme.from_profile("my.profile.json"))` 直接當主題用。私人簡報的 profile 請留在本機，不要放進公開 repo。

閘門通過代表 V1 的內容沒有遺失，不代表改寫過的句子仍然正確，也不代表版面一定比較好；這兩件事仍要看並排圖判斷。細節見 `references/refine.md`，合成範例見 `examples/refine_demo.py`。

v0.2.0 同時更新積木庫：`.wp.json` 記錄完整的主題設定（包含覆寫值與自訂主題，`qa.py` 會照實際設定檢查）、每頁的 id、講稿與各積木的輸入；`deck.slide(..., id="method")` 可為頁面命名；`WP_OUT_DIR` 可改變輸出資料夾；沒裝 PyMuPDF 時 `render.py` 改用 poppler 的 `pdftoppm`。舊的 `deck.py` 不需要修改。

## 安裝

```bash
git clone https://github.com/wyattsheu/wyatt-pptx ~/.claude/skills/wyatt-pptx
pip install python-pptx Pillow pymupdf numpy
```

Windows（PowerShell）：

```powershell
git clone https://github.com/wyattsheu/wyatt-pptx "$HOME\.claude\skills\wyatt-pptx"
pip install python-pptx Pillow pymupdf numpy
```

`render.py` 需要 LibreOffice；`figure.py`（從論文 PDF 裁圖）需要 poppler 的 `pdftoppm`。沒裝也能建簡報，只是不能自動渲染。

## 試跑

```bash
cd ~/.claude/skills/wyatt-pptx
python scripts/preview_themes.py                 # 八種主題各一頁
python examples/demo_deck.py midnight demo.pptx  # 每種積木一頁
python scripts/qa.py demo.pptx
python scripts/render.py demo.pptx               # demo-render/sheet.png
python scripts/test_wp.py                        # 測試
python scripts/test_refine.py                    # 精修流程測試
python examples/refine_demo.py v1 v1.pptx        # 精修流程的合成範例（v1 / v2 / v4 / bad）
```

## 八種主題

| 主題 | 樣子 | 適合 |
|---|---|---|
| `swiss` | 白底黑字加一個紅 | 提案、演講 |
| `paper` | 暖白、深藍、襯線標題 | 研究報告、讀書會 |
| `midnight` | 深藍底、青與琥珀 | 技術分享、demo |
| `editorial` | 米色、襯線、赤陶色 | 敘事型簡報 |
| `blueprint` | 工程藍、黃色標記 | 架構與系統講解 |
| `forest` | 白底、深綠與赭色 | 報告、教學 |
| `graphite` | 炭灰、琥珀 | 成果展示、作品集 |
| `lavender` | 白底、紫與粉、圓角 | 課堂報告、輕鬆說明 |

換品牌色：`Deck("swiss", accent="0057B8")`。

## 檔案

```
SKILL.md                 進入點：流程與硬規則
references/skeletons.md  骨架、論文類型、術語表
references/design.md     主題、字級、構圖選擇、審查清單
references/kit.md        所有呼叫與圖表規格
scripts/wp/              積木本體（theme, measure, draw, deck, blocks, charts）
scripts/qa.py            檢查
scripts/refine.py        選用的精修流程（快照、審查計畫、內容比對、交付）
scripts/semantic.py      從 .pptx 讀回內容並比對兩個版本
scripts/refine_core.py   精修流程本體
references/refine.md     精修流程說明與 review.json 欄位
examples/refine_demo.py  精修流程的合成範例
scripts/render.py        渲染成圖片
scripts/preview_themes.py 主題預覽
scripts/figure.py        從 PDF 裁論文圖（與 acm-pptx 共用）
examples/demo_deck.py    範例
assets/icons/            約 155 個圖示（Font Awesome Free，CC BY 4.0）
```

## 參考來源

做法參考了下列專案的想法，沒有複製它們的程式碼：

- [hugohe3/ppt-master](https://github.com/hugohe3/ppt-master)：動手前先確認溝通目的與論證骨架、鎖定設計規格、做完再做視覺審查。
- [Yuan1z0825/nature-skills](https://github.com/Yuan1z0825/nature-skills)：依論文類型排論證順序、術語表、交付前的版面稽核。
- [anthropics/skills](https://github.com/anthropics/skills) 的 pptx：內容、檔案、視覺三道檢查，渲染後看圖。
- [zarazhangrui/frontend-slides](https://github.com/zarazhangrui/frontend-slides)：讓人看圖選風格，而不是回答抽象問題。

圖示與 `figure.py` 來自 acm-pptx。
