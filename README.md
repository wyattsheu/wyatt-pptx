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
