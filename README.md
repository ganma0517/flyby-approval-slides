# Rally or Accountability? — 研討會投影片（HTML 版）

Taiwanese Public Reactions to Chinese Military Aircraft Incursions
Wen-Cheng Lin / Sunny Chao / Wen-Chin Wu（Academia Sinica）
2026 年臺灣政治學會年會，2026-11-13，共 20 頁。

線上閱讀：<https://ganma0517.github.io/flyby-approval-slides/>

操作：`←` `→` 換頁、`Home` / `End` 跳首末頁、右上下拉選單跳頁；列印可一次輸出全部 20 頁。
單一 HTML 檔，圖檔全部內嵌，離線亦可開啟。

## 內容界線

本頁只呈現**聚合層級**的估計結果與圖表，與年會公開發表的版本一致。所用的個體層調查微資料
受存取條款限制，不在本 repo 內，也不提供下載；完整方法與樣本說明以投稿中的手稿為準。

## tools/pptx_to_html.py

把簡報 `.pptx` 轉成這種單檔 HTML 的轉換器，純標準函式庫，不需要 python-pptx：

```bash
python3 tools/pptx_to_html.py <in.pptx> <out.html> --fig-dir <figs> --title "<標題>"
```

直接讀 OOXML 幾何，用原始 EMU 座標重畫絕對定位的 HTML——文字以 `cqw` 隨容器縮放，線與橢圓
各自一層全頁 SVG 以保留 z-order，字級、顏色、行距、對齊、箭頭全部沿用檔案裡的值，不是截圖。
適用於由矩形／線／橢圓／文字框組成、無表格、無群組、無旋轉的簡報。

存成 EMF 的向量圖無法在 macOS 上直接解碼，改從同一份 PDF 對應頁裁切：先用 `pdftotext -bbox`
取數個已知 EMU 座標的文字回歸出仿射參數，再以 `pdftoppm -r 300` 搭配 `magick -crop` 取圖。
仿射參數隨匯出來源而異，每份簡報都要重算。
