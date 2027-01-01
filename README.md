# 量化資產配置回測平台 — GitHub Pages 部署說明

這個資料夾就是要上傳到新 GitHub repo 的全部內容：

```
index.html                  ← 回測平台本體（開啟網站看到的頁面）
multi_strategy_data.xlsx    ← 預設資料（網站開啟時會自動載入這份檔案）
gk_sop.html                 ← GK 護欄動態提領操作 SOP（平台 GK 分頁有連結；網址：/gk_sop.html）
allocation_methods.html     ← 配置方法互動教學（等權重、凱利、MPT、IVW、ERC、CVaR、CDaR、HRP；側欄與首頁說明有連結）
```

網頁載入時會自動用瀏覽器的 `fetch()` 去讀取**同一個資料夾**裡檔名完全是
`multi_strategy_data.xlsx` 的檔案，自動解析、自動把所有策略/Benchmark 加入
清單並能直接按「執行回測」。側欄的「📤 上傳 / 更換 Excel」小按鈕保留著，用來
**暫時**換一份資料測試用；重新整理頁面就會還原成預設資料，不會動到 repo 裡的
檔案。

---

## 一、第一次部署（全程網頁操作，不需要裝 git）

1. 登入 GitHub → 右上角「+」→ **New repository**。
   - Repository name 自訂，例如 `mpt-allocation-backtester`
   - Public（GitHub Pages 的免費方案需要 Public repo，除非你有 GitHub Pro/Team）
   - 其他選項保持預設，直接 **Create repository**
2. 進入剛建立的空 repo 頁面，點 **uploading an existing file**（或 Add file →
   Upload files）。
3. 把這個資料夾裡的 `index.html` 和 `multi_strategy_data.xlsx` **兩個檔案一起**
   拖進去上傳（檔名、大小寫都不要改），下方填寫 commit 訊息，按
   **Commit changes**。
4. 進入 repo 的 **Settings** → 左側選單 **Pages**。
5. 「Build and deployment」→ Source 選 **Deploy from a branch**；
   Branch 選 **main**，資料夾選 **/(root)**，按 **Save**。
6. 等 1～2 分鐘，重新整理這個 Pages 設定頁，上方會出現網站網址，格式是：
   `https://<你的帳號>.github.io/<repo名稱>/`
   點進去就是可以分享給別人看的正式網址。

---

## 二、之後要更新「預設資料」

不用改任何程式碼，只要在 GitHub 網頁上把 `multi_strategy_data.xlsx` 換成新版本：

1. 打開 repo，點進 `multi_strategy_data.xlsx` 這個檔案。
2. 右上角垃圾桶旁邊有個鉛筆/上傳圖示，或直接回到 repo 根目錄按
   **Add file → Upload files**，把新的 Excel 檔案拖進去（**檔名務必維持
   `multi_strategy_data.xlsx`，不能改名**，否則網站會抓不到它）。
3. 上傳後 GitHub 會提示「這個檔案已存在，是否取代」，確認取代即可，再按
   **Commit changes**。
4. 等 1～3 分鐘讓 GitHub Pages 重新部署（GitHub 的 CDN 偶爾會快取舊檔案，
   如果重新整理網頁後資料還是舊的，可以強制重新整理：
   Windows/Linux 按 `Ctrl+Shift+R`，Mac 按 `Cmd+Shift+R`）。
5. 之後任何人打開網站網址，看到的都會是這份新資料 — 不需要每個人自己手動上傳。

> Excel 內部結構需維持「Strategies」「Benchmarks」兩個工作表名稱，
> 第一欄為日期、其餘欄位為各策略/Benchmark 的日報酬率，和目前這份檔案的格式一致即可。

---

## 三、側欄「上傳 / 更換 Excel」小按鈕的用途

這個按鈕 **不會** 改到 GitHub 上的預設資料，只在你當下瀏覽器分頁裡暫時替換，
適合用來：

- 測試還沒確定要不要正式換上去的新版資料
- 跟朋友/自己做臨時的一次性回測，不想動到正式網站的預設資料

重新整理頁面（或別人重新打開這個網址）就會自動變回讀取 repo 裡的
`multi_strategy_data.xlsx`。想讓所有訪客都看到新資料，請用上面「二、更新預設資料」
的方法正式取代檔案。

---

## 四、常見問題

**Q: 打開網站一直顯示「尚未載入（請上傳 .xlsx）」？**
A: 通常是 `multi_strategy_data.xlsx` 沒有跟 `index.html` 放在同一層資料夾，
或檔名打錯字／大小寫不同（GitHub Pages 的伺服器對檔名大小寫敏感）。回到 repo
確認根目錄裡兩個檔案都在，檔名完全是 `index.html` 與 `multi_strategy_data.xlsx`。

**Q: 可以用自訂網域嗎？**
A: 可以，在同一個 Settings → Pages 頁面的 Custom domain 欄位設定，並依指示
到你的網域商那邊加一筆 DNS 紀錄即可，之後網站網址就會變成你的網域。


---

## 每週自動更新資料

`multi_strategy_data.xlsx` 由 **`strategies.yml`（欄位清單）** 決定：每週 `.github/workflows/weekly-update-data.yml` 執行
`scripts/build_multi_strategy_data.py`，依清單「整份重新產生」Strategies／Benchmarks 兩張表，再和上一版逐格比對後 commit 到 `main`（Pages 隨之更新）。
由 cron-job.org 每週六 12:00（台北）以 `workflow_dispatch` API 觸發（body：`{"ref":"main","inputs":{"dry_run":"false"}}`，token 需 Actions: Read and write）。
**不要再手動上傳或修改 Excel**，要改欄位請改 `strategies.yml`。

### 增減策略
- **新增**：在 `strategies.yml` 的 `strategies` 加一筆（`id`、`title`、`source`），放在想要的位置；下次執行就會出現在資料檔。
  來源沒有資料的日子（例如上市前）依 `fill` 補：`keep`＝沿用上一版（新欄位沒有上一版，等於 0）、`zero`＝0。
- **剔除**：刪掉那一筆（Benchmarks 用到的話也從 `benchmarks` 拿掉）。
- **槓桿存股類策略**：在[槓桿存股回測平台](https://leveragevolatilitylife.github.io/Leverage-B-H-Backtester/)調好參數 →「下載設定檔」→ 放進該 repo 的 `exports/presets/<檔名>.json`
  → 在這裡加 `source: {type: lev_preset, preset: <檔名>}`，`title` 要等於設定檔的 `seriesName`。workflow 會用平台同一份引擎現場重算。
- 來源類型與欄位說明寫在 `strategies.yml` 檔頭；資料檔另有「欄位說明」分頁列出每欄的來源與起始日。

### 和上一版比對（閘門）
- 舊日期的值被改到（差 > 1e-9）的欄位，預設**不輸出、workflow 失敗**，Summary 與 artifact 的 `report.md` 會列出欄位、格數、期間與最大差。
- 確認來源才是對的：Run workflow 時在 `accept` 填欄位 id（逗號分隔）放行一次。
- 暫時不想處理：在 `hold` 填欄位 id，舊日期沿用上一版、只補新日期（衍生欄跟著暫緩）。
- 新增日期取「各來源最新日的最小值」；晚到的來源只會讓當週少補幾天，下週自動補上。

| 來源 repo | 用途 |
| --- | --- |
| backtest-weekly-update `data` 分支 · Hybrid 檔 | Hybrid IV／III／II／Hybrid、VIX Rotation+BTD、60MA+BIAS、B&H 00631L／00635U |
| backtest-weekly-update `data` 分支 · TWN VIX 檔 | 00631L/Cash、00713 系列、B&H 2546／2330／0050／00713（還原） |
| volatility-thermometer-model `main` | Strategic Tail Risk 的 VTS 訊號實際回測（Barometer 模型，2025-05-29 起） |
| stock-data-collection `data` 分支 | SPY 收盤價 |

SPY 與 Strategic Tail Risk 是美股日報酬，資料檔用台股日曆：每個台股交易日放進「上一個台股交易日之後、到當天為止」所有美股交易日的複利報酬，台股休市而美股有開盤的報酬會併入下一個台股交易日（例如 2025-04-07 的 SPY 包含 4/3、4/4、4/7 三天，−10.6%）。
| Leverage-B-H-Backtester `main`（公開） | `data/strs_backtest.csv`：Strategic Tail Risk 自建回測（2025-05-28 以前，`scripts/import_strs.py` 從 STRS_*.xlsx 產生）；`lev_preset` 欄位（00713 2.00x 質押、SPY 1.30x 瑞郎融資、Strategic Tail Risk 1.30x／1.50x 瑞郎融資） |

**還原欄的算法（2026-12-23 起）**：B&H 0050／2330／2546／00713 (還原) 與 00713 2x 兩欄（還原）用「股利再投入」總報酬：
r_t ＝（股價_t ＋ 現金股利_t）／股價_{t−1} − 1，股價與股利取自 TWN VIX 檔各還原股價分頁的 B、C 欄（該檔 D 欄的「股價＋累積股利」加法還原會低估報酬與波動，不再使用）。
00713 2x 兩欄沿用來源分頁的公式與參數（利率 ÷ 252 每交易日、無交易成本），只把標的換成總報酬。
2546 另依核對結果修正股價序列提前回溯股票股利造成的跳動、除息日用實際除息前價、2026-08-10 的 0.12 股股票股利另計；
新的除權息要補在 `build_multi_strategy_data.py` 的 `FIX_2546`／`DIV_2546`／`STOCK_2546`（槓桿存股回測平台的 `scripts/build_data.py` 有同一份表）。

- **一次性設定**：Settings → Secrets and variables → Actions 的 `SOURCE_REPOS_TOKEN`（fine-grained PAT，對上述 3 個私有 repo 授權 Contents: Read-only）。

### 本機執行
```
pip install openpyxl pandas pyyaml
python3 scripts/build_multi_strategy_data.py --target multi_strategy_data.xlsx \
  --hybrid 00631L_00635U_MARSVRS_Hybrid.xlsx --twn 台股波動率輪換策略回測__TWN_Stocks_VIX_Strategy_.xlsx \
  --barometer Volatility_Barometer_model.xlsx --stock Stock_data_collection.xlsx \
  --strs ../Leverage-B-H-Backtester/data/strs_backtest.csv --lev-exports ../Leverage-B-H-Backtester/exports --output out.xlsx --report report.md [--accept id,...] [--hold id,...]
```
結束碼：0＝有變動並已輸出、10＝與上一版相同、2＝有未放行的歷史變動。

---

## 五、可切換配置方法

側欄「03 配置方法與回測核心參數」可以選擇配置方法。所有方法共用同一套滾動回測引擎：在每年／每半年／每季／每兩個月／每月的第一個交易日（再平衡週期）用前 M 天（回顧視窗）的資料重算目標權重，之間讓權重隨報酬漂移。PBO／DSR、WFA、蒙地卡羅與 GK 分析都會套用目前選的方法。

| 方法 | 目標 | 方法參數 | 上下限 |
|---|---|---|---|
| MPT | 最大化 μ′w − (λ/2)·w′Σw，總和 = 總槓桿 | λ | 一律套用 |
| 固定比例 | 每次再平衡回到自訂比例（自動正規化） | 各策略權重 | 不套用 |
| 等權重 | 1/N | — | 可開關（開啟時投影到可行區間） |
| 凱利 | 最大化 μ′w − w′Σw／(2c)，總曝險 ≤ 總槓桿，剩餘視為現金（報酬 0） | 凱利比例 c | 可開關 |
| HRP | 層級風險平價（López de Prado 2016）：相關距離分群 → 準對角化 → 遞迴二分 | 連結方式（single／complete／average） | 可開關 |
| CVaR | 最小化歷史模擬 CVaR（Rockafellar–Uryasev），可加報酬權衡 −κ·μ′w | 信賴水準 α、κ | 可開關 |
| CDaR | 最小化視窗內條件回撤風險（Chekhlov–Uryasev–Zabarankin 2005），可加報酬權衡 −κ·μ′w | 信賴水準 α、κ | 可開關 |

注意：
- 凱利的最佳槓桿常大於 1。總槓桿上限設 1 時通常會被上限卡住，結果接近 MPT。
- HRP 會把波動幾乎為 0 的資產（如 Cash）排除在分群外，只給下限。
- CVaR、CDaR 每次再平衡要迭代求解，比其他方法慢（CDaR 最慢）；開 PBO／WFA 時請縮小參數網格。CDaR 建議回顧視窗 500 日以上。
- 「效率前緣」分頁仍是 MPT 的均值–變異數前緣，與選擇的方法無關。
- 「個別策略 / 相關性」分頁新增「策略報酬分布分析」：下拉選單切換個別策略，看每日報酬直方圖疊常態曲線（含對數縱軸）、偏度與超額峰度（含去掉最差 1／3 日的穩定性檢查）、±kσ 占比、極端日數 vs 常態預期、最差 5 日與「百年一遇」門檻實際次數。方法參考 Voltima_quant《量化101 EP08》。
- 「個別策略 / 相關性」分頁新增「個別策略累積報酬走勢」與「個別策略歷史回撤曲線」：所有已選策略與 Benchmark 畫在同一張圖（Benchmark 為虛線），區間為整段回測資料期間、起點淨值 = 1；累積報酬可切換對數／線性座標，點圖例隱藏或顯示某條線時兩張圖同步。
- 配置方法選 HRP 時，「策略間歷史報酬相關係數矩陣」區塊下方會多出「HRP 階層分群」：樹狀分群示意圖（橫軸為合併距離，右側標示 HRP 原始權重）與準對角化共變異數矩陣（格內為年化共變異數、顏色為相關係數，可切換原始順序對照）。可選最近回顧視窗或全期間；分群與權重和實際配置用的是同一套計算（已以 scipy 獨立驗證合併高度、分群成員與權重）。波動近乎 0 的資產（如 Cash）不參與分群。
- 蒙地卡羅壓力測試改用「平穩區塊拔靴法」（平均區塊長度可調，預設 20 個交易日），不再假設對數常態，保留肥尾與波動聚集。分兩層並列比較：**組合層**重組動態配置的歷史日報酬；**資產層**用同一批日期重組所有候選資產（保留跨資產相關），以最近回顧視窗的真實歷史暖機後，用目前的配置方法與參數在模擬路徑上重跑動態配置，連同估計誤差與權重調整一起測。資產層可把各資產平均報酬「減半」或「歸零」，檢查沒有超額報酬時的回撤與虧損機率；路徑圖與 7 張分布圖可切換兩層。GK 護欄動態提領也改用同一套區塊拔靴法（共用區塊長度）：逐日重組動態配置的歷史日報酬，每期報酬為該期交易日的複利。
- 「配置績效總覽」分頁最下方新增「動態資產配置報酬分布分析」：同樣的分布分析套用在動態配置，可切換靜態配置、等權重與 Benchmark 對照。
- 「定期定額」分頁：以評估期間日報酬模擬每年／半年／季／月（每期第一個交易日收盤）固定投入，可設初始本金與每筆成本；輸出累計投入、期末資產、倍數、XIRR、市值最大回撤、同額單筆投入對照，「定期定額 vs 一次全部投入」同一筆總資金對照（未投入部分放現金）的總報酬率、年化報酬、年化標準差與最大回撤，以及 3／5 年滾動起點的 XIRR 中位、最差與虧損比例。標的為動態／靜態配置、等權重與已選 Benchmark。
