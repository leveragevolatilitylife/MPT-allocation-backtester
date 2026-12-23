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

`.github/workflows/weekly-update-data.yml` 由 cron-job.org 每週六 12:00（台北）以 `workflow_dispatch` API 觸發（body：`{"ref":"main","inputs":{"dry_run":"false"}}`，token 需 Actions: Read and write），執行 `scripts/update_multi_strategy_data.py`，
把 `multi_strategy_data.xlsx` 補到各來源「都已有資料」的最新交易日，驗證通過後直接 commit 到 `main`（Pages 隨之更新）。

| 來源 repo（私有） | 提供的欄位 |
| --- | --- |
| backtest-weekly-update `data` 分支 · Hybrid 檔 | Hybrid III / II / Hybrid、VIX Rotation+BTD、60MA+BIAS、B&H 00631L / 00635U |
| backtest-weekly-update `data` 分支 · TWN VIX 檔 | 00631L/Cash、00713 系列、2546、B&H 2330 / 0050 / 00713 |
| volatility-thermometer-model `main` | Strategic Tail Risk（×1.3 為 1.3×報酬 − 2.5%/252） |
| stock-data-collection `data` 分支 | SPY 收盤價 → B&H SPY、SPY 1.3x |
| Leverage-B-H-Backtester `main`（公開） | 欄 10「00713 2.00x 質押3.92% 區間190-210%」、欄 17「Strategic Tail Risk 1.50x CHF融資Pro 區間1.3-1.8x」：用該 repo 的引擎與 `exports/presets/*.json` 現場重算 |

**還原欄的算法（2026-12-23 起）**：B&H 0050 / 2330 / 2546 / 00713 (還原)，以及 00713 2x Daily Rebalance(還原)、00713 2x Without Rebalance(還原) 改用
「股利再投入」總報酬：r_t ＝（股價_t ＋ 現金股利_t）／股價_{t−1} − 1，股價與股利取自 TWN VIX 檔各還原股價分頁的 B、C 欄。
該檔 D 欄「股價＋累積股利」的加法還原等於股利領現金不再投入，而且累積股利越多，每日漲跌被壓得越小，會低估後期的報酬與波動，不再使用。
00713 2x 兩欄沿用來源分頁的槓桿與利率參數與公式（利率 ÷ 252 每交易日計息、無交易成本），只把標的報酬換成總報酬。
2546 另依核對結果修正股價序列提前回溯股票股利造成的跳動（`FIX_2546`）、除息日用實際除息前價（`DIV_2546`），2026-08-10 的 0.12 股股票股利另計（`STOCK_2546`）；
新的除權息要補在這三個表（槓桿存股回測平台的 `scripts/build_data.py` 有同一份表）。

**增減欄位**：Strategies 分頁的欄位順序寫死在腳本的 `SRC`／`TR_SHEET`／`LEV713`／`EXT`／`BENCH`，欄位數不符時腳本會直接停止。
要再加槓桿存股回測平台的序列：在該平台網頁「下載設定檔」，放進那個 repo 的 `exports/presets/`，並把欄位標題（= 設定檔的 `seriesName`）加到本檔 Strategies、更新 `EXT` 與欄位索引。

- 各來源更新進度不同，新增日期取「各來源最新日的最小值」；晚到的來源只會讓當週少補幾天，下週自動補上。
- 只在最上方插入新列，既有儲存格（含 T 欄 RANDBETWEEN 公式快取值）逐字不動。
- **驗證擋下更新時**（exit 2，代表來源歷史被回溯修改或對不上）：先查原因，不要用 `--force`。確認來源才是對的欄位後，可手動用
  `--rebuild 2,5,12,14,15`（欄位索引為 Strategies 欄）以來源改寫既有儲存格再補新列；寫完會逐格驗證「只有指定欄位、且為來源值的儲存格被改」。
  欄 14（Barometer）只改來源涵蓋的日期，欄 15 隨欄 14 重算。排程本身不會自動 rebuild。
- 寫入前會拿目前檔案最近 10 列重算驗證各欄來源對照；對不上就中止、不 commit（workflow 顯示失敗）。
- **一次性設定**：本 repo Settings → Secrets and variables → Actions 新增 `SOURCE_REPOS_TOKEN`（fine-grained PAT，
  對上述 3 個私有 repo 授權 Contents: Read-only）。第一次建議用 Actions → weekly-update-data → Run workflow（dry_run=true）
  檢查 artifact，確認沒問題再讓排程自動 commit。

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
- 「配置績效總覽」分頁最下方新增「動態資產配置報酬分布分析」：同樣的分布分析套用在動態配置，可切換靜態配置、等權重與 Benchmark 對照。
- 「定期定額」分頁：以評估期間日報酬模擬每年／半年／季／月（每期第一個交易日收盤）固定投入，可設初始本金與每筆成本；輸出累計投入、期末資產、倍數、XIRR、市值最大回撤、同額單筆投入對照，「定期定額 vs 一次全部投入」同一筆總資金對照（未投入部分放現金）的總報酬率、年化報酬、年化標準差與最大回撤，以及 3／5 年滾動起點的 XIRR 中位、最差與虧損比例。標的為動態／靜態配置、等權重與已選 Benchmark。
