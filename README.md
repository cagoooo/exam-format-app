# 考卷格式自動校正系統

> 📌 **建置版本：2026.12.02-5**（依據 `version.json`）

這是一個本機 Flask 網頁 APP，可上傳 `.docx` 或 `.doc` 考卷，重新套用固定頁面大小、欄數、欄距、頁邊距、表頭、字型、行距與題號縮排，輸出穩定的 `.docx`。適用單位預設為「桃園市龍潭區石門國民小學」。

## 啟動

```powershell
python app.py
```

開啟：

```text
http://127.0.0.1:5127
```

## 目前支援

- GitHub Pages 線上版：可直接上傳 Word 考卷並呼叫 Cloud Run API 轉換。
- Cloud Run API：使用 LibreOffice headless 處理 `.doc/.docx` 與 PDF 輸出。
- `.docx`：直接讀取內容並輸出校正後 Word。
- `.doc`：若本機已安裝 Microsoft Word，會透過 Word COM 自動轉為 `.docx`；若沒有 Word，請先手動另存成 `.docx`。
- 格式 profile：B4 橫式雙欄、B4 直式雙欄、B4 直式單欄、A4 橫式雙欄、A4 直式雙欄、A3 橫式雙欄、A3 直式雙欄（A3 為 297×420 mm 直放，邊界、欄距、字級沿用同名 B4 設定）。
- 模板設定：格式已外部化至 `config/profiles.json`。
- 圖片保真：讀取 DOCX media 並重新插入輸出檔，超過欄寬時等比例安全縮放。
- 表格保真：優先保留來源表格 XML，包含合併儲存格、框線、底色、對齊與表格內圖片 relationship。
- 公式保真：偵測 Word OMML 公式段落並保留原始 XML，避免公式被純文字抽取破壞。
- 注音保真：偵測國語 ruby 注音段落並保留原始 XML，避免 `<w:ruby>` 標記流失。
- 超頁診斷：分析與轉換報告會提示長段落、寬表格、大圖片、公式或注音段落等高風險跑版來源。
- 兩頁鎖定第二版：依壓縮等級調整字級、行距、欄距、頁邊距、圖片最大寬度、表格內距與表格行距。
- 轉換前後差異摘要：報告會列出系統實際套用的格式調整、圖片策略與表格策略。
- 大題不斷頁：大題標題盡量與下一段同頁，短題目段落盡量不拆行，表格列盡量不跨頁切開。
- PDF 預覽與頁數檢查：若本機 Microsoft Word 可用，轉換後會同步輸出 PDF、計算頁數並產生第一頁預覽。
- 兩頁鎖定模式：可設定目標頁數，系統會嘗試調整字級、行距、欄距與邊界。第 0 級只超出一點點時由輕到重試；超出很多時先試最重的第 3 級，放不下就直接回報「最少需要幾頁、最後一頁約用了幾成」，並在網頁上給「改成 N 頁重新轉換」按鈕（回應欄位 `page_fit`）。
- 基礎保真：保留段落中的粗體、斜體與底線。
- 批次驗證：可一次檢查五份範例檔的頁面尺寸、邊界、欄數與欄距。
- 分享預覽：已設定 favicon、Apple touch icon、PWA manifest、LINE/Facebook Open Graph 與 Twitter Card meta。
- Service Worker 更新提示：偵測到新版時會主動顯示「重新整理」提示，載入最新版本。
- 線上檔案安全：轉換結果直接隨回應傳回瀏覽器下載，伺服器上的原始檔與結果立即刪除；超過 24MB 的大檔才改用 30 分鐘有效的下載連結。
- 多人同時使用：每位老師的「清除」只清自己的檔案；LibreOffice 設定檔夾以「最後還回來的先借出」方式輪流使用（4 份），同時轉檔不互相干擾，剛熱好的那份會優先給下一位。
- 暖機：網頁打開、選好檔案時在背景呼叫 `POST /api/warmup`，伺服器先跑一次很小的轉檔熱好 LibreOffice（10 分鐘內轉過檔就直接略過），老師第一次轉檔不用多等 6～7 秒。
- 逐頁預覽：轉換後顯示 PDF 前 4 頁縮圖，點圖可放大檢查。
- 操作便利：支援拖曳上傳、轉換中顯示已等待秒數並防止重複送出、自動帶入當學期學年度、記住上次填寫的表頭欄位與版面。
- 內容保真補強：段落內換行（Shift+Enter）不再重複輸出、保留超連結文字、文字方塊原樣保留、MathType 公式與舊式圖片以圖片保留。
- LINE 內建瀏覽器開啟時，自動改用手機預設瀏覽器，方便下載 Word/PDF；Threads／臉書／IG／Messenger 內建瀏覽器會顯示可關閉的引導（Android 自動嘗試用 Chrome 開啟），關閉後頁首保留提示條。
- 連線失敗回報會附上瀏覽器原始錯誤、按下後幾秒失敗、畫面是否切到背景、手機是否顯示有網路；每筆網頁錯誤（含被 10 分鐘去重略過的）都寫進 Cloud Run 紀錄 `jsonPayload.event="client_error"`。
- 回報問題：右下角「💬 回報問題」按鈕，老師可選問題類型、寫說明與聯絡方式，送出後即時通知 Google Chat（可選擇附上版本、版面、檔名與最近錯誤，不含考卷內容）。
- 錯誤即時通知：轉檔／分析失敗、PDF 檢查失敗、伺服器未預期錯誤，以及網頁端連不上、逾時、程式錯誤，都會自動把錯誤細節送到 Google Chat；同一錯誤 10 分鐘只通知一次，並有每 IP 次數限制防洗版。
- 考卷標題（欄位 `header_mode`）：`auto` 自動判斷（預設，原檔開頭已有校名＋考試名稱、學年度或兩個以上姓名／座號類欄位就照原樣保留標題，沒有才加系統表頭）、`keep` 一定保留、`system` 換成系統表頭。保留時標題橫跨整頁、字型字級不動，只有換紙張或超出紙張時等比例調整欄寬，題目照樣重新排版；直書考卷、標題和題目做在同一個大表格的考卷整份照原排版。結果寫在回應的 `stats.header`（`kept`／`system`／`replaced`）與使用紀錄。
- Word 自動編號：重新排版時把原檔的編號設定一起帶到新文件，題號（含多層、樣式帶入、表格與公式段落、只有題號的空白題、項目符號）照原檔顯示，字型字級跟著題目文字，之後在 Word 增刪題目仍會自動重編；縮排會換算成固定長度，避免 LibreOffice 產生 PDF 時題號凸出邊界。段數記在 `stats.numbered` 與使用紀錄。測試：`python -m unittest scripts.test_auto_numbering`。
- 選檔後又在 Word 存檔也能直接轉換：電腦版 Chrome／Edge 用檔案把手（`showOpenFilePicker`、拖曳的 `getAsFileSystemHandle`）在按下按鈕時重讀最新內容；其他瀏覽器選檔當下先留一份在記憶體，讀不到時由老師選「重新選擇」或「用選檔時的內容繼續」，不會默默用舊內容。
- 檔案格式容錯：副檔名是 .docx、內容其實是舊版 .doc／RTF／網頁格式 Word 時，自動改用 LibreOffice 轉換。
- 線上端到端測試：可用腳本確認 Cloud Run API 的分析、轉換、下載仍正常。

## Google Chat 通知設定

webhook 網址只放在 GCP Secret Manager（`photopoet-ha364` 專案的 `EXAM_FORMAT_GOOGLE_CHAT_WEBHOOK_URL`），部署時以環境變數 `GOOGLE_CHAT_WEBHOOK_URL` 掛進 Cloud Run，**不要寫進原始碼**。未設定時通知只會寫進 Cloud Run 紀錄。

相關 API：`POST /api/feedback`（老師回報）、`POST /api/client-error`（網頁端錯誤）；轉檔失敗由後端自動通知。

## 來源限制（防止其他網站盜用）

所有 `POST /api/*` 只接受 `Origin` 為 `https://cagoooo.github.io` 或本機 `http://localhost`／`http://127.0.0.1`（任意埠）的請求，其餘一律回 `403 ORIGIN_NOT_ALLOWED`、伺服器不處理，並發「⛔ 被擋下的呼叫」通知（同一來源 30 分鐘一次）。Cloud Run **不要**再設定 `ALLOW_ANY_ORIGIN`（已移除）。用程式測試線上 API 時請帶 `Origin: https://cagoooo.github.io` 標頭（`scripts/e2e_online_api.py` 已內建）。

## 後端規格與使用統計

Cloud Run 服務 `exam-format-api`（`photopoet-ha364`、`asia-east1`）設定為 **2 vCPU、2GiB 記憶體**、每台同時處理 4 件、最多 3 台（2026-12-01 由 1 vCPU／1GiB 調高，因為 2～3 位老師同時轉檔時單次曾慢到 58 秒）。後端沒有 CI，先提交變更，再從專案根目錄執行以下指令，只會匯出 HEAD 清單內的檔案，新增後端資源時請同步更新清單，務必使用絕對路徑，避免子程序從其他目錄打包，若指令逾時，請先查雲端建置和正式流量再決定是否重試

```powershell
$stage = python ./scripts/stage_backend.py
if ($LASTEXITCODE -ne 0 -or !$stage -or ![IO.Path]::IsPathRooted($stage) -or !(Test-Path -LiteralPath "$stage/Dockerfile")) { throw "部署目錄檢查失敗" }
& "$HOME/.claude/skills/firebase-stack-automation/scripts/gcloud-safe.ps1" -TimeoutSec 300 -- run deploy exam-format-api "--source=$stage" --region=asia-east1 --project=photopoet-ha364 --account=ipad@mail2.smes.tyc.edu.tw --cpu=2 --memory=2Gi
```

每次分析／轉檔會寫一行 `usage analyze`／`usage convert` 的 JSON 紀錄（耗時、LibreOffice 耗時與次數、頁數、壓縮等級、檔案大小 KB、段落／表格／公式數、同時處理件數 `busy`、是否放進目標頁數 `fits`、試過的壓縮等級 `levels_tried`），暖機寫 `jsonPayload.event="warmup"`，**不含檔名、教師姓名與考卷內容**。查詢範例：

```powershell
gcloud logging read 'resource.labels.service_name="exam-format-api" AND jsonPayload.event="convert"' --project=photopoet-ha364 --account=ipad@mail2.smes.tyc.edu.tw --limit=200 --format=json
```

### 每日使用摘要（Google Chat）

Cloud Scheduler 工作 `exam-format-daily-summary`（`asia-east1`）每天 **07:30（台北）** 以 OIDC 呼叫 `POST /tasks/daily-summary`，後端用自己的服務帳戶讀 Cloud Logging，彙整**前一天**的轉檔／分析次數、耗時、最忙時段、版面、頁數鎖定、失敗原因、被擋呼叫、老師回報與近 7 天趨勢，送到同一個 Google Chat webhook。只統計從正式網站送出的請求（測試程式不算）。

- 端點只接受 `SUMMARY_INVOKER_EMAIL` 服務帳戶簽發、`aud` 等於 `SUMMARY_AUDIENCE` 的權杖，其他一律 403。
- 手動補發某一天：`gcloud scheduler jobs run exam-format-daily-summary --location=asia-east1 --project=photopoet-ha364 --account=ipad@mail2.smes.tyc.edu.tw`（預設前一天）；指定日期可在工作的 body 帶 `{"date":"YYYY-MM-DD"}`，只看內容不發送加 `"dry_run": true`。

### 三小時匿名後端摘要（Google Chat）

`POST /tasks/window-summary` 沿用每日摘要的服務帳戶、OIDC 檢查與 Google Chat webhook，把一個完整的台灣時間三小時區間（00–03、03–06…21–24）送到同一個聊天空間，讓無法登入 Cloud Console 的巡檢也能核對後端成果。

- **狀態三選一**：`OK`（有資料）、`NO_DATA`（查詢成功但沒有任何 API 呼叫）、`QUERY_FAILED`（查不到，成果未知）。
- **固定識別碼**：`EXAM3H-YYYYMMDD-HH`（HH 是起點）。同一段送成功後會在 Cloud Logging 留一筆 `jsonPayload.event="window_summary"`，重試或換機器時靠它避免重送；極少數情況（已送出但紀錄還沒查得到）仍可能重複，讀取端以同一識別碼的最後一則為準。
- **遲到日誌**：區間結束 5 分鐘後才統計；下一段會重算上一段，數字有變就附「上一段更正」，上一段沒送出就補上數字。
- **分開統計**：正式網站（Referer 是網站且不是自動化瀏覽器）、合成測試（其他非 403 呼叫）、暖機、被擋下的 403。用一般瀏覽器在正式網站手動測試仍會算進正式網站。
- **成功的意思**：成功＝HTTP 200；`Word＋PDF 齊全` 要有統計紀錄證明，沒對到的列為「無法確認」。都不代表文件內容或排版正確。
- **匿名**：只輸出數字、固定清單裡的代碼與 revision 名稱；清單外的代碼一律顯示 `OTHER`。
- 補跑某一段：body 帶 `{"window":"YYYY-MM-DDTHH"}`（29 天內）；只看內容不發送加 `"dry_run": true`。
- 測試：`python -m unittest scripts.test_window_summary`（全部用合成日誌，不連線）。

Cloud Scheduler 工作 `exam-format-window-summary`（每天 00:10 起每三小時一次，2026-12-30 核准）的建立指令如下，服務帳戶與 audience 照抄每日摘要工作，不新增權限：

```bash
gcloud scheduler jobs create http exam-format-window-summary --location=asia-east1 --project=photopoet-ha364 \
  --schedule="10 */3 * * *" --time-zone="Asia/Taipei" --http-method=POST \
  --uri="<Cloud Run 網址>/tasks/window-summary" --oidc-service-account-email="<同每日摘要>" --oidc-token-audience="<同每日摘要>" \
  --attempt-deadline=300s --max-retry-attempts=3 --min-backoff=60s
```

回退：`gcloud scheduler jobs pause exam-format-window-summary`（或 delete）即停止發送，不影響每日摘要與即時告警。

#### 巡檢代理的日誌存取（2026-12-30 決定）

**結論：雲端巡檢代理（DOT）只讀 Google Chat 的三小時摘要，不開放 Google Cloud 日誌或 CLI 登入。** 首則摘要（`EXAM3H-20261230-06`）已由 DOT 讀取，回報的數字與後端紀錄一致。

- **原因**：DOT 目前沒有可驗證、專屬的機器身分，無法使用無金鑰的身分聯邦；改用帳號登入或金鑰檔，憑證會長期留在代管環境。摘要已足夠核對後端成果。
- **分工**：DOT 發現異常時回報識別碼，由維護者以授權帳號唯讀追查。需要通知的情況：正式網站的失敗、缺 PDF、無法確認或 5xx 大於 0；到該時段第 30 分仍是 `QUERY_FAILED` 或沒收到摘要。`NO_DATA` 屬正常情況。
- **不可做**：在代管環境登入專案擁有者帳號、建立長期金鑰，或授予專案層級的 Logs Viewer／Editor／Owner（同一專案還有其他 App 的日誌）。
- **重新評估的條件**：DOT 平台能提供專屬且重建後不變的機器身分（OIDC 或雲端機器身分），或摘要經常不足以判斷異常原因。
- **屆時的方案（尚未建立，需重新核准）**：獨立 log bucket 只收 `/api/` 請求與匿名統計，遮蔽 IP、瀏覽器與錯誤原文欄位；建立專用 log view，只授予該 view 的 `roles/logging.viewAccessor` 並設定到期日。啟用前要實測其他日誌讀不到，且每日摘要不會重複計算。

### 伺服器字型（PDF 與預覽）

伺服器沒有 Windows 的標楷體，轉 PDF 時原本會落到香港字形的黑體（Noto Sans CJK HK）。2026-12-01 起 Docker 建置時安裝：

- **全字庫正楷體 TW-Kai／TW-Kai-Ext-B**：字型來源為國家發展委員會「全字庫」（https://www.cns11643.gov.tw/ ，`opendata/Fonts_Kai.zip`），依「政府資料開放授權條款－第 1 版」使用。建置時由 `scripts/install_tw_kai.py` 下載並核對 SHA-256，官方檔案更新導致檢查碼不符時建置會失敗，需重新核對後更新腳本裡的 `SHA256`。
- **字型對應** `config/fonts/99-exam-format-tw.conf`：標楷體／DFKai-SB → 全字庫正楷體；新細明體／細明體 → Noto Serif CJK TC；微軟正黑體 → Noto Sans CJK TC；其他中文優先台灣字形。

老師下載的 Word 檔仍標示「標楷體」，在 Windows 開啟時使用電腦本身的標楷體。

## 社群分享與 GitHub Pages

OG 圖片位於：

```text
static/assets/og-exam-format.png
```

favicon 與 app icon 位於：

```text
static/assets/
```

若部署到 GitHub Pages，請設定公開網址環境變數，讓 `og:image` 產生絕對網址：

```powershell
$env:PUBLIC_SITE_URL="https://cagoooo.github.io/<repo-name>/"
python app.py
```

若之後改成純靜態匯出，請保留 `static/assets/` 與 `static/manifest.webmanifest`，並確認 HTML 中 `og:image` 是完整的 `https://.../static/assets/og-exam-format.png?v=...`。

## Service Worker 版本更新

相關檔案：

```text
sw.js
version.json
static/sw-update.js
scripts/bump-version.ps1
```

更新版本號：

```powershell
.\scripts\bump-version.ps1 -Notes "描述這次更新"
```

機制：

- `sw.js` 使用 `BUILD_VERSION` 建立版本化 cache。
- `version.json` 提供前端輪詢比對。
- `static/sw-update.js` 監聽 `updatefound`、`controllerchange`、`SW_ACTIVATED`，並在偵測到新版時提示使用者重新整理。
- Flask 的 `/sw.js` 與 `/version.json` 會回傳 `no-store`，避免本機開發時被快取卡住。

## 線上網址

GitHub Pages：

```text
https://cagoooo.github.io/exam-format-app/
```

Cloud Run API：

```text
https://exam-format-api-142975838924.asia-east1.run.app
```

## 測試

```powershell
python -m py_compile app.py scripts\batch_verify_examples.py
python scripts\batch_verify_examples.py
python scripts\generate_brand_assets.py
node --check static\app.js
node --check static\sw-update.js
python scripts\e2e_online_api.py
```

若要輸出 JSON：

```powershell
python scripts\batch_verify_examples.py --json
```

## 進度與開發路線

詳細進度表、P0/P1 清單與未來功能建議請見：

```text
PROGRESS_AND_ROADMAP.md
```

## 後續可擴充

- 保留圖片、公式與注音 ruby 的進階轉換規則。
- 建立更多科目與年級專用模板。
- 加入多人登入、歷史紀錄與校內部署。

---

<!-- BEGIN:PROJECT_GUIDE -->
## 專案導覽

考卷格式自動校正系統：Word 考卷格式校正、PDF 頁數檢查與 GitHub Pages 展示頁

- 專案定位：教育科技／教學支援專案
- Repository：`cagoooo/exam-format-app`
- 可見性：公開
- 主要技術：Python、Docker
- 線上入口：<https://cagoooo.github.io/exam-format-app/>

### 可以怎麼應用

- 教師備課、課堂示範與學生自主練習
- 依年級、領域或校本課程替換內容，建立可重複使用的教學版本
- 作為教育科技活動、學習成效觀察或 AI 輔助教學的原型

這些是依目前專案定位整理的延伸方向，不代表所有情境都已內建完成；實作前請先確認現有功能與資料格式。

### 技術與專案結構

- `README.md`
- `app.py`
- `index.html`
- `scripts`

檔案結構會隨版本演進；若本節與程式碼不一致，以目前預設分支的原始碼為準。

### 本機執行

這是可直接由瀏覽器載入的靜態網站。可用任一靜態檔案伺服器預覽，例如：
```bash
python -m http.server 8000
```
接著開啟 `http://localhost:8000`。請避免直接以 `file://` 測試需要模組、請求或 Service Worker 的功能。

### 給 AI Agent 的接手指南

1. 先閱讀本 README、`AGENTS.md`（若有）、套件腳本與部署設定。
2. 先辨識教材、題庫、提示詞或設定資料的單一來源，避免只改畫面上的副本。
3. 調整內容時維持適齡、可讀性、無障礙與個資保護。
4. 修改後驗證教師操作流程、學生操作流程，以及桌機、平板、手機的可用性。
5. 不要捏造尚未存在的功能；README 與實作有落差時，應同時更新文件。
6. 提交前只納入本次任務檔案，並記錄實際執行過的驗證。

### 安全與資料注意事項

- 不要提交 `.env`、服務帳號、API 金鑰、token、學生個資或正式環境匯出資料。
- 使用 Firebase、Supabase、Google API 或其他雲端服務時，請建立自己的測試專案並套用最小權限。
- 若要公開衍生作品，請先確認程式碼、圖片、音訊、字型與教材內容的授權。

### 貢獻與客製化

歡迎依教學現場、活動或工作流程需求進行 fork／客製化。建議在變更說明中交代使用情境、主要修改、測試方式，以及是否影響資料格式或部署設定。
<!-- END:PROJECT_GUIDE -->

<!-- akai-edu-tools:backlink -->

---

## 🔗 阿凱老師教育工具集

這個專案是[阿凱老師教育工具集](https://cagoooo.github.io/Akai/)的 **#116 考卷格式自動校正系統**，由桃園市龍潭區石門國民小學阿凱老師開發。

- 工具介紹頁：[https://cagoooo.github.io/Akai/tool/116/](https://cagoooo.github.io/Akai/tool/116/)
- 線上使用：[https://cagoooo.github.io/exam-format-app/](https://cagoooo.github.io/exam-format-app/)
- 教學情境文章：[https://cagoooo.github.io/Akai/blog/exam-format-116-auto-proofreading/](https://cagoooo.github.io/Akai/blog/exam-format-116-auto-proofreading/)
- 全部工具（上百個教育工具與原始碼）：[https://cagoooo.github.io/Akai/](https://cagoooo.github.io/Akai/)

想改造成自己的版本？到上面的教學情境文章，按左下角「複製 AI 開發提示詞」，貼給 ChatGPT、Claude、Gemini 等 AI 助手，就能參考這份原始碼開始規劃。
