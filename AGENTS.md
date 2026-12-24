# teach-file-toolkit

> 跨 Agent 的專案藍圖（AGENTS.md 開放標準），每個 session 都會讀。Claude Code 由 `CLAUDE.md` 的 `@AGENTS.md` 載入本檔。

## 專案簡介

全域技能 `file-toolkit` 的正本（`skills/file-toolkit/`）加上給初學者的安裝包：讓老師在本機批次處理 Word、Excel、PowerPoint、PDF、圖片、QR Code 與教材轉 Markdown。核心 12 個 Python 套件全部固定版本，`verify_core.py` 的通過標準是 `CORE_OK: 12/12`。這是「基本必裝」repo，別的專案直接依賴這個技能，所以技能的名稱、觸發描述、腳本的命令列介面與「最後一行印出直譯器路徑」的行為不可改壞。

## 待辦

- [ ] 在 macOS 跑一次 `verify_core.py`：繁中 OCR 測試的字型候選（PingFang／STHeiti）還沒實測

## 專案專屬規則

**文件**

- 分工：痛點對照表只在 `教學檔案處理_工具列表.md`；核心清單、選裝套件、系統工具與安裝步驟只在 `AGENT_SETUP_教學檔案處理工具包.md`；`README.md` 是給人看的入口。不要把同一張表再抄到另一份，也不要另外產生 PDF 版
- PDF 抽文字與轉圖一律用 `pypdfium2`（`scale = dpi / 72`；抽文字用 `page.get_textpage().get_text_range()`）。程式碼與文件都不要出現「用 PyMuPDF／`import fitz`」，也不要把 `PyMuPDF` 加回 `requirements-core.txt`
- `pandas`、`pdfplumber`、`xlsxwriter` 是核心套件的間接相依，文件一律寫「已隨核心安裝」，不列為選裝
- 文件裡的執行指令一律寫 `pwsh -NoProfile -ExecutionPolicy Bypass -File ...`，不寫 `powershell.exe`：5.1 會用 Big5 解讀無 BOM 的 UTF-8，中文註解吃掉下一行，腳本直接解析失敗。Agent 的權限機制擋下 `-ExecutionPolicy Bypass` 時，改在 pwsh 裡 `& "<腳本路徑>"` 執行
- `README.md` 的頻道推廣署名（頻道名、YouTube 連結、「製作：」行）不要加回來；出處說明裡「原作者三師爸」那一句不可刪

**環境腳本**

- 環境建置邏輯只寫在 `skills/file-toolkit/scripts/ensure_env.ps1` 與 `ensure_ocr.ps1`（兩支跨平台，開頭有 `$IsWindows` 的 guard）。`install_windows.ps1` 是 Windows 專屬（已列入 `.platform-ok`），只負責串接、Word 檢查與驗證，不要把安裝邏輯複製回去
- 根目錄與 `skills/file-toolkit/scripts/` 各有一份 `requirements-core.txt`（技能拷出 repo 也要能用），兩份必須逐位元組相同，`install_windows.ps1` 會檢查
- 改了腳本或套件清單，用共用環境的 python 跑 `verify_core.py`，要 `CORE_OK: 12/12`
- 共用環境建在 repo 外的 `~/.local/share/file-toolkit/.venv`，Windows 與 macOS 同一個位置。不要在 repo 內建 `.venv`：venv 寫死 base Python 的絕對路徑，跟著雲端硬碟到另一台就壞
- Windows 上要給其他程式看的東西不放 `%LOCALAPPDATA%`／`%APPDATA%`：Claude 桌面版是 MSIX 套件，從它裡面寫進 AppData 的檔案會被轉到 `Packages\Claude_*\LocalCache`，別的程式看不到。共用環境、繁中模型（`~/.local/share/file-toolkit/tessdata`，連同 `configs`／`tessconfigs`；`Program Files` 寫不進去）、uv 下載的 base Python（`~/.local/share/uv/python`）都放 `~/.local/share`。要驗證別的程式看不看得到，得從套件外起行程，不能在 Claude 裡 `Test-Path`
- 既有的共用環境不論架構、版本（3.12 以上）都重用，不要因為不是 3.12 就叫使用者刪掉
- 架構分三條路：Windows x64 建 x64；macOS Apple Silicon 建原生 arm64；Windows on ARM（RTX Spark、Snapdragon）先建原生 ARM64，裝不起來或實測被 Smart App Control 擋，就刪掉改建 x64（靠 Prism 模擬）
- 判斷被擋靠 `ensure_env.ps1` 的 `$CoreCheck`：它實際畫圖、存 PDF、渲染 PDF 頁、載入 COM。不要縮回只 `import`，被擋的 `.pyd` 多半是延遲載入的
- ARM 電腦要重試原生 ARM64 用 `ensure_env.ps1 -RetryNative`（原生沒通過會還原 x64 環境），不要叫使用者手動刪共用環境
- 原生 Windows ARM64 缺 wheel 的套件用 `overrides-win-arm64.txt` 處理，只在直譯器的 `sysconfig.get_platform()` 是 `win-arm64` 時傳給 uv。不要改寫成 `requirements-core.txt` 裡的 `platform_machine` 標記：x64 Python 在 Prism 下也回報 `ARM64`
- `ocrmypdf.ocr()` 三個平台一律加 `pdf_renderer="sandwich"`（原生 ARM64 環境沒有 `uharfbuzz`）；`ocrmypdf` 不要降回 17.12 以前（舊版需要沒有 win_arm64 wheel 的 `pi-heif`）

**Smart App Control（SAC）與其他陷阱**

- SAC 會封鎖還沒累積信譽的執行檔與原生 DLL，信譽隨版本累積，每台的開關狀態也會變。一律當場實測，不沿用舊結論，文件不寫「某台一定不行」。判斷指令：`(Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\CI\Policy').VerifiedAndReputablePolicyState`，`1` 為開啟
- 不要建議使用者關掉 SAC：關了就無法再開，要重設 Windows
- `.venv\Scripts\python.exe` 回「應用程式控制原則已封鎖此檔案」時，壞的只有 uv 寫的 45 KB 啟動器，套件與 base Python 都是好的。`ensure_env.ps1` 會用 base Python 的 `-m venv --without-pip` 就地重建入口，不要刪掉整個環境重裝
- 原生 ARM64 的套件比 x64 更容易被 SAC 擋。x64 電腦真的被擋時可改用系統 Python 的 `venv`＋`pip`，ARM 電腦不要改用 ARM64 系統 Python 自己裝
- ARM64 執行檔失敗先看結束碼：SAC 是「應用程式控制原則已封鎖此檔案」／`WinError 4551`，不是 `0xC0000005`。BtbN 的 winarm64 FFmpeg 在 RTX Spark（N1X）一啟動就崩潰，與 SAC 無關，這種機器用 `Gyan.FFmpeg`（x64）
- 測試用的環境建在短路徑：路徑超過 Windows 260 字元時，症狀是檔案明明在卻 `ModuleNotFoundError`
- `docx2pdf` 需要桌面版 Word，不支援 `python -m docx2pdf`
- `ocrmypdf` 探測選用外部程式時印出數行 `[WinError 2] 系統找不到指定的檔案。` 屬正常
- `ensure_ocr.ps1` 把 `TESSDATA_PREFIX` 設在使用者層級，同一個 session 已開的 shell 讀不到，要重開 shell 或當場再設一次

**檔案與資料**

- 不覆蓋原始教材或輸入檔，處理結果用新檔名輸出
- 學生資料只用班級代碼與座號，不存真實姓名，一律在本機處理。含個資的真實教材不要拿進 repo 測試（`_work/` 不進 git，但仍會被雲端硬碟上傳），放本機暫存區
- 工作檔（一次性腳本、裁切圖、預覽圖、測試檔）放 `_work/<日期_主題>/`，一個任務一個子資料夾；不在根目錄另開 `_work_1006`、`_test`、`tmp`，也不丟散檔。`_work/` 由 `.gitignore` 的 `_*` 排除
- 不 force push。Windows 上本 repo 的 git 設定維持 `windows.appendAtomically=false`（雲端同步資料夾需要，macOS 不必）
- 更新 Obsidian 專案筆記時，不要改 `02-知識庫/log.md`

## 工作約定

- 同步：GitHub `changyiwu/teach-file-toolkit`（公開）；Obsidian 筆記 `teach-file-toolkit/專案工作流程.md`。
- 開工先讀 `handoff.md`，收工整份重寫。它不進 git，只放下一個 session 要用的事。
- 本檔只放長期有效的規則。歷史、決策理由、踩坑經過寫 Obsidian 筆記，或看 `git log`。
- 回應與文件用繁體中文。產出放 `output/`，不進 git。
