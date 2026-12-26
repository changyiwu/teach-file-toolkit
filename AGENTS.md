# teach-file-toolkit

> 跨 Agent 的專案藍圖（AGENTS.md 開放標準），每個 session 都會讀。Claude Code 由 `CLAUDE.md` 的 `@AGENTS.md` 載入本檔。

## 專案簡介

全域技能 `file-toolkit` 的正本（`skills/file-toolkit/`）加上給初學者的安裝包：讓老師在本機批次處理 Word、Excel、PowerPoint、PDF、圖片、QR Code 與教材轉 Markdown。核心 12 個 Python 套件全部固定版本，`verify_core.py` 的通過標準是 `CORE_OK: 12/12`。這是「基本必裝」repo，別的專案直接依賴這個技能，所以技能的名稱、觸發描述、腳本的命令列介面與「最後一行印出直譯器路徑」的行為不可改壞。

## 待辦

- [ ] 在 macOS 跑一次 `verify_core.py`：繁中 OCR 測試的字型候選（PingFang／STHeiti）還沒實測

## 動手前先讀

以下規則不在本檔、不會自動載入。做到哪一塊，就先整份讀完那一份再動手；符合好幾列就每一份都讀。

| 要做的事 | 先讀 |
|---|---|
| 改 `README.md`、`教學檔案處理_工具列表.md`、`AGENT_SETUP_教學檔案處理工具包.md`，或技能裡的 PDF 程式碼 | `docs/rules/文件.md` |
| 改 `.ps1`、`requirements-core.txt`、共用環境、OCR | `docs/rules/環境腳本.md`，加上 `docs/rules/封鎖與陷阱.md` |
| 程式被 Smart App Control 封鎖、安裝失敗、`ModuleNotFoundError`、`WinError` | `docs/rules/封鎖與陷阱.md` |

## 專案專屬規則

**文件**

- `README.md` 的頻道推廣署名（頻道名、YouTube 連結、「製作：」行）不要加回來；出處說明裡「原作者三師爸」那一句不可刪

**環境腳本**

- 共用環境建在 repo 外的 `~/.local/share/file-toolkit/.venv`，Windows 與 macOS 同一個位置。不要在 repo 內建 `.venv`：venv 寫死 base Python 的絕對路徑，跟著雲端硬碟到另一台就壞

**Smart App Control（SAC）與其他陷阱**

- 不要建議使用者關掉 SAC：關了就無法再開，要重設 Windows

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
