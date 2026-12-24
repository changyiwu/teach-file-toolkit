# file-toolkit｜老師的教學檔案處理工具包

`file-toolkit` 是一套給教學現場老師使用的檔案處理工具包，涵蓋 Word、Excel、PowerPoint、PDF、圖片、圖表、QR Code 與教材轉 Markdown。

## 📦 這個資料夾有什麼

| 檔案 | 說明 |
|------|------|
| [`教學檔案處理_工具列表.md`](教學檔案處理_工具列表.md) | 工具地圖：痛點／套件／可以直接複製給 Agent 的一句話 |
| [`AGENT_SETUP_教學檔案處理工具包.md`](AGENT_SETUP_教學檔案處理工具包.md) | 給 AI Agent 讀的安裝指南：核心清單、選裝套件、系統工具都在這份 |
| [`install_windows.ps1`](install_windows.ps1) | **Windows 專屬**的核心工具自動安裝與驗證腳本（macOS 走 `skills/file-toolkit/scripts/` 底下那兩支） |
| [`requirements-core.txt`](requirements-core.txt) | 已篩選的核心 Python 套件清單 |
| [`verify_core.py`](verify_core.py) | 核心套件匯入與檔案處理煙霧測試 |
| [`skills/file-toolkit/`](skills/file-toolkit/) | 把上述能力打包成的 Agent 技能（`SKILL.md`＋環境腳本＋五份 recipe） |

## 🚀 安裝核心工具

把 [`AGENT_SETUP_教學檔案處理工具包.md`](AGENT_SETUP_教學檔案處理工具包.md) 交給你的 AI Agent，然後說：

> 「讀這份檔案，只安裝裡面的核心工具，選用工具先不要裝。」

Agent 會以 Python 3.12 建立共用環境（與技能同一份，不建在這個 repo 裡）、安裝 12 項核心工具並驗證。核心流程會自動安裝 Tesseract OCR、英文／方向／繁中模型，並驗證 `docx2pdf`；電腦必須已安裝有授權的 Microsoft Word。影音與進階 Office 自動化工具不會自動安裝。

環境的架構依電腦自動決定：

| 電腦 | 建出的環境 |
|---|---|
| Windows x64 | x64 Python |
| Windows on ARM（Snapdragon、RTX Spark） | 先試原生 ARM64；裝不起來或被 Smart App Control 擋，自動改用 x64（靠 Prism 模擬） |
| macOS M 晶片 | 原生 arm64 Python |

Windows on ARM 退回 x64 之後，過一陣子（Smart App Control 的信譽會隨時間累積）可以重試原生 ARM64。沒通過的話，原本的 x64 環境會原封不動留著：

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File skills/file-toolkit/scripts/ensure_env.ps1 -RetryNative
```

共用環境兩個平台放在同一個位置 `~/.local/share/file-toolkit/.venv`（Windows 即 `%USERPROFILE%\.local\share\file-toolkit\.venv`）；系統工具 Windows 用 WinGet、macOS 用 Homebrew 安裝。

也可以直接執行：

```powershell
# Windows
pwsh -NoProfile -ExecutionPolicy Bypass -File "./install_windows.ps1"
```

```powershell
# macOS（install_windows.ps1 是 Windows 專屬，mac 走這兩支跨平台腳本）
pwsh -File skills/file-toolkit/scripts/ensure_env.ps1
pwsh -File skills/file-toolkit/scripts/ensure_ocr.ps1
```

> - 兩個平台都要用 PowerShell 7（`pwsh`），不要用 Windows 內建的 `powershell.exe`（5.1 會把腳本裡的中文讀成亂碼）。Windows 用 `winget install Microsoft.PowerShell`、macOS 用 `brew install --cask powershell` 安裝。
> - `install_windows.ps1` 只是把 `skills/file-toolkit/scripts/` 那兩支串起來再加上驗證，所以兩個平台裝出來的環境是同一套清單。
> - Word 轉 PDF 兩個平台都可用：`docx2pdf` 在 Windows 走 COM、在 macOS 走 AppleScript，**兩邊都要求裝桌面版 Word**。
> - Claude Code、Codex App、Antigravity、OpenCode 在 Windows 原生模式與 macOS 都可使用。若 OpenCode 跑在 WSL，需在 WSL 另建 Linux Python 環境，不能共用 Windows 的 venv。

## 🤖 當成 Agent 技能使用

[`skills/file-toolkit/`](skills/file-toolkit/) 把這些能力包成一個可安裝的技能（安裝名 `file-toolkit`）。安裝後，直接對 Agent 說
「把這些 PDF 合併」「用這份名單套印獎狀」「這份掃描 PDF 做 OCR」，它會自己備好環境、挑對寫法並輸出到 `output/`。

- 技能會自動尋找可用環境：`FILE_TOOLKIT_PYTHON` → 專案 `.venv` → 共用環境 `~/.local/share/file-toolkit/.venv`（都沒有就用 `uv` 建立）
- 五份 recipe（Word／Excel／PPT／PDF／其他）內的程式碼都經過實測
- 一律輸出新檔，不覆蓋老師的原始教材

## 🧰 工具清單速覽

工具涵蓋套印獎狀、出考卷、成績分析、教材轉簡報、PDF 合併與浮水印、掃描講義 OCR 等常見教學工作。完整內容請參考上方工具清單。

---

> 歡迎自由下載、分享、改作。
> 原始內容出自原作者三師爸，本專案為修改版本。
