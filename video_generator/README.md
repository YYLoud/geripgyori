---
title: PGY 老年醫學 Orientation 影片產生器
emoji: 🎬
colorFrom: blue
colorTo: teal
sdk: docker
app_port: 7860
---

# PGY 老年醫學 Orientation 9:16 影片產生器

將 **Orientation 手冊**、**月度教學活動表**（`.docx`）自動轉換為 **9:16 直式短片（1080×1920）**，使用免費台灣口音 `edge-tts` 自動配音，並同步產生與燒錄繁體中文字幕（可直接上傳 LINE 群組觀看，同步匯出 `.srt`）。

---

## 0. 最簡單用法：開啟網頁介面（推薦）

1. 直接雙擊資料夾內的 **`啟動影片產生器.bat`**（或在終端機執行 `python video_generator/server.py`）。
2. 瀏覽器會自動開啟 `http://127.0.0.1:8765/`：
   - **步驟 1**：拖曳上傳當月 Orientation 手冊、教學活動表、院外訓練 `.docx`（未上傳 Orientation 時可勾選使用內建新光老醫預設內容）。
   - **步驟 2**：即時預覽每一頁 9:16 畫面、更換配色主題、調整男女聲線與語速、直接在畫面上修改每頁旁白講稿；若超過 LINE 5 分鐘上限可一鍵拆成兩支短片。
   - **步驟 3**：按下「開始產生 9:16 內建字幕影片」，完成後可直接在網頁試看並下載已燒錄字幕的 `.mp4`。
   - **資料夾與檔案管理**：下方「已產出影片紀錄」支援點擊**「選擇資料夾...」**自訂輸出位置（設定會自動記住），也可直接一鍵**刪除**不再需要的舊影片（連同同名 `.srt` 與分鏡 `.json`）。

---

## 1. 初次安裝（只需執行一次）

```powershell
pip install -r video_generator/requirements.txt
```

> 使用 Windows 內建的微軟正黑體（`msjhbd.ttc` / `msjh.ttc`）與 `imageio-ffmpeg` 隨附的 `ffmpeg`，不需額外手動安裝軟體。

---

## 2. 每月一鍵產片指令

### A. 使用「預設 Orientation ＋ 當月教學活動表」
```powershell
python video_generator/generate_video.py `
  --include-orientation `
  --schedule "115年10月_老年醫學科教學活動表.docx" `
  --output "video_generator/output/115年10月_PGY_Orientation_9x16.mp4"
```

### B. 同時帶入自訂 Orientation 與院外訓練 `.docx`
```powershell
python video_generator/generate_video.py `
  --orientation "你的Orientation手冊.docx" `
  --schedule "115年10月_老年醫學科教學活動表.docx" `
  --outreach "院外訓練Orientation.docx" `
  --output "video_generator/output/115年10月_完整版_9x16.mp4"
```

---

## 3. 自訂講稿與進階選項

### 先匯出腳本微調講稿，再產出影片
```powershell
# 1) 只匯出分鏡與講稿 JSON
python video_generator/generate_video.py `
  --include-orientation `
  --schedule "115年10月_老年醫學科教學活動表.docx" `
  --export-script-only `
  --output "video_generator/output/115年10月.mp4"

# 2) 用編輯器修改 video_generator/output/115年10月_storyboard.json 中的 "narration"

# 3) 依修改後的腳本直接產出影片
python video_generator/generate_video.py `
  --script-json "video_generator/output/115年10月_storyboard.json" `
  --output "video_generator/output/115年10月_自訂版_9x16.mp4"
```

### 常用參數
- `--voice`：更換台灣口音語音
  - `zh-TW-HsiaoChenNeural`（預設，親切女聲）
  - `zh-TW-YunJheNeural`（沉穩男聲）
  - `zh-TW-HsiaoYuNeural`（柔和女聲）
- `--rate`：調整語速（預設 `+5%`，可設 `+0%`、`-5%`、`+10%`）
- `--theme`：切換版面配色（`coral` 活力暖陽 / `ocean` 新光亮彩 / `mint` 清新薄荷）

### 醫學縮寫發音對照表
可在 [pronunciation.json](pronunciation.json) 增減對照詞：
- `tts_replace`：送給語音合成前的發音提示（例如 `CGA` → `C G A`、`V/S` → `生命徵象`）
- `subtitle_restore`：字幕顯示時還原成標準縮寫（例如 `C G A` → `CGA`）
