# MOS-Excel_Tools (v1.0-Debug)

澳門高三資訊科技 / MOS Excel 2019 (MO-200) 離線自動做題小工具。  
用 C# + WinForms 寫的，直接編譯成 Windows 內建 `.NET Framework 4.x` 單一執行檔，丟去學校電腦也能**免安裝、全離線**打開直接用（只要電腦有裝 Microsoft Excel）。

## 主要功能

- **上傳 Word + Excel 自動做完並匯出答案**
  - 支援 `.docx`、舊版 `.doc`、`.txt`，段落、編號列表、Word 表格、文字方塊都會自動整理成逐行題目。
  - 支援直接把檔案或整個練習資料夾拖進視窗。
- **附屬資料檔掛載**
  - 像 MOS1 需要匯入 `新甄選.txt`，或者題目要插入 `.png` / `.jpg` 圖片，都可以在「附屬資料檔」多選或拖入掛載（同資料夾的 `.txt`/`.csv`/圖片也會自動掛上）。
- **自然語言識別 + 自動糾偏**
  - 先讀取 `.xlsx` 裡的工作表名、欄位名和定義名稱，就算題目沒寫括號、或者有常見錯別字（例如 `經營管理`→`經管管理`、`一0五年`→希臘字母 `一Ο五年`、繁簡體混寫）也能對上。
  - 同時支援 Excel 表格（`ListObject`）與一般儲存格範圍。
- **單題容錯不中斷 + 0 錯誤校驗**
  - 逐題在日誌印出 `已完成` / `已跳過` / `失敗已跳過`，遇到不會做的題目會直接跳過繼續做下一題，不會整份卡死。
  - 做完自動掃描整份活頁簿有沒有 `#REF!` / `#NAME?` / `#VALUE!` 等公式錯誤。
- **一鍵清空 / 強制中止**
  - 紅色按鈕可以馬上清空介面，如果正在跑 Excel 也會順便把背景那個隱藏的 `EXCEL.EXE` 關掉。
- **內建 69 項 MO-200 技能範本庫**
  - 切到第 2 個分頁可以直接搜尋常用題型，雙擊插入到題目清單再改儲存格或工作表名。

## 怎麼使用

1. 下載打包好的 `MOS-Excel_Tools.exe`（或自己執行 `build.ps1` 編譯）。
2. 雙擊開啟 `MOS-Excel_Tools.exe`。
3. 選擇（或拖入）練習用的 `.xlsx` 和題目 `.docx`，如果有額外 `.txt`/`.csv`/圖片就掛載在「附屬資料檔」。
4. 點 **▶ 一鍵極速完成**，等日誌跑完確認 0 錯誤。
5. 點綠色 **匯出結果 (另存新檔)** 拿到完成後的 `.xlsx`。

## 自行編譯

需要 Windows + 任意版本 `.NET SDK`（只拿裡面的 Roslyn `csc.dll` 來編譯，成品依然只依賴 Windows 內建 `.NET Framework 4.0/4.5+`）：

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

編譯完會在專案根目錄產出 `MOS-Excel_Tools.exe`。

## 專案結構

```text
src/
├── Utils.cs        # 字串簡轉繁、模糊比對、讀取 xlsx 結構與 Word 題目
├── Presets.cs      # 內建練習題庫與 69 項範本清單
├── TaskParser.cs   # 自然語言題目解析
├── ExcelWorker.cs  # 呼叫本機 Excel COM 執行作答與公式錯誤檢查
└── Form1.cs        # WinForms 介面與命令列自動模式
build.ps1           # 單檔編譯腳本
```

> 註：僅供課堂練習核對與學習 Excel 自動化參考使用。
