# 待修正

## 美光FSR 分頁的會勘日期來源（2026/12/11 記錄）

- **狀況**：「美光FSR」分頁沒有「HOOK-UP 主機台/附屬設備 (CDA/GN2/PN2)」這個群組，所以沒有「會勘日 (TURN OVER)」可讀。
- **目前暫時做法**：機台只在 FSR 分頁找得到時，會勘日期改讀「HOOK-UP B/G」的「會勘日」，記錄區會註明來源。
  - 程式位置：`src/Core.cs` → `ControlTable.Lookup()`（`mainCol < 0` 的分支）與 `FindDateCols()`
- **待確認**：FSR 機台的會勘日期應該讀哪一欄。

## 輸出檔的存檔位置（2026/12/12 記錄）

- **目前做法（v1.5）**：`機台碼-SG/BG-Checklist.xlsx` 存在**單線圖所在的資料夾**；沒有單線圖時存在 Checklist 範本旁。同名檔案直接覆蓋（檔案開著時會提醒先關閉）。
  - 程式位置：`src/App.cs` → `MainForm.DoWrite()`（`string dir = ...` 那一行）
- **待確認**：輸出檔要固定存在哪裡（單線圖旁／Checklist 範本旁／指定資料夾／每次讓使用者選）。
