# 待修正

## 美光FSR 分頁的會勘日期來源（2026/12/11 記錄）

- **狀況**：「美光FSR」分頁沒有「HOOK-UP 主機台/附屬設備 (CDA/GN2/PN2)」這個群組，所以沒有「會勘日 (TURN OVER)」可讀。
- **目前暫時做法**：機台只在 FSR 分頁找得到時，會勘日期改讀「HOOK-UP B/G」的「會勘日」，記錄區會註明來源。
  - 程式位置：`src/Core.cs` → `ControlTable.Lookup()`（`mainCol < 0` 的分支）與 `FindDateCols()`
- **待確認**：FSR 機台的會勘日期應該讀哪一欄。
