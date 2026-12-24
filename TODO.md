# 待修正

## 輸出檔的存檔位置（2026/12/12 記錄）

- **目前做法（v1.5）**：`機台碼-SG/BG-Checklist.xlsx` 存在**單線圖所在的資料夾**；沒有單線圖時存在 Checklist 範本旁。同名檔案直接覆蓋（檔案開著時會提醒先關閉）。
  - 程式位置：`src/App.cs` → `MainForm.DoWrite()`（`string dir = ...` 那一行）
- **待確認**：輸出檔要固定存在哪裡（單線圖旁／Checklist 範本旁／指定資料夾／每次讓使用者選）。

## SG V2 母版（2026/12/24 記錄）

- **狀況**：SG 10/21 前要用 V2，但手上只有 SG V1 的檔案，`templates/SG_V2.xlsx` 目前放的是 V1 內容。
- **待補**：拿到 SG V2 母版後，覆蓋 `templates/SG_V2.xlsx` 重新編譯即可。
- BA 也只有 V2，7/23 前的 BA 目前也用 V2。

## SG「加熱帶品質 heating jacket Quality」(待補)
- 機台沒有加熱帶：加熱帶品質 / N2 purge / 加熱帶 TURN ON 各列 → 檢點日期填「無需求」(已做)
- 機台有加熱帶：需改成「參考附件」的填法 → 等附件

## 使用者回饋
- 工具右上角「問題回饋」寫進 S 槽共用回饋檔 (位置待提供，見下方)
- 定期把回饋檔的內容整理進這份 TODO

## 待提供位置
- [ ] 銅鑼 工程管控表資料夾位置 → 填進 src/Core.cs `ControlTable.SiteDirs["銅鑼"]`
- [ ] 問題回饋 S 槽共用檔位置 → 填進 src/App.cs `FeedbackFile` (同一個檔案一直往下寫，編號 1. 2. 3. …)

## 單線圖辨識
- [x] 開 TEE 的單線圖辨識有問題 → v6.2 已修 (範例 ASC3NB0200-SG)
- [ ] 氣源是 GAS BOX 的管線 (例 ASC3NB0200 第 5 頁：SiCl4 從 GB01-LDS-01 / GB01-LDS-02「Gas Box」接到各 Chamber 的 CHxx-LDS-01)
  - 目前做法 (v6.4)：Take-off 是 GBxx- 開頭的管線先不填，紀錄會提示略過幾條 (L2GPL20200 的 SiCl4 GB08-LDS-01 也是)
  - 待確認：這種要怎麼填 (每個 Chamber 各一列？Take-off 填什麼？要不要算進 SG Checklist？)
