# 待修正

## 輸出檔的存檔位置（2026/12/12 記錄）

- **目前做法（v1.5）**：`機台碼-SG/BG-Checklist.xlsx` 存在**單線圖所在的資料夾**；沒有單線圖時存在 Checklist 範本旁。同名檔案直接覆蓋（檔案開著時會提醒先關閉）。
  - 程式位置：`src/App.cs` → `MainForm.DoWrite()`（`string dir = ...` 那一行）
- **待確認**：輸出檔要固定存在哪裡（單線圖旁／Checklist 範本旁／指定資料夾／每次讓使用者選）。

## SG V2 母版
- [x] 2026/12/28 已換成正式 SG V2 (Version 2，2026-07-09)，v6.9
- [ ] BA 只有 V2，7/23 前的 BA 目前也用 V2 (有 BA V1 再補)

## SG「加熱帶品質 heating jacket Quality」(待補)
- 機台沒有加熱帶：加熱帶品質 / N2 purge / 加熱帶 TURN ON 各列 → 檢點日期填「無需求」(已做)
- 機台有加熱帶：需改成「參考附件」的填法 → 等附件

## 使用者回饋
- 工具右上角「問題回饋」寫進 S 槽共用回饋檔 (位置見下方，v6.8 已啟用)
- 定期把回饋檔的內容整理進這份 TODO

## 待提供位置
- [x] 銅鑼 工程管控表資料夾位置 → v6.7 已設定 (S:\2200-專案事業處\2210-工程\2212-工程二部\03-銅鑼區)
- [x] 問題回饋 S 槽共用檔位置 → v6.8：S:\9999-暫存區(每月1號全面刪除)\明澤\Checklist填表工具回饋.txt (暫存區每月 1 號清空，要在月底前整理)

## 單線圖辨識
- [x] 開 TEE 的單線圖辨識有問題 → v6.2 已修 (範例 ASC3NB0200-SG)
- [ ] 氣源是 GAS BOX 的管線 (例 ASC3NB0200 第 5 頁：SiCl4 從 GB01-LDS-01 / GB01-LDS-02「Gas Box」接到各 Chamber 的 CHxx-LDS-01)
  - 目前做法 (v6.4)：Take-off 是 GBxx- 開頭的管線先不填，紀錄會提示略過幾條 (L2GPL20200 的 SiCl4 GB08-LDS-01 也是)
  - 待確認：這種要怎麼填 (每個 Chamber 各一列？Take-off 填什麼？要不要算進 SG Checklist？)

## 設備負責人名單
- 內建名單來自 tools/常用設備聯絡資訊新.xlsx；名單有變動時，換掉這個檔案後執行 `python tools/make_contacts.py` 再重新編譯
- AREA/DEPT 對照：DRY ETCH→MESA/天空/VIGUS、WET→酸槽、CVD→CVD、DIFFUSION→爐管/大爐管、PVD→PVD、IMP→IMP；單線圖讀不到時改看管控表 TYPE 欄；都對不到就列全部 (含主辦)
