# Checklist 填表工具

自動填寫后里美光 **Special Gas / Bulk Gas Hookup Checklist**（`check list  for supervisor` 工作表）。

下載：[`release/Checklist填表工具.exe`](release/)（單一檔案、免安裝，Windows 10/11 內建 .NET Framework 4.x 即可執行）

## 使用方式

1. 拖入 **單線圖 PDF**（SG 或 BG），或 **繪圖用 Excel**（含 Component / BG / SG / LS / 圖框 分頁；類型切換 SG/BG 會自動改讀對應分頁）
2. **Checklist 範本**：已內建各版本母版（`templates/*.xlsx`，打包成 `templates.pack`），依類型與 **PRE HOOK UP 日期（＝申請日期）** 自動選版本：
   - BG / NG / BA：6/8 起 V1、7/23 起 V2
   - SG：10/21 起 V3，之前 V2
   - 沒有日期時用最新版
3. **工程管控表**：自動讀取（卡片黃色＋「預設」）；拖入其他檔案則改用該檔（卡片綠色）。預設位置
   `S:\2200-專案事業處\00-共用\台中專區\工程共用\后里美光管控表` 內最新的「后里美光-工程管控表-*.xlsx」
4. 填入「設備負責人/分機」，確認畫面上的欄位與表格（皆可修改）
5. 按 **輸出檔案**（BG 圖裡有 NG / BA 時，各自另外輸出 `機台碼-NG-Checklist.xlsx`（Natural Gas）、`機台碼-BA-Checklist.xlsx`（Breathe Air）） → 在單線圖同一資料夾產生 `機台碼-SG-Checklist.xlsx` / `機台碼-BG-Checklist.xlsx`（已存在會覆蓋）

也可以把檔案直接拖到 exe 圖示上開啟。

**刪除此列**（左下角紅色）：用 Excel 開啟輸出的 Checklist，在「check list  for supervisor」選取要刪除的列（可多列），按下 → 整列刪除，下面的列往上移；刪完表格若少於第 26 列，會複製最後一列插入在下面並清成空白，補回到第 26 列。
**清除資料**（紅色按鈕右邊，黃色）：選取的列恢復成母版的空白內容，不刪列、不移動。
兩者都無法 Ctrl+Z，做錯時關閉 Excel 選「不儲存」。

**同一機台有多份 PDF**：一次選取全部一起拖入（或點卡片多選），會依檔名順序（數字照大小：2 → 2.1 → 2.2 → 3 → 3.1）合併成同一份；重複的管線自動略過。同時拖入 SG 與 BG 圖時分開合併，切換「類型」即可在兩者間切換，各自輸出。

## 自動更新

- 啟動時會在背景檢查 GitHub 上的 [`version.txt`](version.txt)，有新版會跳出提示，按「是」即自動下載、替換並重新啟動
- 右上角「檢查更新」可手動檢查
- 更新來源：`https://raw.githubusercontent.com/amd10614-hub/-checklist/main/`（**repo 需為 Public 才能下載**）

### 發布新版

1. 修改 `src/App.cs` 的 `Program.Version`（以及 AssemblyVersion）
2. 執行 `build.sh` / `build.bat` 產生 `release/Checklist填表工具.exe`
3. 修改 `version.txt`：第 1 行版本號、第 2 行 exe 檔名、第 3 行起更新說明
4. commit + push 到 main

## 三種表單的欄位位置

| 欄位 | SG (Special Gas) | BG (Bulk Gas) | NG (Natural Gas) / BA (Breathe Air) |
|---|---|---|---|
| 工程名稱 / 申請日期 / 會勘日期 | E3 / AN3 / AD4 | E3 / AM3 / AC4 | F3 / AL3 / (無) |
| 機台碼 / 設備負責人 | E5 / AN5 | E5 / AM5 | F4 / (無) |
| 資料列 | 14～26 | 14～25 | 12～16 |
| 氣體 / Take-off | A / D | A / J | B / E |
| 其他 | J AN2、T 加熱帶 (V/W/X)、Y Component、AB 設備位置 | D 管路材質、M AN2、O/S G級氣體(CDA/PCDA/GN2/GO2)填 NA、U 設備位置 | I 樓層/柱位、K 管路材質、Q Component、U 設備樓層、W 尺寸 |

管路材質取圖面管材 (EP/BA/AP)，圖面沒有時照表單說明 (AP: CDA；BA: PCDA, GN2, GO2；EP: XCDA, AN2, AO2, AHe, AAr)。

## 填寫規則

| Checklist 欄位 | 來源 |
|---|---|
| 機台碼 Tool Name (E5) | SG 圖 `LOCATION_ID` / BG 圖 `EQ`；若管控表以檔名或 MiCAP 比對到，改用管控表 EQ ID |
| 工程名稱 Project (E3) | `機台碼_Special Gas_Hookup` / `機台碼_Bulk Gas_Hookup` / `機台碼_Natural Gas_Hookup` |
| Title 頁標題 | SG：Special Gas；BG：Bulk Gas；NG：Natural Gas（「MTF FA - TI … Hook up Checklist / 二次配… 系統安裝作業點檢表」） |
| 申請日期 Apply Date (AN3) | 管控表 PRE HOOK UP「會勘日」 |
| 會勘日期 Site Inspection Date (AD4) | 管控表 HOOK-UP 主機台/附屬設備 (CDA/GN2/PN2)「會勘日 (TURN OVER)」（SG、BG 相同）；「美光FSR」分頁的機台讀 HOOK-UP B/G「會勘日」 |
| 設備負責人/分機 (AN5) | 手動輸入 |
| 氣體名稱 Gas Type (A) | 單線圖左側氣源名稱（紅框）；BG 圖「Local Supply」以下不填 |
| VMB stick Take-off No. (D) | 氣源下方的 port 點編號（藍框），無則 NA |
| AN2 source (J) | SG = 24HR、BG = 2HR |
| 加熱帶需求 (T) | `SG_氣體工法` 為「4m + 加熱」或「Coil tube + 加熱」（或圖面管材註明加熱）→ Y，其餘 NA |
| 加熱帶溫度/電流/阻值 (V/W/X) | 加熱帶 NA 時填 NA |
| Component (Y) | 單線圖右側 POU 下方名稱（黃底），去除括號說明 |
| 設備位置 Tool Location (AB) | `樓層 Floor：L30` / `柱位 Column：5/F` / `機台碼：TALNL2H800`；樓層取每條管線旁的樓層標示（3F 轉成 L30），柱位取圖框「柱位」/「機台柱位」 |

管控表查詢順序：「美光HOOK UP (裝機)」→「美光FSR」，以 EQ ID 比對，找不到再以 MiCAP 號碼比對。

`SG_氣體工法` 已內建；若 exe 旁放有 `SG_氣體工法.xlsx`（或拖入該檔），會優先使用該檔。

## 待修正

見 [TODO.md](TODO.md)。

## 編譯

- Windows：執行 `build.bat`（使用系統內建 csc.exe）
- Linux：安裝 `mono-devel` 後執行 `./build.sh`

原始碼：

- `src/App.cs`：WinForms 介面
- `src/Core.cs`：單線圖解析、管控表讀取、Checklist 寫入（直接修改 xlsx XML，保留原格式與圖片）
- `src/Pdf.cs`：內建的 PDF 文字座標擷取（不需外部套件）
- `src/GasTable.cs`：內建 SG_氣體工法 對照表
- `src/Updater.cs`：自動更新
- `src/Master.cs`：內建 Checklist 母版與版本選擇（`tools/pack_templates.py` 把 `templates/*.xlsx` 打包成 `templates.pack`，相同圖片只存一份）
