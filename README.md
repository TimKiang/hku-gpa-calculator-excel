# HKU GPA Calculator (Excel) · 港大 GPA 計算器

> 一個免安裝、免登入嘅 Excel GPA 計算器：填課程代碼、揀等級，即時計 CGPA、每學期 GPA、榮譽等級同各範疇 Units。
>
> A zero-install, offline Excel workbook for HKU students: enter your courses, pick a grade, and instantly see your CGPA, semester-by-semester GPA, projected honours classification, and units by subject area.

**⚠️ 非官方工具 / Unofficial tool** — 本工具由個人獨立製作，與香港大學並無任何關聯。計算結果只供參考，請以大學官方成績單及最新規例為準。See [Disclaimer / 免責聲明](#-disclaimer--免責聲明).

---

## 📥 下載 / Download

直接喺呢個 repository 下載 XLSX 檔案即可使用 — 唔使 clone，唔使裝任何嘢。

You can download the XLSX directly from this repository — no cloning, no installation required.

1. 喺檔案清單撳 **[`HKU_GPA_Calculator_Template.xlsx`](HKU_GPA_Calculator_Template.xlsx)**
2. 撳右上角嘅 **Download raw file**（下載圖示）
3. 用 Excel 開啟即可（亦可用 LibreOffice Calc 或 Apple Numbers）

> 小貼士 / Tip：留一份原始檔做 template，每次開新副本嚟填自己嘅成績。
> Keep the original as a clean template and work on a copy.

---

## 🎯 目的 / Purpose

| 中文 | English |
| --- | --- |
| 計算 CGPA、每學期 GPA 同累計 GPA 走勢 | Compute CGPA, per-semester GPA, and the cumulative GPA trend |
| 預測榮譽等級（First / Second Div 1 / Second Div 2 / Third） | Project your honours classification |
| 追蹤畢業 Units 進度（預設 240 units） | Track progress toward the graduation unit requirement (240 by default) |
| 分開處理交換 / Pass-Fail 課程（計 units、唔計 GPA） | Handle exchange and pass–fail courses (units count, grade excluded) |
| 按課程字頭自動分類 Units（例如 SOCI / POLI / CC） | Auto-categorise units by course-code prefix |
| 做 "what-if" 模擬：試唔同等級組合睇 CGPA 點變 | Run what-if scenarios by changing grades and watching the CGPA update |

---

## ✨ 功能 / Features

- **三張工作表 / Three sheets**：`成績計算器`（輸入）、`總覽`（結果）、`對照表`（設定）
- **下拉式選單 / Dropdowns**：學期、等級（A+ 至 F）、計入GPA（Y/N）全部可揀，唔會打錯
- **48 個課程欄位 / 48 course rows**：預設涵蓋 Year 1–4 共 13 個學期（含 Summer）
- **即時計算 / Live formulas**：改一個等級，CGPA、學期 GPA、榮譽等級、範疇統計同步更新
- **等級分佈 / Grade distribution**：統計每個等級各有幾多科（只計入 GPA 嘅課）
- **全部可自訂 / Fully customisable**：積點、榮譽門檻、學期名、範疇字頭都喺 `對照表` 一版改晒
- **純公式、無 VBA / Formulas only, no macros**：唔會彈安全警告，Mac / Windows 都用得

---

## 🚀 快速開始 / Quick Start

1. **下載並開啟** `HKU_GPA_Calculator_Template.xlsx`。
   Download and open the workbook.
2. 去 **`成績計算器`** 工作表，由第 5 行開始填：
   Go to the **`成績計算器`** (Grade Calculator) sheet and start at row 5:
   - **B 欄 學期 / Term** — 由下拉式選單揀（例如 `Year 1 Sem 1`）
   - **C 欄 課程代碼 / Course Code** — 例如 `SOCI2001`
   - **D 欄 課程名稱 / Course Title** — 自由填寫（唔影響計算）
   - **E 欄 等級 / Grade** — 由下拉式選單揀 `A+` … `F`；未出成績就留空
   - **F 欄 Units** — 預設 `6`，有需要自己改
   - **G 欄 計入GPA / Include in GPA** — `Y` 或 `N`（見下文）
3. 去 **`總覽`** 工作表睇結果：CGPA、榮譽等級、Units 進度、各範疇 Units、學期 GPA 走勢、等級分佈。
   Switch to the **`總覽`** (Overview) sheet to read your results.

> **唔好改嘅欄位 / Do not edit these columns**：`H 積點`、`I 加權積點`、`J 範疇`、`K 學期序` 全部係公式，改咗會計錯數。
> Columns H, I, J, K are formula-driven (grade point, weighted points, category, term index). Leave them alone.

---

## 📖 詳細用法 / Detailed Usage

### 工作表 1：`成績計算器` — Grade Calculator（輸入）

輸入範圍為 **第 5 至 52 行**（共 48 科）。

| 欄 / Col | 標題 | 說明 / Description | 輸入？ |
| --- | --- | --- | --- |
| B | 學期 | 學期，來自 `對照表` 嘅 `TermList` 下拉選單 / Term, from the `TermList` dropdown | ✅ |
| C | 課程代碼 | 課程代碼，決定「範疇」分類 / Course code; drives the category lookup | ✅ |
| D | 課程名稱 | 課程名，純參考 / Course title, for reference only | ✅ |
| E | 等級 | 等級下拉選單 `A+…F`；留空 = 未出成績 / Grade; blank = not yet graded | ✅ |
| F | Units | 學分，預設 6 / Credit units, defaults to 6 | ✅ |
| G | 計入GPA | `Y` / `N`，是否計入 GPA / Whether the grade counts toward GPA | ✅ |
| H | 積點 | `VLOOKUP` 等級 → 積點 / Grade point looked up from 對照表 | 🔒 公式 |
| I | 加權積點 | `Units × 積點`（`G=N` 時為空）/ Weighted points (blank when G=N) | 🔒 公式 |
| J | 範疇 | 按課程字頭自動分類 / Category derived from the code prefix | 🔒 公式 |
| K | 學期序 | 學期喺 `TermList` 嘅位置，用嚟計累計 GPA / Term index, used for cumulative GPA | 🔒 公式 |

**未出成績嘅課程 / Courses without a grade yet**：只填 B、C、D、F，`等級` 留空。Units 會計入「總 Units」同範疇統計，但唔會影響 CGPA。
Leave column E blank — the units still count toward totals and category breakdowns, but the course is excluded from GPA.

**唔夠位 / Need more rows?** 48 行係硬上限（公式範圍寫死 `$5:$52`）。如要加行，記得同步擴闊 `成績計算器` 同 `總覽` 兩張表所有公式嘅範圍。
The 48-row limit is hard-coded as `$5:$52` in every formula. If you insert rows, extend the ranges in **both** sheets consistently.

### 工作表 2：`總覽` — Overview（結果）

| 項目 | 說明 / Description |
| --- | --- |
| **CGPA（累計GPA）** | `Σ 加權積點 ÷ Σ 計入GPA 且已有成績嘅 Units` / Total weighted points ÷ graded units flagged `Y` |
| **榮譽等級（按CGPA）** | 按 `對照表` 門檻查表 / Honours class looked up from the thresholds table |
| **總 Units（已修＋計劃）** | 所有有填課程代碼嘅行 / All rows with a course code |
| **已有成績 Units** | 所有已填等級嘅行 / All rows with a grade |
| **計入GPA Units** | 已填等級 **且** `計入GPA = Y` / Graded **and** flagged `Y` |
| **距離 240 Units 畢業要求** | `240 − 總 Units`（見下文 caveat）/ `240 − total units` (see caveat) |
| **各範疇 Units** | 每個範疇嘅 Units 同課程數，另有「其他」同「合計」/ Units and course counts per category, plus 其他 (Other) and 合計 (Total) |
| **學期 GPA 走勢** | 逐個學期嘅學期 GPA、累計 GPA、計 GPA Units / Per-term GPA, running cumulative GPA, and GPA-bearing units |
| **等級分佈** | A+ 至 F 各有幾多科（只計 `Y` 嘅課）/ Course count per grade, counting only `Y` rows |

> 學期 GPA 冇成績嗰行會自動留空，唔會顯示 0。
> Terms with no graded courses render as blank rather than 0.

### 工作表 3：`對照表` — Reference Tables（設定）

呢張表係所有設定嘅來源，全部可以改。
This sheet holds every configurable table.

| 範圍 / Range | 內容 / Contents |
| --- | --- |
| `B5:C16` | 等級 → 積點 / Grade → grade point |
| `E5:E16` | 學期列表（具名範圍 `TermList`）/ Term list (named range `TermList`) |
| `G5:H10` | CGPA 下限 → 榮譽等級（`I` 欄顯示範圍）/ CGPA lower bound → honours class (`I` shows the range) |
| `K5:L8` | 課程字頭 → 範疇名稱 / Course-code prefix → category name |

---

## ⚙️ 自訂設定 / Customisation

### 1. 設定「計入GPA」Y/N — Include in GPA

`成績計算器` **G 欄**控制一科嘅**成績**計唔計入 GPA。呢個掣**唔會**影響 Units 統計。

Column **G** controls whether a course's **grade** feeds into the GPA. It does **not** affect unit totals.

| 設定 | 積點 (H) | 加權積點 (I) | 計入 CGPA 分母？ | Units 計入總數？ |
| --- | --- | --- | --- | --- |
| `Y` | 顯示 | 計算 | ✅ 係 | ✅ 係 |
| `N` | 顯示 | 留空 | ❌ 否 | ✅ 係 |

**幾時用 `N` / When to use `N`：**

- **交換生課程 / Exchange courses** — 港大一般以 Pass/Fail 或 transfer credit 形式記錄，計 units 但唔計 GPA。設 `G = N`，Units 照填。
- **Pass–Fail 課程 / Pass–fail courses** — 例如以 PF 修讀嘅選修科：設 `G = N`。
- **旁聽 / Audit、豁免 / Exempted、Advanced Standing** — 如果連 units 都唔應該計，直接留空 `Units`（或整行留空）。
  If the units should not count either, clear the Units cell as well.

> 交換課程如果想喺「各範疇 Units」入面獨立顯示，可用 `EXCH` 字頭（預設已對應「交換」範疇），例如 `EXCH1001`。
> Prefix exchange courses with `EXCH` to have them roll up into the built-in 交換 (Exchange) category.

### 2. 自訂課程字頭範疇 — Course-prefix categories (`對照表` `K5:L8`)

預設對應 / Defaults:

| 字頭 `K` | 範疇名稱 `L` |
| --- | --- |
| `SOCI` | Criminology (SOCI) |
| `POLI` | PPA (POLI) |
| `CC` | Common Core (CC) |
| `EXCH` | 交換 |

**點改 / How to change**：直接覆寫 `K5:K8` 嘅字頭同 `L5:L8` 嘅名稱。例如改成 `ECON` → `Economics`。`總覽` 嘅「各範疇 Units」會自動跟住更新（`B13:B16` 直接引用 `L5:L8`）。

Overwrite the prefixes in `K5:K8` and the display names in `L5:L8`. The 各範疇 Units table on `總覽` follows automatically because `B13:B16` reference `L5:L8` directly.

**注意 / Notes：**

- 配對方式係**由左邊開頭比對**（`LEFT(課程代碼, 字頭長度)`），所以 `CC` 會配到 `CCCH9001`、`CCGL9020` 等。
  Matching is a left-prefix comparison, so `CC` catches `CCCH9001`, `CCGL9020`, and so on.
- 比對**由上而下**，第一個中咗就停。如果有較長同較短嘅字頭重疊（例如 `CC` 同 `CCGL`），**要將較長嗰個放喺上面**（較細行號）。
  Prefixes are tested top-down and the first match wins — put the **longer/more specific** prefix in the **earlier row**.
- 配唔到任何字頭嘅課程一律歸入 **「其他」**（`總覽!B17`）。
  Anything unmatched falls into 其他 (Other).
- **只有 4 個字頭欄位。** 如要第 5 個，必須手動修改 `成績計算器` J 欄嘅巢狀 `IF` 公式，加多一層 `IF(LEFT(C5,LEN(對照表!$K$9))=對照表!$K$9, 對照表!$L$9, …)`，然後喺 `總覽` 嘅範疇表加一行、並更新 `B18`／`D18` 嘅 `SUM` 範圍。
  **There are only 4 prefix slots.** Adding a 5th means editing the nested `IF` in column J of `成績計算器`, inserting a row in the category table on `總覽`, and extending the `SUM` in `B18`/`D18`.

### 3. 修改積點 — Grade points (`對照表` `B5:C16`)

預設採用 4.3 制 / Default 4.3 scale:

| A+ | A | A- | B+ | B | B- | C+ | C | C- | D+ | D | F |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 4.3 | 4.0 | 3.7 | 3.3 | 3.0 | 2.7 | 2.3 | 2.0 | 1.7 | 1.3 | 1.0 | 0 |

- 想用 **A+ = 4.0** 嘅制度？將 `C5` 由 `4.3` 改成 `4`。
  For a 4.0-capped scale, set `C5` to `4`.
- 部分課程或舊制**冇 D+**，直接歸為 `D` = 1.0（工作表 `B18` 已有註明）。如果你嘅課程係咁，可將 `C14` 改成 `1`。
  Some programmes/older regulations have no `D+`; set `C14` to `1` if that applies to you.
- **唔好改 `B` 欄嘅等級文字**，除非你同時更新 `成績計算器` E 欄嘅下拉式選單（`A+,A,A-,B+,B,B-,C+,C,C-,D+,D,F`）同 `總覽` 等級分佈嘅 `B37:B48`。
  Don't rename the grade labels in column B unless you also update the E-column dropdown list and `總覽!B37:B48`.

### 4. 修改榮譽門檻 — Honours thresholds (`對照表` `G5:H10`)

預設 / Defaults:

| CGPA 下限 `G` | 榮譽等級 `H` | 範圍 `I` |
| --- | --- | --- |
| 0 | 未達Pass | 0.00–0.99 |
| 1.0 | Pass | 1.00–1.69 |
| 1.7 | Third Class Honours | 1.70–2.39 |
| 2.4 | Second Class Honours (Div 2) | 2.40–2.99 |
| 3.0 | Second Class Honours (Div 1) | 3.00–3.59 |
| 3.6 | First Class Honours | 3.60–4.30 |

改 `G5:G10` 嘅下限或 `H5:H10` 嘅名稱即可。`I` 欄只係顯示用，記得一齊改以免混淆。

Edit the lower bounds in `G5:G10` or the labels in `H5:H10`. Column `I` is display-only — update it too so it stays honest.

> ⚠️ **`G` 欄必須由細到大排序。** `總覽!C5` 用 `LOOKUP()`，冇排序會攞到錯嘅等級。
> Column `G` **must stay sorted ascending** — `總覽!C5` uses `LOOKUP()`, which returns wrong results on unsorted data.
>
> ⚠️ 唔同學院 / 課程嘅榮譽門檻可以唔同（有啲仲會用 major GPA 或最後兩年 GPA）。請自行核對你 programme 嘅規例。
> Honours cut-offs vary by Faculty and programme (some use major GPA or final-two-year GPA). Verify against your own programme regulations.

### 5. 修改學期 — Terms (`對照表` `E5:E16`)

`E5:E16` 係具名範圍 **`TermList`**，同時驅動：B 欄下拉選單、K 欄嘅 `MATCH` 學期序、以及 `總覽` 嘅學期走勢表（`B22:B33`）。

`E5:E16` is the named range **`TermList`** and drives the term dropdown, the `MATCH` term index in column K, and the trend table on `總覽`.

- 想改名（例如 `2025-26 Sem 1`）：改 `E5:E16`，**再同步改** `總覽!B22:B33` 嘅文字，並喺 `成績計算器` B 欄重新揀返新名（舊值唔會自動更新，會令 K 欄出 `#N/A`）。
  Renaming a term requires updating `總覽!B22:B33` to match **and** re-selecting the new value in column B — stale text produces `#N/A` in column K.
- 學期**次序好緊要**：累計 GPA 靠 `TermList` 嘅先後順序計。請由早到遲排列。
  Order matters — cumulative GPA relies on the top-to-bottom ordering of `TermList`.

### 6. 240 Units 預設 — The 240-unit default ⚠️

`總覽!C9`（「距離 240 Units 畢業要求」）嘅 `240` 係**寫死喺公式入面**嘅：`=240-C6`。

The 240 in `總覽!C9` is **hard-coded** in the formula `=240-C6`.

- 240 units 係港大**四年制學士學位嘅常見畢業要求**，但**唔係所有課程都一樣**：雙學位、五年制課程（例如部分工程／教育／法律組合）、以及有 advanced standing 嘅同學要求都唔同。
  240 is the common requirement for a four-year HKU bachelor's degree, but it is **not universal** — double degrees, five-year programmes, and students with advanced standing differ.
- **點改 / To change**：直接編輯 `總覽!C9`，例如 `=300-C6`。想再靈活啲，可以喺 `對照表` 開一格放畢業要求，再改成 `=對照表!$G$12-C6`。
  Edit `總覽!C9` directly, or park the requirement in a cell on `對照表` and reference it.
- 呢格用嘅係 **「總 Units（已修＋計劃）」**（即所有有課程代碼嘅行，包括未出成績嘅），唔係「已有成績 Units」。
  This counts **planned + completed** units (any row with a course code), not just graded ones.

---

## 🧮 計算方法 / How the numbers are computed

```
積點 (H)      = VLOOKUP(等級, 對照表!B5:C16, 2, FALSE)
加權積點 (I)  = Units × 積點        （計入GPA = N 時留空 / blank when N）

CGPA          = Σ 加權積點 ÷ Σ Units（已有成績 且 計入GPA = Y）
學期 GPA      = Σ 該學期加權積點 ÷ Σ 該學期 Units（已有成績 且 Y）
累計 GPA      = 截至該學期（含）為止嘅 CGPA / CGPA up to and including that term
榮譽等級      = LOOKUP(CGPA, 對照表!G5:G10, 對照表!H5:H10)
```

未出成績（等級留空）嘅課程唔會進入任何 GPA 分子或分母。
Ungraded courses never enter the numerator or the denominator.

---

## 💻 相容性 / Compatibility

| 軟件 / App | 狀態 |
| --- | --- |
| Microsoft Excel（Windows / macOS / Microsoft 365） | ✅ 完整支援 / Fully supported |
| LibreOffice Calc | ✅ 可用（部分格式或有輕微差異）/ Works, minor formatting differences |
| Apple Numbers | ⚠️ 公式可用，下拉選單同條件格式可能會走樣 / Formulas work; dropdowns and conditional formatting may not survive |
| Google Sheets | ⚠️ 匯入後請檢查資料驗證（下拉選單）同具名範圍 `TermList` / Re-check data validation and the `TermList` named range after import |

檔案為純公式試算表，**不含任何巨集或 VBA**。
The workbook is formulas-only — **no macros, no VBA**.

---

## ❓ 常見問題 / FAQ

**Q：K 欄出現 `#N/A`？**
A：B 欄嘅學期文字同 `TermList`（`對照表!E5:E16`）對唔上。由下拉選單重新揀一次即可。
The term text in column B doesn't match `TermList`. Re-pick it from the dropdown.

**Q：H 欄出現 `#N/A`？**
A：E 欄嘅等級唔喺 `對照表!B5:B16` 入面（例如手打咗小楷 `a+` 或有多餘空格）。
The grade isn't in `對照表!B5:B16` — usually a typo, lowercase entry, or a stray space.

**Q：CGPA 空白？**
A：即係暫時冇任何一科同時符合「已填等級」同「計入GPA = Y」。
Nothing yet satisfies both "has a grade" and "`計入GPA = Y`".

**Q：所有課程都跌咗入「其他」？**
A：檢查 `對照表!K5:K8` 嘅字頭同你嘅課程代碼開頭是否一致（大小寫唔影響，但空格會）。
Check the prefixes in `對照表!K5:K8` against your actual course codes (leading/trailing spaces break the match).

---

## 📄 授權 / Licence

[MIT License](LICENSE) © 2026 TimKiang

---

## ⚖️ Disclaimer / 免責聲明

**English** — This is an **unofficial, independently developed** tool. It is **not** affiliated with, endorsed by, or maintained by The University of Hong Kong (HKU) or any of its faculties, departments, or offices. Grade points, honours thresholds, unit requirements, and the treatment of exchange and pass–fail courses are based on commonly used values and may not reflect the regulations that apply to your programme, your Faculty, or your year of entry. Regulations also change over time.

All results are **estimates for personal planning only** and carry no official standing. **Always verify your figures against the current HKU regulations**, your programme handbook/curriculum requirements, your Faculty office, your academic adviser, and your official transcript or HKU Portal / SIS record. The author accepts no liability for any decision, loss, or consequence arising from use of this workbook.

**繁體中文** — 本工具為**個人獨立製作嘅非官方工具**，與香港大學（HKU）及其任何學院、學系或辦公室**並無任何從屬、認可或合作關係**。當中嘅積點、榮譽等級門檻、畢業 Units 要求，以及交換／Pass-Fail 課程嘅處理方式，均採用常見數值，未必適用於你嘅課程、學院或入學年份；有關規例亦會不時更新。

所有計算結果**僅供個人規劃參考**，不具任何官方效力。**請務必以香港大學最新規例為準**，並向你嘅課程手冊、學院辦公室、學術顧問，以及官方成績單／HKU Portal（SIS）紀錄核實。作者對因使用本工具而作出嘅任何決定、損失或後果概不負責。
