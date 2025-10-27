# 📝 SM Log (Shift/Station Log Aggregator) — Excel + VBA

## 📘 Overview
**SM Log** is an Excel/VBA tool that helps shift/operations team lead assemble a **complete shift log/report** by:
- Validating the selected **time** and **shift**
- Importing required log sheets from a list of **source files in the same folder**
- Combining them into a single workbook under a **Log Report Generator** section
- Managing an internal **activity list/table** with add/delete controls

The workbook uses **sheet protection/visibility rules** to guide users, while macros handle copying sheets from external workbooks and maintaining sequential numbering in log tables.

---

## 🔧 Core Functions (What It Does)

### 1) Shift/Time validation before report generation
- The macro **`Confirm`** checks required selections on `Sheet3!D6` (Time) and `Sheet3!G6` (Shift).
- If missing, shows a prompt and **prevents proceeding** until valid.

### 2) Assemble final log from listed files (batch import)
- **`ThisWorkbook.Check`** reads a file/sheet list from **`Sheet4`**:
  - File path/name in column **K**,
  - New sheet name in column **L**,
  - Messages/prompts in **M/N** (used if file is missing).
- For each entry (rows **3–24**):
  - Opens the workbook in the **same folder** as `SM Log.xlsm`,
  - Copies its **`Sheet1`** into the current workbook (after the **“Log Report Generator”** sheet),
  - Names the imported sheet as specified in **`Sheet4!L#`**.
- If a file listed in **K** is missing, shows a **message** (from **M/N**) instead of failing.

### 3) Activity table maintenance (add/delete rows)
- **`Add_Activity`**:
  - Inserts a new row at the bottom of the activity table on `Sheet3` (table header **"S/N"** in column **A**).
  - Copies the **format of the last row**, clears its contents, and **increments S/N**.
  - Mirrors the row into a staging table on **`Sheet5`** (very hidden when not in use), also maintaining its **S/N** in column **B**.
- **`Delete_Activity`**:
  - Deletes the **currently selected activity row** from `Sheet3`,
  - Resizes/cleans mirrored ranges on `Sheet5`,
  - **Re-sequences S/N** at the top of `Sheet3` (ensures 1, 2, …), and resizes the structured Table (`Table1`, `Table2`).

> Internally, `Sheet5` is a **very hidden staging sheet** used to keep the mirrored list in sync.

### 4) Protection & guided navigation
- On open (**`Workbook_Open`**):
  - Hides most sheets as **VeryHidden** (except the guide/user entry sheet),
  - Protects all worksheets with password **`"myegbin"`**,
  - Brings the user to the starting sheet.
- Throughout the macros:
  - Temporarily **unprotects all sheets**, performs actions, then **re-protects** all with the same password.
- There are helper routines to **toggle visibility** and **show a login** (`UserForm1`), if included.

---

## 🗂️ Sheet Roles (as used by macros)
- **Sheet3** — Main control/entry sheet  
  - `D6`: Time selector  
  - `G6`: Shift selector  
  - Activity table with **"S/N"** in column **A**  
- **Sheet4** — Import manifest  
  - Rows **3–24** define what to import  
  - **K**: File name (inside same folder as this workbook)  
  - **L**: New sheet name in this workbook  
  - **M/N**: Messages to display if the file is missing  
- **Log Report Generator** — Target anchor for imported sheets (new sheets are copied **after** this sheet)
- **Sheet5** — Staging table (VeryHidden) mirroring activities from Sheet3
- **HAND OVER GUIDELINES / Authorised Personnel / Log Report** — Special/guide sheets (managed by visibility rules)

---

## 🧭 Typical User Flow

1. **Open** `SM Log.xlsm` (macros enabled).  
2. On the control sheet (**Sheet3**), select **Time** (`D6`) and **Shift** (`G6`).  
3. Click the **Confirm/Generate** action:  
   - If selections are missing, you’ll see a prompt.  
   - If valid, the tool reads the **import list on Sheet4** and **copies** the listed `Sheet1` from each file into this workbook.  
4. Use **Add Activity** / **Delete Activity** to maintain the activity table on **Sheet3**.  
5. Finalise the **Log Report** in the combined workbook.

---

## 🧠 Technical Notes (from the VBA)

### Protection & visibility
- Password: `"myegbin"` (used to unprotect/protect in most macros)
- `Workbook_Open` sets most sheets to **xlSheetVeryHidden**, reveals starting sheet, protects all

### Batch import
- `ThisWorkbook.Check`:
  - Iterates rows **3 to 24** of **Sheet4**
  - Opens each file via `Workbooks.Open (ActiveWorkbook.Path & "\" & Sheet4!K#)`
  - Copies **`Sheet1`** into current workbook and **renames** to **Sheet4!L#**

### Activity management
- `Add_Activity` / `Delete_Activity`:
  - Find **"S/N"** header in column A (Sheet3) and column B (Sheet5)
  - Insert/delete rows, copy last-row formatting, increment S/N
  - Resize structured tables (`ListObjects("Table1")`, `"Table2"`)

### Validation before generating
- `Confirm`: checks `Sheet3!D6` and `Sheet3!G6`, shows message boxes if not set, then reveals **Sheet1** when ready

---

## 🖥️ Example Snippets

**Add Activity (excerpt):**
```vb
Fr = Sheet3.Columns("A").Find(what:="S/N", after:=Range("A19"), LookIn:=xlFormulas, _
        LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:=xlNext, MatchCase:=True).Row
Lr = Sheet3.Range("A" & Fr).End(xlDown).Row
L  = Lr + 1

' Insert a new row, copy last-row format, clear contents, unlock entry cells and bump S/N
Sheet3.Rows(L).Insert Shift:=xlDown
Sheet3.Rows(Lr).EntireRow.Select
Selection.Copy Destination:=Rows(Lr + 1)
Sheet3.Range(Cells(Lr + 1, "B"), Cells(Lr + 1, "L")).ClearContents
Sheet3.Cells(Lr + 1, "A") = Sheet3.Cells(Lr, "A") + 1
