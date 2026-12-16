# CF Cutting Tool: setup on another PC and how to change it

## 1. What you need on the new PC

- Windows with **Microsoft Excel desktop** (not Excel Online). Macros must be allowed.
- **CATIA V5** installed and licensed. The tool was built and tested on **R21**. Later V5 releases should work, but run one test job first.
- No extra software. The tool connects to CATIA by itself.

## 2. Move the tool to another PC or folder

1. **Make the folder structure** anywhere you like, for example `D:\CF Work\`:
   `01_CF 3D Part`, `02_CF dxf`, `03_Excel Background Record`, `04_User`
   (you can use other names, see step 5).
2. **Copy `CF Cutting Tool.xlsm`** into `04_User`. The tool can live anywhere, but `04_User` is the normal place.
3. **Copy the record file** `Record on CF Cutting.xlsx` into `03_Excel Background Record`.
   - To keep your history, copy the old file. The ID counter carries on without clashing.
   - To start fresh, make a new empty Excel file with the same name. The tool adds the **CF Records** sheet and its headers on the first job.
   - The record file **must exist**. The tool will not create it.
4. **Unblock the file.** If the xlsm came by email, download or USB from another PC, Windows may block its macros. Right-click the file > **Properties** > tick **Unblock** > OK. Then open it and click **Enable Content**.
5. **Open the Settings sheet and update it:**

   | Setting | What to put |
   |---|---|
   | Base folder | The full path of the new main folder. Copy it from the File Explorer address bar. It must be a local path like `C:\...` or `D:\...`, **never** an `https://` address. |
   | Part / DXF / Record / User folder | Only change these if you named the sub-folders differently. |
   | Record file name | Only change if your record file has a different name (include `.xlsx`). |
   | Record sheet name | The sheet the tool writes to. Missing: it is created with headers. Present with different headers: the tool refuses and changes nothing. |
   | MinGap (mm) | The smallest material allowed between a hole and the edge, and between holes. |

6. **Save the xlsm**, start CATIA, wait until it is fully open, then do **one test job** and check:
   - the part is in 01 and the DXF is in 02
   - a new row is in the record
   - only the new DXF is in 04_User

### Using a different record file or several users

- **Different record file:** change *Record file name* (and *Record folder* if it is somewhere else). The file must be closed on every other PC when a job runs. If it is open elsewhere, the job stops with a clear message and creates nothing.
- **OneDrive / shared folders:** they work, as long as the files are synced on this PC. Never put an `https://` address in Settings.
- **Two PCs using the same folders:** IDs are worked out from the record **and** the file names in 01 and 02, so they stay unique as long as both PCs see the same synced folders.

### If CATIA is set up differently on the new PC

The DXF check fails the job, and saves nothing, if CATIA adds anything extra to the drawing. If you see "The DXF has 6 lines" or "unexpected items", turn off the extra view options. In CATIA go to **Tools > Options > Mechanical Design > Drafting > View** and untick *Generate axis*, *Generate center lines*, *Generate threads* and *Generate fillets*, then try again.

## 3. Changing the tool yourself

### Changes without touching code
- **Folders, file names of the record, MinGap:** Settings sheet.
- **Default input values:** just type them on the User sheet and save.

### Where the code is
Press **Alt+F11** in Excel to open the VBA editor. The code is split into 7 modules:

| Module | What it does | Change it when you want to... |
|---|---|---|
| `CF_Input` | Reads inputs and settings, checks them, formats numbers | change a validation rule or an error message |
| `CF_Draw` | Draws the red preview (shapes named `CFV_...`) | change colours, label text, minimum drawn thickness |
| `CF_Catia` | Connects to CATIA, builds the sketch and pad | change the part shape (e.g. more holes) |
| `CF_Dxf` | Makes the temporary drawing, exports and checks the DXF | change views, check tolerance (`TOL = 0.01`) |
| `CF_Files` | Folders, unique ID, file names, copying, 04_User clean-up | change the file name format |
| `CF_Record` | Opens the record and writes one row | add or change record columns |
| `CF_Main` | Runs the 9 steps in order, rollback on error | change the order of steps or the final message |

Plus two sheet modules: the User sheet redraws when an input changes, and the Settings sheet redraws when MinGap changes.

### Common changes: exactly where

1. **Change the file name format** (`CF_Files`):
   edit `PartFileName` and `DxfFileName`. **Also update `DXF_PATTERN`** at the top of the module so it still matches the new DXF names. Otherwise old DXFs will no longer be removed from 04_User. The ID must stay at the end in the form `YYYYMMDD-NNN`.
2. **Change the preview colour** (`CF_Draw`): `RGB(220, 30, 30)` is the plate red, `RGB(255, 255, 255)` the holes.
3. **Add a record column** (`CF_Record`): add the header at the **end** of `RecordHeaders`, and add a line in `AddRecordRow`, e.g. `ws.Cells(r, 19).Value = ...`. Then type the same header into cell **S1** of the existing *CF Records* sheet. If the headers don't match exactly, the tool refuses to write.
4. **Change the hole layout** (for example 6 holes): this must agree in **three** places:
   - `CF_Catia > BuildPart`: the `CreateClosedCircle` lines (the real part)
   - `CF_Dxf > CheckDxf`: the expected centres `hc(...)` and `nHoles`
   - `CF_Draw > DrawView`: the preview holes
5. **Change the DXF check tolerance** (`CF_Dxf`): `Private Const TOL As Double = 0.01`.
6. **Change validation rules** (`CF_Input > ReadJob`): the edge rule is `P - Dia/2 >= MinGap`, the hole-to-hole rule is `MIN(L,B) - 2P - Dia >= MinGap`.

### Safe way to edit
1. **Make a copy** of `CF Cutting Tool.xlsm` first.
2. Make a **test folder copy** (01-04 plus a copy of the record file) and point *Base folder* on the Settings sheet at it.
3. Edit the code, then in the VBA editor click **Debug > Compile VBAProject**. Fix anything it highlights.
4. Save, run a few test jobs, and check the files, the record and 04_User.
5. Point *Base folder* back to the real folder and save.
6. Keep the source up to date: in the VBA editor right-click each changed module > **Export File** > save into `05_Source`.

Tip: VBA treats a few words as reserved even after a dot. `Scale` is one of them. That is why the code uses `CallByName vw, "Scale", VbLet, 1` instead of `vw.Scale = 1`.

### Rebuild the workbook from source (advanced)
`05_Source\build\build.ps1` rebuilds the whole workbook from `05_Source\build\src`. It needs Excel's *Trust access to the VBA project object model* switched on while it runs. Example (PowerShell):

```
.\build.ps1 -OutFile "D:\CF Work\04_User\CF Cutting Tool.xlsm" -BaseFolder "D:\CF Work" -SourceExport "D:\CF Work\05_Source"
```

## 4. Rules the tool always follows
- It never overwrites a file. Every job gets a new ID.
- It never deletes anything in 04_User except older DXFs that match its own name pattern with an ID.
- If anything fails before the record row is saved, it removes the files it made and keeps the old DXF.
- It closes only the CATIA documents it opened, and it puts the Excel and CATIA settings back.
