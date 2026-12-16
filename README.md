# CF Cutting Tool

An Excel macro tool that turns carbon-fibre plate sizes into a **CATIA V5 part** and a **clean, machine-ready DXF**, and logs every job in a record workbook.

You type length, breadth, depth and holes, check the live 2D preview, and click **Create part and DXF**. The tool then:

1. builds the plate in CATIA V5 (sketch on XY, pad toward +Z)
2. exports the selected view (XY, YZ or ZX) to DXF through a temporary 1:1 drawing
3. reads the DXF back and checks it: 4 outline lines plus hole circles only, corner at 0,0, sizes within 0.01 mm
4. saves the part and DXF with a unique ID (`YYYYMMDD-NNN`), adds a row to the record workbook, and keeps only the newest DXF in the user folder

If any step fails, it removes the files it made and leaves earlier work untouched.

## Requirements

- Windows with Microsoft Excel desktop (macros enabled)
- CATIA V5 (developed and tested on R21)

## Quick start

1. Create a working folder with these sub-folders:
   `01_CF 3D Part`, `02_CF dxf`, `03_Excel Background Record`, `04_User`
2. Put a record workbook named `Record on CF Cutting.xlsx` in `03_Excel Background Record` (an empty workbook is fine; the tool adds the `CF Records` sheet).
3. Copy `tool/CF Cutting Tool.xlsm` into `04_User`. Right-click it > Properties > **Unblock**, then open it and enable macros.
4. On the **Settings** sheet, set **Base folder** to your working folder (a local path, not an `https://` address).
5. Start CATIA, fill in the **User** sheet and click **Create part and DXF**.

Full instructions, including moving to another PC and how to change the code: [`docs/CF Cutting Tool - Setup and Change Note.md`](docs/CF%20Cutting%20Tool%20-%20Setup%20and%20Change%20Note.md), and the slide deck `docs/CF Cutting Tool - Guide.pptx`.

## Repository layout

| Path | Content |
|---|---|
| `tool/` | Ready-to-use workbook (base folder set to the placeholder `C:\CF Automation`) |
| `src/` | VBA modules exported from the workbook (`CF_*.bas`, sheet modules `Sheet1.cls` = User, `Sheet2.cls` = Settings) |
| `build/build.ps1` | Rebuilds the workbook from `build/src` (needs Excel's *Trust access to the VBA project object model* while it runs) |
| `build/compilecheck.ps1` | Compiles the VBA project and reports the first compile error |
| `build/runtests.ps1` | End-to-end tests against a **test copy** of the folder structure |
| `build/proof/` | VBScript helpers: CATIA proof, DXF dump, part geometry check |
| `docs/` | User guide, setup and change note, slide deck and its generator |

## Modules

| Module | Responsibility |
|---|---|
| `CF_Input` | Inputs, settings, validation, number formatting |
| `CF_Draw` | Live 2D preview with native Excel shapes (`CFV_*`) |
| `CF_Catia` | CATIA connection (late binding) and part building |
| `CF_Dxf` | Temporary drawing, DXF export and read-back check |
| `CF_Files` | Folder checks, unique ID, file names, copying, user-folder clean-up |
| `CF_Record` | Record workbook: open, check headers, append row |
| `CF_Main` | The workflow, rollback on error, settings restore |

## Notes for CATIA R21

- `Scale` is a reserved word in VBA, so view and sheet scale are set with `CallByName obj, "Scale", VbLet, 1`.
- R21 exposes only `HiddenLineMode` and `FilletRepresentation` on a generative view. Axis and centre lines follow *Tools > Options > Drafting > View*.
- A new generative view is centred on its geometry, so the tool moves it with `DrawingView.Size` to put the lower-left corner at 0,0.
