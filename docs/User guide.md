# CF Cutting Tool - user guide

1. Start CATIA V5 and wait until it is fully open.
2. Open `04_User\CF Cutting Tool.xlsm` and click **Enable Content** if Excel asks.
3. On the **User** sheet, fill in the yellow cells:
   - **Plane** picks the view that goes into the DXF. XY = length x breadth with the holes (normal cutting profile). YZ = breadth x depth. ZX = length x depth (side strips, no holes).
   - **Length, Breadth, Depth** in mm.
   - **Holes** Yes/No. With Yes, enter the hole position (plate edge to hole centre) and the diameter. With No, these two cells turn grey and are ignored.
4. Check the red preview on the right. If an input is wrong, the preview is replaced by a red message saying what to fix.
5. Click **Create part and DXF** and wait (about 5 s). Don't use CATIA or Excel while it runs.
6. A message and the Status box show the result, the unique ID (YYYYMMDD-NNN) and both file names.

Where the files go:
- `01_CF 3D Part` - every CATPart (full history)
- `02_CF dxf` - every DXF (full history)
- `03_Excel Background Record\Record on CF Cutting.xlsx`, sheet **CF Records** - one row per job, with links
- `04_User` - only the newest DXF made by the tool, for the cutting machine. Other files here are never touched.

If you get an error, read the Status box: it says which step failed and what to do. Nothing is saved and no record row is written for a failed job. Common errors:
- Record file is open on another PC or in OneDrive - close it and try again.
- CATIA not answering - close any CATIA dialog and try again.

Settings sheet: the base folder, sub-folder names, record file and sheet name, and MinGap (the smallest gap allowed between a hole and the edge, or between holes; 1 mm by default).
