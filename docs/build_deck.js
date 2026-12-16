const pptxgen = require("pptxgenjs");
// Optional: set APPLY_THEME_JS to a script exporting applyTheme(file, THEME) to write the theme colours into the deck.
const applyTheme = process.env.APPLY_THEME_JS ? require(process.env.APPLY_THEME_JS).applyTheme : async () => {};

const OUT = process.argv[2] || "deck.pptx";
const THEME = {
  name: "CF Carbon",
  headFontFace: "Arial",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1E2226", lt1: "FFFFFF", dk2: "3A4048", lt2: "EEF0F2",
    accent1: "D7261E", accent2: "5B6670", accent3: "E8A33D", accent4: "2E8B57",
    accent5: "8C96A0", accent6: "9E1B14", hlink: "D7261E", folHlink: "9E1B14",
  },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10 x 5.625
pres.title = "CF Cutting Tool - how it works, moving it, changing it";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;

// ---------- Layouts ----------
pres.defineSlideMaster({
  title: "TITLE_DARK",
  background: { color: C.text1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 1.5, w: 5.6, h: 1.4, fontSize: 38, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 3.05, w: 5.6, h: 1.0, fontSize: 18, color: C.background2, valign: "top", align: "left", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "SECTION_DARK",
  background: { color: C.text1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 1.6, y: 1.9, w: 7.8, h: 0.9, fontSize: 34, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 1.6, y: 2.9, w: 7.8, h: 0.9, fontSize: 16, color: C.background2, valign: "top", align: "left", margin: 0 }, text: "" } },
  ],
  slideNumber: { x: 9.1, y: 5.2, w: 0.5, h: 0.25, fontSize: 10, color: C.accent5 },
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: C.background1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.3, w: 9.0, h: 0.7, fontSize: 28, bold: true, color: C.text1, valign: "middle", align: "left", margin: 0 }, text: "" } },
    { text: { text: "CF Cutting Tool guide", options: { x: 0.5, y: 5.2, w: 4, h: 0.25, fontSize: 10, color: C.accent5, margin: 0 } } },
  ],
  slideNumber: { x: 9.1, y: 5.2, w: 0.5, h: 0.25, fontSize: 10, color: C.accent5 },
});

// ---------- helpers ----------
function badge(slide, x, y, n, d = 0.42, fill = C.accent1) {
  slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { color: fill }, objectName: "badge " + n });
  slide.addText(String(n), { x, y, w: d, h: d, fontSize: d > 0.4 ? 16 : 12, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true });
}
function card(slide, x, y, w, h, name, fill = C.background2) {
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: { color: fill }, objectName: name });
}
function txt(slide, t, o) { slide.addText(t, Object.assign({ isTextBox: true, margin: 0, valign: "top" }, o)); }
// Drawn plate (to scale inside box), optional holes
function plate(slide, x, y, wBox, hBox, L, B, holes, name) {
  const sc = Math.min(wBox / L, hBox / B);
  let w = L * sc, h = Math.max(B * sc, 0.06);
  const px = x + (wBox - w) / 2, py = y + (hBox - h) / 2;
  slide.addShape(pres.shapes.RECTANGLE, { x: px, y: py, w, h, fill: { color: C.accent1 }, line: { color: C.text1, width: 0.75 }, objectName: name });
  if (holes) {
    const P = 10, r = 5 * sc;
    for (const [cx, cy] of [[P, P], [L - P, P], [P, B - P], [L - P, B - P]]) {
      slide.addShape(pres.shapes.OVAL, { x: px + cx * sc - r, y: py + h - cy * sc - r, w: 2 * r, h: 2 * r, fill: { color: C.background1 }, line: { color: C.text1, width: 0.5 }, objectName: name + " hole" });
    }
  }
  return { px, py, w, h };
}
const tblHead = (cells) => cells.map((t) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text1 } } }));

// =============== 1. Title ===============
pres.addSection({ title: "Intro" });
let s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Intro" });
s.addText("CF Cutting Tool", { placeholder: "title" });
s.addText("How it works, how to move it to another PC, and how to change it yourself", { placeholder: "body" });
plate(s, 6.6, 1.6, 2.9, 1.6, 200, 100, true, "title plate");
txt(s, "Excel  >  CATIA V5  >  clean DXF", { x: 6.6, y: 3.45, w: 2.9, h: 0.35, fontSize: 14, color: C.background2, align: "center" });
s.addNotes("This deck explains the CF Cutting Tool in three parts: what it does, how to set it up on another PC or folder, and where to make changes yourself. The full written note is in 05_Source/Guide.");

// =============== 2. What it does ===============
pres.addSection({ title: "How it works" });
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "How it works" });
s.addText("One click: plate sizes to part, DXF and record", { placeholder: "title" });
const flow = [
  ["Type sizes", "Plane, length, breadth, depth and holes on the User sheet. The preview redraws live."],
  ["CATIA builds", "Sketch on XY, pad toward +Z. The part is always the same; the plane only picks the DXF view."],
  ["DXF checked", "A temporary 1:1 drawing is exported, then read back: 4 lines, holes, corner at 0,0."],
  ["Saved + logged", "Part to 01, DXF to 02, one row in the record, newest DXF copied to 04_User."],
];
flow.forEach(([h, b], i) => {
  const x = 0.5 + i * 2.32;
  card(s, x, 1.35, 2.05, 3.3, "flow card " + (i + 1));
  badge(s, x + 0.2, 1.55, i + 1);
  txt(s, h, { x: x + 0.2, y: 2.15, w: 1.7, h: 0.4, fontSize: 18, bold: true, color: C.text1 });
  txt(s, b, { x: x + 0.2, y: 2.6, w: 1.7, h: 1.95, fontSize: 14, color: C.text2 });
  if (i < 3) s.addShape(pres.shapes.ISOSCELES_TRIANGLE, { x: x + 2.06, y: 2.92, w: 0.26, h: 0.16, rotate: 90, fill: { color: C.accent1 }, line: { color: C.accent1 }, objectName: "arrow " + (i + 1) });
});
txt(s, "If any step fails, the files made so far are removed and the old DXF stays in 04_User.", { x: 0.5, y: 4.8, w: 9, h: 0.3, fontSize: 12, italic: true, color: C.accent2 });
s.addNotes("The workflow has nine internal steps, grouped here into four. Everything is prepared in a local temp folder first and only copied to the final folders after the DXF passes its check.");

// =============== 3. Folders ===============
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "How it works" });
s.addText("Five folders, each with one job", { placeholder: "title" });
const folders = [
  ["01", "01_CF 3D Part", "Every CATPart ever made", "Full history, never overwritten"],
  ["02", "02_CF dxf", "Every DXF ever made", "Full history, never overwritten"],
  ["03", "03_Excel Background Record", "Record on CF Cutting.xlsx", "One row per job on sheet CF Records"],
  ["04", "04_User", "The tool + the current DXF", "Only the newest tool DXF stays here"],
  ["05", "05_Source", "VBA code, build scripts, this guide", "For changes and rebuilding"],
];
folders.forEach(([n, f, what, rule], i) => {
  const y = 1.25 + i * 0.75;
  card(s, 0.5, y, 9, 0.62, "folder row " + n, i % 2 ? C.background1 : C.background2);
  badge(s, 0.65, y + 0.1, n, 0.42, i === 4 ? C.accent2 : C.accent1);
  txt(s, f, { x: 1.25, y: y + 0.15, w: 3.0, h: 0.35, fontSize: 15, bold: true, color: C.text1 });
  txt(s, what, { x: 4.3, y: y + 0.15, w: 2.5, h: 0.35, fontSize: 14, color: C.text2 });
  txt(s, rule, { x: 6.85, y: y + 0.15, w: 2.6, h: 0.35, fontSize: 14, color: C.accent2 });
});
s.addNotes("The base folder can be anywhere and the sub-folder names can be changed on the Settings sheet. The tool never deletes anything in 04_User except older DXFs that match its own name pattern including an ID.");

// =============== 4. Planes ===============
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "How it works" });
s.addText("The plane only picks the DXF view", { placeholder: "title" });
const planes = [
  ["XY", "Length x Breadth", "200 x 100", "Holes cut as circles", 200, 100, true],
  ["YZ", "Breadth x Depth", "100 x 10", "Side view, no holes", 100, 10, false],
  ["ZX", "Length x Depth", "200 x 10", "Side view, no holes", 200, 10, false],
];
planes.forEach(([p, view, size, note, L, B, holes], i) => {
  const x = 0.5 + i * 3.08;
  card(s, x, 1.3, 2.85, 3.55, "plane card " + p);
  txt(s, p, { x: x + 0.25, y: 1.45, w: 1.0, h: 0.6, fontSize: 32, bold: true, color: C.accent1 });
  txt(s, view, { x: x + 0.25, y: 2.05, w: 2.4, h: 0.35, fontSize: 16, bold: true, color: C.text1 });
  plate(s, x + 0.3, 2.55, 2.25, 1.1, L, B, holes, "plane plate " + p);
  txt(s, size + " mm", { x: x + 0.25, y: 3.8, w: 2.4, h: 0.35, fontSize: 15, bold: true, color: C.text1 });
  txt(s, note, { x: x + 0.25, y: 4.15, w: 2.4, h: 0.35, fontSize: 14, color: C.text2 });
});
txt(s, "Example plate 200 x 100 x 10 with 4 holes. Length = X, breadth = Y, depth = Z, corner at 0,0,0.", { x: 0.5, y: 4.9, w: 9, h: 0.3, fontSize: 12, italic: true, color: C.accent2 });
s.addNotes("The 3D part is identical for every plane. XY gives the cutting profile with holes. YZ and ZX are side views where the holes are hidden, so they are not exported.");

// =============== 5. Using it ===============
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "How it works" });
s.addText("Using it: six steps", { placeholder: "title" });
const steps = [
  ["Start CATIA", "Wait until it is fully open."],
  ["Open the tool", "04_User > CF Cutting Tool.xlsm, then Enable Content."],
  ["Fill yellow cells", "Plane, sizes in mm, holes Yes/No."],
  ["Check the preview", "A red message replaces it if an input is wrong."],
  ["Click the button", "Create part and DXF. Takes about 5 seconds."],
  ["Read the result", "Status box: ID, part file and DXF file names."],
];
steps.forEach(([h, b], i) => {
  const col = i < 3 ? 0 : 1, row = i % 3;
  const x = 0.5 + col * 4.6, y = 1.3 + row * 1.2;
  badge(s, x, y + 0.05, i + 1, 0.5);
  txt(s, h, { x: x + 0.7, y: y, w: 3.7, h: 0.4, fontSize: 18, bold: true, color: C.text1 });
  txt(s, b, { x: x + 0.7, y: y + 0.42, w: 3.7, h: 0.6, fontSize: 14, color: C.text2 });
});
s.addNotes("Do not use CATIA or Excel while the job runs. A second click while a job is running is ignored.");

// =============== 6. Divider: move ===============
pres.addSection({ title: "Move to another PC" });
s = pres.addSlide({ masterName: "SECTION_DARK", sectionTitle: "Move to another PC" });
s.addText("Moving to another PC or folder", { placeholder: "title" });
s.addText("Copy the folders, unblock the file, change one setting, test once", { placeholder: "body" });
badge(s, 0.6, 2.05, "A", 0.7);
s.addNotes("Section two: setting the tool up somewhere new.");

// =============== 7. Move checklist ===============
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Move to another PC" });
s.addText("Setup checklist for a new PC", { placeholder: "title" });
card(s, 0.5, 1.25, 3.0, 3.7, "requirements card", C.text1);
txt(s, "You need", { x: 0.75, y: 1.45, w: 2.5, h: 0.4, fontSize: 18, bold: true, color: C.background1 });
txt(s, [
  { text: "Excel desktop with macros allowed", options: { bullet: true, breakLine: true } },
  { text: "CATIA V5, tested on R21", options: { bullet: true, breakLine: true } },
  { text: "The 4 folders and the record file", options: { bullet: true } },
], { x: 0.75, y: 1.95, w: 2.55, h: 2.8, fontSize: 14, color: C.background2, paraSpaceAfter: 8 });
const mv = [
  "Create 01, 02, 03 and 04 folders anywhere",
  "Copy CF Cutting Tool.xlsm into 04_User",
  "Copy the record file into 03 (or a new empty one)",
  "Right-click xlsm > Properties > Unblock",
  "Settings sheet: set Base folder to the new path",
  "Start CATIA and run one test job",
];
mv.forEach((t, i) => {
  const y = 1.25 + i * 0.62;
  badge(s, 3.85, y + 0.04, i + 1, 0.4);
  txt(s, t, { x: 4.4, y: y + 0.08, w: 5.1, h: 0.4, fontSize: 15, color: C.text1 });
});
s.addNotes("The record file must exist, but it can be empty: the tool adds the CF Records sheet with headers on the first job. Copying the old record keeps the ID numbering unique. Files from email or USB are often blocked by Windows; Unblock fixes that.");

// =============== 8. Settings table ===============
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Move to another PC" });
s.addText("The Settings sheet is the only thing to change", { placeholder: "title" });
const rows = [
  tblHead(["Setting", "Put here", "Change when"]),
  ["Base folder", "Full local path, e.g. D:\\CF Work", "Always, on a new PC or folder"],
  ["Part / DXF / Record / User folder", "Sub-folder names", "You renamed the sub-folders"],
  ["Record file name", "Record on CF Cutting.xlsx", "Your record file has another name"],
  ["Record sheet name", "CF Records", "You want another sheet"],
  ["MinGap (mm)", "1", "You need more material around holes"],
];
s.addTable(rows, { x: 0.5, y: 1.25, w: 9, colW: [2.9, 3.1, 3.0], fontSize: 14, color: C.text1, border: [{ type: "solid", pt: 0.5, color: "D5D9DE" }, { type: "solid", pt: 0.5, color: "D5D9DE" }, { type: "solid", pt: 0.5, color: "D5D9DE" }, { type: "solid", pt: 0.5, color: "D5D9DE" }], rowH: 0.48, valign: "middle", fill: { color: C.background1 } });
card(s, 0.5, 4.35, 9, 0.6, "warning card", "FBEDEC");
txt(s, "Never paste an https:// address as the base folder. Copy the path from the File Explorer address bar.", { x: 0.7, y: 4.47, w: 8.6, h: 0.4, fontSize: 14, bold: true, color: C.accent6, valign: "middle" });
s.addNotes("OneDrive folders work as long as they are synced on that PC. Excel sometimes reports OneDrive files with an https address, which is why the tool reads the base folder from Settings instead of guessing.");

// =============== 9. Troubleshooting ===============
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Move to another PC" });
s.addText("If the first job on a new PC fails", { placeholder: "title" });
const tr = [
  tblHead(["Status message says", "Cause", "Fix"]),
  ["Base folder does not exist / folder missing", "Path or names wrong", "Correct the Settings sheet"],
  ["Record workbook was not found", "Record file not copied", "Copy it or create an empty one"],
  ["Record is open or locked", "Open on another PC or syncing", "Close it everywhere, retry"],
  ["CATIA could not be reached", "CATIA not started", "Start CATIA, wait, retry"],
  ["DXF has 6 lines / unexpected items", "CATIA adds axis or centre lines", "Tools > Options > Drafting > View: untick them"],
  ["Macros are disabled", "File blocked by Windows", "Properties > Unblock, reopen"],
];
s.addTable(tr, { x: 0.5, y: 1.2, w: 9, colW: [3.4, 2.6, 3.0], fontSize: 13, color: C.text1, border: [{ type: "solid", pt: 0.5, color: "D5D9DE" }, { type: "solid", pt: 0.5, color: "D5D9DE" }, { type: "solid", pt: 0.5, color: "D5D9DE" }, { type: "solid", pt: 0.5, color: "D5D9DE" }], rowH: 0.5, valign: "middle", fill: { color: C.background1 } });
s.addNotes("A failed job never leaves half-finished files or a record row behind, so it is always safe to fix the cause and click again.");

// =============== 10. Divider: change ===============
pres.addSection({ title: "Change it yourself" });
s = pres.addSlide({ masterName: "SECTION_DARK", sectionTitle: "Change it yourself" });
s.addText("Changing the tool yourself", { placeholder: "title" });
s.addText("Press Alt+F11 in Excel. Seven modules, each with one job", { placeholder: "body" });
badge(s, 0.6, 2.05, "B", 0.7);
s.addNotes("Section three: where the code lives and how to change it safely.");

// =============== 11. Module map ===============
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Change it yourself" });
s.addText("Module map: find the right place first", { placeholder: "title" });
const mods = [
  ["CF_Input", "Inputs, settings, validation rules and messages"],
  ["CF_Draw", "Red preview: colours, labels, minimum thickness"],
  ["CF_Catia", "Connect to CATIA, sketch and pad the part"],
  ["CF_Dxf", "Temporary drawing, DXF export, DXF check"],
  ["CF_Files", "Folders, unique ID, file names, 04_User clean-up"],
  ["CF_Record", "Record columns and writing the row"],
  ["CF_Main", "The 9 steps in order, rollback on error"],
  ["Sheet modules", "Redraw the preview when inputs change"],
];
mods.forEach(([m, d], i) => {
  const col = i % 4, row = Math.floor(i / 4);
  const x = 0.5 + col * 2.28, y = 1.3 + row * 1.85;
  card(s, x, y, 2.1, 1.65, "module " + m, i === 7 ? C.background1 : C.background2);
  if (i === 7) s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.1, h: 1.65, rectRadius: 0.08, fill: { color: C.background1 }, line: { color: C.accent5, width: 0.75, dashType: "dash" }, objectName: "sheet modules outline" });
  txt(s, m, { x: x + 0.18, y: y + 0.18, w: 1.8, h: 0.4, fontSize: 17, bold: true, color: i === 7 ? C.accent2 : C.accent1 });
  txt(s, d, { x: x + 0.18, y: y + 0.62, w: 1.8, h: 0.95, fontSize: 14, color: C.text2 });
});
s.addNotes("Every module starts with Option Explicit and a one-line comment saying what it does. The same code is exported as text files in 05_Source.");

// =============== 12. Common changes ===============
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Change it yourself" });
s.addText("Common changes and where to make them", { placeholder: "title" });
const ch = [
  tblHead(["I want to...", "Edit", "Watch out"]),
  ["Change the file name format", "CF_Files: PartFileName, DxfFileName", "Also update DXF_PATTERN; keep the ID at the end"],
  ["Change preview colours", "CF_Draw: RGB(220, 30, 30)", "Only shapes named CFV_ are redrawn"],
  ["Add a record column", "CF_Record: RecordHeaders + AddRecordRow", "Type the same header into the record sheet"],
  ["Change the check tolerance", "CF_Dxf: TOL = 0.01", "Smaller is stricter"],
  ["Change a validation rule", "CF_Input: ReadJob", "Keep the message clear for users"],
];
s.addTable(ch, { x: 0.5, y: 1.2, w: 9, colW: [2.5, 3.2, 3.3], fontSize: 13, color: C.text1, border: [{ type: "solid", pt: 0.5, color: "D5D9DE" }, { type: "solid", pt: 0.5, color: "D5D9DE" }, { type: "solid", pt: 0.5, color: "D5D9DE" }, { type: "solid", pt: 0.5, color: "D5D9DE" }], rowH: 0.56, valign: "middle", fill: { color: C.background1 } });
s.addNotes("If the record sheet headers do not match RecordHeaders exactly, the tool refuses to write and changes nothing. That protects existing data.");

// =============== 13. Hole layout sync ===============
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Change it yourself" });
s.addText("Changing the holes? Three places must agree", { placeholder: "title" });
const sync = [
  ["CF_Catia", "BuildPart", "CreateClosedCircle lines make the real holes in the part"],
  ["CF_Dxf", "CheckDxf", "hc(...) centres and nHoles tell the check what to expect"],
  ["CF_Draw", "DrawView", "cx / cy arrays draw the holes in the preview"],
];
sync.forEach(([m, p, d], i) => {
  const x = 0.5 + i * 3.08;
  card(s, x, 1.35, 2.85, 2.6, "sync card " + m);
  badge(s, x + 0.25, 1.55, i + 1, 0.5);
  txt(s, m, { x: x + 0.25, y: 2.2, w: 2.4, h: 0.4, fontSize: 18, bold: true, color: C.text1 });
  txt(s, p, { x: x + 0.25, y: 2.6, w: 2.4, h: 0.35, fontSize: 14, bold: true, color: C.accent1 });
  txt(s, d, { x: x + 0.25, y: 3.0, w: 2.4, h: 0.85, fontSize: 14, color: C.text2 });
});
card(s, 0.5, 4.2, 9, 0.75, "sync warning", "FBEDEC");
txt(s, "Change only one place and the DXF check will fail the job. That is on purpose: it stops a wrong file from reaching the cutting machine.", { x: 0.7, y: 4.3, w: 8.6, h: 0.55, fontSize: 14, color: C.accent6, valign: "middle" });
s.addNotes("The same rule applies to any change in plate shape: the part, the check and the preview must describe the same geometry.");

// =============== 14. Safe edit workflow ===============
s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Change it yourself" });
s.addText("A safe way to edit", { placeholder: "title" });
const safe = [
  ["Copy", "Save a copy of the xlsm"],
  ["Test folder", "Point Base folder at a test copy"],
  ["Edit", "Alt+F11, change one module"],
  ["Compile", "Debug > Compile VBAProject"],
  ["Test", "Run jobs, check files and record"],
  ["Export", "Export changed modules to 05_Source"],
];
s.addShape(pres.shapes.LINE, { x: 0.85, y: 2.05, w: 8.3, h: 0, line: { color: C.accent5, width: 1.5 }, objectName: "timeline" });
safe.forEach(([h, b], i) => {
  const x = 0.5 + i * 1.55;
  badge(s, x + 0.1, 1.8, i + 1, 0.5);
  txt(s, h, { x: x, y: 2.5, w: 1.45, h: 0.4, fontSize: 16, bold: true, color: C.text1 });
  txt(s, b, { x: x, y: 2.9, w: 1.4, h: 1.1, fontSize: 14, color: C.text2 });
});
txt(s, "Finally set Base folder back to the real folder and save.", { x: 0.5, y: 4.35, w: 9, h: 0.35, fontSize: 14, italic: true, color: C.accent2 });
txt(s, "Tip: Scale is a reserved word in VBA, so the code uses CallByName vw, \"Scale\", VbLet, 1.", { x: 0.5, y: 4.7, w: 9, h: 0.3, fontSize: 12, color: C.accent5 });
s.addNotes("Advanced: 05_Source/build/build.ps1 rebuilds the whole workbook from the source files. It needs Excel's Trust access to the VBA project object model setting switched on while it runs.");

// =============== 15. Closing ===============
pres.addSection({ title: "Summary" });
s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Summary" });
s.addText("Rules the tool always follows", { placeholder: "title" });
s.addText("You can rely on these after any move or change", { placeholder: "body" });
const rules = ["Never overwrites a file", "Deletes only its own old DXFs in 04_User", "Removes its files if a job fails", "Closes only the CATIA documents it opened"];
rules.forEach((r, i) => {
  const y = 1.25 + i * 0.8;
  badge(s, 6.5, y, i + 1, 0.45);
  txt(s, r, { x: 7.1, y: y + 0.02, w: 2.5, h: 0.5, fontSize: 15, color: C.background1, valign: "middle" });
});
s.addNotes("Full written instructions: 05_Source/Guide/CF Cutting Tool - Setup and Change Note.md.");

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("written " + OUT);
})();
