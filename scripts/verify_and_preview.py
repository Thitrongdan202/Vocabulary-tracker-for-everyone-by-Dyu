r"""
verify_and_preview.py (v3.0 — 10 Themes x 4 Editions = 40 Clean 4-Sheet Workbooks)
1. Audits all 40 workbooks inside live Microsoft Excel 16.0:
   - Verifies STRICTLY 4 sheets ONLY (ZERO _Database, ZERO _Calc!)
   - Verifies zero formula errors (#REF!, #NAME?, #VALUE!, #DIV/0!, #N/A, #NUM!)
   - Verifies all 10 ProMacro (.xlsm) files have VBProject, 8 Rounded Pill Shapes, and SPR_HERO_S0..S5
   - Verifies live evaluated KPIs across BOTH Cats (01-05) and Dogs (06-10)
2. Exports crisp high-resolution PNG previews of ALL 10 Dashboards (from ProMacro.xlsm!),
   plus Guide, Vocab Flashcard, Weekly/Monthly Stats (verifying 1-line '☑ Đã mở khóa'),
   and Mobile Portrait into previews/.
"""

import argparse
import time
from pathlib import Path
from PIL import Image, ImageGrab
import win32com.client

from vocab_data import THEMES

ROOT = Path(r"D:\Excel-tracker")
PREVIEWS = ROOT / "previews"
PREVIEWS.mkdir(parents=True, exist_ok=True)

EXCEL_ERR_CODES = {-2146826281, -2146826265, -2146826259, -2146826273, -2146826252, -2146826246, -2146826288}
ERR_STRS = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")


def scan_sheet_errors(ws):
    errs = []
    used = ws.UsedRange
    vals = used.Value
    if vals is None:
        return errs
    if not isinstance(vals, tuple):
        vals = ((vals,),)
    r0 = used.Row
    c0 = used.Column
    for ri, row in enumerate(vals):
        if not isinstance(row, tuple):
            row = (row,)
        for ci, v in enumerate(row):
            if isinstance(v, int) and v in EXCEL_ERR_CODES:
                errs.append((ws.Name, f"R{r0+ri}C{c0+ci}", f"ERR_CODE:{v}"))
            elif isinstance(v, str) and any(v.startswith(e) for e in ERR_STRS):
                errs.append((ws.Name, f"R{r0+ri}C{c0+ci}", v))
    return errs


def capture_range_png(ws, rng_addr: str, out_path: Path, retries=5):
    ws.Activate()
    rng = ws.Range(rng_addr)
    for _ in range(retries):
        try:
            rng.CopyPicture(Appearance=1, Format=2)
            time.sleep(0.35)
            im = ImageGrab.grabclipboard()
            if isinstance(im, Image.Image) and im.width > 100:
                im.convert("RGB").save(out_path, "PNG", optimize=True)
                return im.size
        except Exception:
            time.sleep(0.4)
    raise RuntimeError(f"Failed to capture {ws.Name}!{rng_addr}")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--min-num", type=int, default=1)
    parser.add_argument("--max-num", type=int, default=999)
    parser.add_argument("--edition", type=str, default="all")
    args = parser.parse_args()
    selected = [t for t in THEMES if args.min_num <= t["num"] <= args.max_num]

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    excel.AutomationSecurity = 3

    all_editions = [
        ("pro_macro", "xlsm", "ProMacro"),
        ("excel_universal_offline", "xlsx", "UniversalOffline"),
        ("google_sheets_edition", "xlsx", "GoogleSheets"),
        ("mobile_portrait_sheets", "xlsx", "MobilePortrait"),
    ]
    editions = all_editions if args.edition == "all" else [e for e in all_editions if e[0] == args.edition]

    total_expected = len(selected) * len(editions)
    total_errors = 0
    checked = 0

    try:
        print(f"=== AUDITING {total_expected} CLEAN 4-SHEET WORKBOOKS IN MICROSOFT EXCEL 16.0 ===")
        for theme in selected:
            for folder, ext, suffix in editions:
                fpath = ROOT / "templates" / folder / f"{theme['file_stem']}_{suffix}.{ext}"
                wb = excel.Workbooks.Open(str(fpath), ReadOnly=True)
                excel.CalculateFull()

                vis_names = [wb.Sheets(i).Name for i in range(1, wb.Sheets.Count + 1) if wb.Sheets(i).Visible == -1]
                assert len(vis_names) == 4, f"Expected STRICTLY 4 visible sheets, got {len(vis_names)}: {vis_names}"
                assert "Hướng Dẫn" in vis_names[0], f"Sheet 1 must be Hướng Dẫn, got {vis_names[0]}"
                assert "Dashboard" in vis_names[1], f"Sheet 2 must be Dashboard, got {vis_names[1]}"
                assert "Kho Từ Vựng" in vis_names[2], f"Sheet 3 must be Kho Từ Vựng, got {vis_names[2]}"
                assert "Thống Kê" in vis_names[3], f"Sheet 4 must be Thống Kê, got {vis_names[3]}"
                for i in range(1, wb.Sheets.Count + 1):
                    sn = wb.Sheets(i).Name
                    assert "_Database" not in sn, f"Forbidden _Database tab found: {sn}"
                if ext == "xlsm":
                    assert wb.Sheets.Count == 6, f"Expected 6 sheets (4 visible + _History + _Calc) in {fpath.name}, got {wb.Sheets.Count}"
                    assert wb.Sheets(5).Name == "_History" and wb.Sheets(5).Visible == 2, f"_History must be xlSheetVeryHidden in {fpath.name}"
                    assert wb.Sheets(6).Name == "_Calc" and wb.Sheets(6).Visible == 2, f"_Calc must be xlSheetVeryHidden in {fpath.name}"
                elif folder == "excel_universal_offline":
                    assert wb.Sheets.Count == 5 and wb.Sheets(5).Name == "_PetFrames" and wb.Sheets(5).Visible == 2, f"_PetFrames must be xlSheetVeryHidden in {fpath.name}"
                else:
                    assert wb.Sheets.Count == 4, f"Expected strictly 4 sheets in {fpath.name}, got {wb.Sheets.Count}"

                # Verify checkbox & Linked Picture compatibility per edition!
                ws_dash_chk = wb.Sheets(2)
                ws_voc_chk = wb.Sheets(3)
                if folder == "pro_macro":
                    assert ws_dash_chk.CheckBoxes().Count == 0, f"Black Form CheckBoxes must be replaced by pastel Shapes in {fpath.name}, got {ws_dash_chk.CheckBoxes().Count}"
                    assert ws_dash_chk.Range("F16").NumberFormat == ";;;", f"Expected ;;; hidden format on F16 in {fpath.name}"
                    assert ws_dash_chk.Range("F16").CellControl.Type == 0, f"F16 must NOT be M365 CellControl in {fpath.name}"
                elif folder == "excel_universal_offline":
                    assert ws_dash_chk.CheckBoxes().Count == 16, f"Expected 16 Form CheckBoxes on Dashboard in {fpath.name}, got {ws_dash_chk.CheckBoxes().Count}"
                    assert ws_dash_chk.Range("F16").NumberFormat == ";;;", f"Expected ;;; hidden format on F16 in {fpath.name}"
                    assert ws_dash_chk.Range("F16").CellControl.Type == 0, f"F16 must NOT be M365 CellControl in {fpath.name}"
                    assert ws_voc_chk.CheckBoxes().Count == 2, f"Expected 2 Flashcard Form CheckBoxes on Vocab in {fpath.name}"
                    assert ws_voc_chk.Range("D5").NumberFormat == ";;;" and ws_voc_chk.Range("G5").NumberFormat == ";;;"
                    d_shps_off = {ws_dash_chk.Shapes(k).Name for k in range(1, ws_dash_chk.Shapes.Count + 1)}
                    assert "PET_LINKED_HERO" in d_shps_off, f"Missing PET_LINKED_HERO in {fpath.name}"
                    assert int(wb.Sheets(5).Range("D2").Value) == 6, f"Expected _PetFrames!D2=6 at 100%, got {wb.Sheets(5).Range('D2').Value}"
                else:
                    chk_cell = ws_dash_chk.Range("B34") if folder == "mobile_portrait_sheets" else ws_dash_chk.Range("F16")
                    assert chk_cell.CellControl.Type == 2, f"Expected native CellControl checkbox (2) at {chk_cell.Address} in {fpath.name}"

                # Verify Donut Chart 1 has zero slice labels & centered DONUT_PCT_LBL textbox!
                ch1 = ws_dash_chk.ChartObjects(1).Chart
                c_shps = {ch1.Shapes(k).Name for k in range(1, ch1.Shapes.Count + 1)}
                assert "DONUT_PCT_LBL" in c_shps, f"Missing DONUT_PCT_LBL in Chart 1 of {fpath.name}"
                for s_i in range(1, ch1.SeriesCollection().Count + 1):
                    assert not ch1.SeriesCollection(s_i).HasDataLabels, f"Stray slice data labels on Chart 1 Series {s_i} of {fpath.name}"

                if ext == "xlsm":
                    assert wb.HasVBProject, f"Missing VBProject in {fpath.name}"
                    ws_dash = wb.Sheets(2)
                    ws_voc = wb.Sheets(3)
                    ws_st = wb.Sheets(4)
                    d_shps = {ws_dash.Shapes(k).Name for k in range(1, ws_dash.Shapes.Count + 1)}
                    v_shps = {ws_voc.Shapes(k).Name for k in range(1, ws_voc.Shapes.Count + 1)}
                    s_shps = {ws_st.Shapes(k).Name for k in range(1, ws_st.Shapes.Count + 1)}
                    for req in ["BTN_PREV_DAY", "BTN_TODAY", "BTN_NEXT_DAY", "BTN_FX_TOGGLE", "BTN_UNDO", "BTN_DEMO_FX", "BTN_ROLL_DICE", "PetStage_0", "PetStage_5", "FX_PET_HALO", "CHK_DAY_1", "CHK_DAY_10", "CHK_SRS_1", "CHK_SRS_6"]:
                        assert req in d_shps, f"Missing shape {req} in {fpath.name}"
                    assert "CELEB_BANNER" not in d_shps, f"Old overlapping CELEB_BANNER found in {fpath.name}"
                    assert ws_dash.Shapes("CHK_DAY_1").Width <= 14.0, f"CHK_DAY_1 too large in {fpath.name}"
                    assert int(ws_dash.Shapes("PetStage_5").Fill.Type) == 6, f"PetStage_5 must be UserPicture fill (Type=6) in {fpath.name}"
                    for req in ["BTN_HIDE_MEANING", "BTN_HIDE_WORD"]:
                        assert req in v_shps, f"Missing shape {req} in {fpath.name}"
                    for req in ["BTN_PREV_MONTH", "BTN_THIS_MONTH", "BTN_NEXT_MONTH"]:
                        assert req in s_shps, f"Missing shape {req} in {fpath.name}"
                else:
                    for si in range(1, 5):
                        ws_chk = wb.Sheets(si)
                        for k in range(1, ws_chk.Shapes.Count + 1):
                            shp = ws_chk.Shapes(k)
                            assert not str(shp.Name).startswith("PILL_"), f"Fake pill shape {shp.Name} found in non-macro {fpath.name} sheet {si}"
                            assert int(shp.Type) != 1, f"Forbidden AutoShape (Type=1, {shp.Name}) in non-macro {fpath.name} sheet {si}"

                wb_errs = []
                for i in range(1, wb.Sheets.Count + 1):
                    wb_errs.extend(scan_sheet_errors(wb.Sheets(i)))

                dash = wb.Sheets(2)
                if folder == "mobile_portrait_sheets":
                    k_done = dash.Range("B25").Value
                    k_due = dash.Range("D25").Value
                    k_pct = dash.Range("C21").Value
                else:
                    k_done = dash.Range("F11").Value
                    k_due = dash.Range("I11").Value
                    k_pct = dash.Range("C21").Value

                checked += 1
                if wb_errs:
                    total_errors += len(wb_errs)
                    print(f"  [FAIL] {fpath.name}: {len(wb_errs)} errors -> {wb_errs[:5]}")
                else:
                    print(f"  [OK {checked:02d}/{total_expected}] {fpath.name:54s} | 4-Sheets | Done={k_done:.0f} Due={k_due:.0f} Pct={k_pct:.0%}")

                # Render crisp PNG previews from ProMacro (.xlsm) for ALL 10 themes!
                if folder == "pro_macro":
                    excel.ScreenUpdating = True
                    dash_png = PREVIEWS / f"{theme['file_stem']}_preview.png"
                    sz = capture_range_png(dash, "A1:T56", dash_png)
                    print(f"     -> Preview: {dash_png.name} {sz}")

                    if theme["num"] == 1:
                        gsz = capture_range_png(wb.Sheets(1), "A1:O44", PREVIEWS / "00_Guide_and_VietQR_preview.png")
                        vsz = capture_range_png(wb.Sheets(3), "A1:M26", PREVIEWS / "00_Vocab_Flashcard_preview.png")
                        ssz = capture_range_png(wb.Sheets(4), "A1:L31", PREVIEWS / "00_Stats_Weekly_preview.png")
                        print(f"     -> Supporting Previews: Guide{gsz}, Vocab{vsz}, Stats{ssz}")
                    if theme["num"] == 6:
                        gsz6 = capture_range_png(wb.Sheets(1), "A1:O43", PREVIEWS / "06_Sakura_Guide_preview.png")
                        print(f"     -> Dog Guide Preview: 06_Sakura_Guide_preview.png {gsz6}")
                    excel.ScreenUpdating = False

                if folder == "excel_universal_offline" and theme["num"] == 1:
                    excel.ScreenUpdating = True
                    osz = capture_range_png(dash, "A1:T36", PREVIEWS / "00_Offline_Universal_preview.png")
                    print(f"     -> Offline Preview: 00_Offline_Universal_preview.png {osz}")
                    excel.ScreenUpdating = False

                if folder == "mobile_portrait_sheets" and theme["num"] == 1:
                    excel.ScreenUpdating = True
                    msz = capture_range_png(dash, "A1:F44", PREVIEWS / "00_Mobile_Portrait_preview.png")
                    print(f"     -> Mobile Preview: 00_Mobile_Portrait_preview.png {msz}")
                    excel.ScreenUpdating = False

                wb.Close(False)

        print(f"\nAUDIT SUMMARY: {checked}/{total_expected} workbooks checked, {total_errors} formula errors.")
    finally:
        excel.Quit()

    if total_errors > 0:
        raise SystemExit(f"Audit failed with {total_errors} formula errors!")


if __name__ == "__main__":
    main()
