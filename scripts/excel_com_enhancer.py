"""
excel_com_enhancer.py (v3.0 — Unified 10 Themes: 01-05 Cats & 06-10 Dogs)
Post-processes all 10 pro_macro (.xlsm) and 10 excel_universal_offline (.xlsx) workbooks via Excel COM:
  1. Fits Astra's crisp anime landscape banners edge-to-edge into Guide (G1:N6) & Dashboard (F1:S6)
     with exact center-crop aspect ratio (READ-ONLY on assets/, uses temp file in system temp!).
  2. Injects Astra's 8 sleek pastel Rounded Rectangle Pill Buttons (Be Vietnam Pro, crisp centered text,
     ZERO clipping, ZERO grey Form Controls!):
       - Dashboard B9:S9: [◀ Hôm qua] [📅 Hôm nay] [Ngày mai ▶] [✨ FX: BẬT] [↩ Undo] [🎉 Thử Ăn Mừng]
       - Vocab B5:G5:     [🙈 Che Nghĩa: TẮT] [🙈 Che Từ: TẮT]
  3. Embeds Astra's 640x640 transparent sprites as pre-placed named stack SPR_HERO_S0..S5 inside B11:D19!
"""

import tempfile
from pathlib import Path
from PIL import Image
import win32com.client

from vocab_data import THEMES

ROOT = Path(r"D:\Excel-tracker")


def hex_to_bgr(hex_str: str, fallback: int = 0x8A6BD9) -> int:
    s = hex_str.strip().lstrip("#")
    if len(s) != 6:
        return fallback
    r, g, b = int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    return r + (g << 8) + (b << 16)


def add_cropped_banner(ws, img_path: Path, rng_addr: str, name: str, tmp_dir: Path):
    """Center-crop Astra's anime scenery banner to exact target cell range aspect ratio."""
    rng = ws.Range(rng_addr)
    pad = 1.5
    left, top = rng.Left + pad, rng.Top + pad
    w, h = rng.Width - 2 * pad, rng.Height - 2 * pad

    im = Image.open(img_path).convert("RGB")
    iw, ih = im.size
    target_ar = w / h
    cur_ar = iw / ih
    if cur_ar > target_ar:
        new_w = int(ih * target_ar)
        x0 = (iw - new_w) // 2
        im = im.crop((x0, 0, x0 + new_w, ih))
    else:
        new_h = int(iw / target_ar)
        y0 = (ih - new_h) // 2
        im = im.crop((0, y0, iw, y0 + new_h))

    # High-res 2x target pixels for razor-sharp rendering
    out_w = max(800, int(w * 2.2))
    out_h = max(180, int(h * 2.2))
    im = im.resize((out_w, out_h), Image.Resampling.LANCZOS)
    tmp_png = tmp_dir / f"{name}.png"
    im.save(tmp_png, "PNG", optimize=True)

    pic = ws.Shapes.AddPicture(str(tmp_png), 0, -1, left, top, w, h)
    pic.Name = name
    pic.Placement = 1
    return pic


def add_pill_shape(
    ws,
    name: str,
    text: str,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_bgr: int,
    border_bgr: int,
    font_bgr: int,
    on_action: str = "",
    font_size: float = 10.0,
):
    """Sleek Astra-standard pastel Rounded Rectangle Pill Button (msoShapeRoundedRectangle = 5)."""
    shp = ws.Shapes.AddShape(5, left, top, width, height)
    shp.Name = name
    shp.LockAspectRatio = 0
    try:
        shp.Adjustments[1] = 0.44
    except Exception:
        pass
    shp.Fill.Solid()
    shp.Fill.ForeColor.RGB = fill_bgr
    shp.Line.Visible = -1
    shp.Line.ForeColor.RGB = border_bgr
    shp.Line.Weight = 0.9

    shp.TextFrame.HorizontalAlignment = -4108  # xlCenter
    shp.TextFrame.VerticalAlignment = -4108
    tf2 = shp.TextFrame2
    tf2.AutoSize = 0
    tf2.WordWrap = 0
    tf2.VerticalAnchor = 3  # msoAnchorMiddle
    tf2.MarginLeft = 4
    tf2.MarginRight = 4
    tf2.MarginTop = 0
    tf2.MarginBottom = 0

    tr = tf2.TextRange
    tr.Text = text
    tr.ParagraphFormat.Alignment = 2  # msoAlignCenter
    tr.Font.Name = "Be Vietnam Pro"
    tr.Font.Size = font_size
    tr.Font.Bold = -1
    tr.Font.Fill.ForeColor.RGB = font_bgr

    if on_action:
        shp.OnAction = on_action
    shp.Placement = 1
    return shp


def add_pill_row(ws, addr: str, specs: list, inset: float, gap: float, max_h: float, fsize: float):
    tray = ws.Range(addr)
    h = min(max_h, tray.Height - 5.0)
    y = tray.Top + (tray.Height - h) / 2.0
    total_w = sum(s["weight"] for s in specs)
    unit = (tray.Width - 2 * inset - gap * (len(specs) - 1)) / total_w
    x = tray.Left + inset
    for s in specs:
        bw = unit * s["weight"]
        add_pill_shape(
            ws, s["name"], s["text"], x, y, bw, h,
            s["fill"], s["border"], s["font"], s.get("action", ""), font_size=fsize,
        )
        x += bw + gap


def add_form_checkboxes(ws, coords: list, on_action: str = "") -> int:
    """Place clean, flat 1-click Form Control CheckBoxes centered over `;;;` boolean cells (Excel 2016–365!)."""
    cb_w, cb_h = 13.5, 13.5
    added = 0
    for row_1, col_1 in coords:
        cell = ws.Cells(row_1, col_1)
        cur_val = bool(cell.Value)
        left = float(cell.Left) + max(0.5, (float(cell.Width) - cb_w) / 2.0)
        top = float(cell.Top) + max(0.5, (float(cell.Height) - cb_h) / 2.0)
        cb = ws.CheckBoxes().Add(left, top, cb_w, cb_h)
        cb.Caption = ""
        cb.Display3DShading = False
        cb.Placement = 1  # xlMoveAndSize
        cb.LinkedCell = cell.Address  # $F$16 etc. (set BEFORE setting cb.Value!)
        cb.Value = 1 if cur_val else -4146  # xlOn=1, xlOff=-4146
        if on_action:
            cb.OnAction = on_action
        added += 1
    return added


def add_linked_pet_hero(ws_dash, ws_pf):
    """Copy `_PetFrames!B2` and Paste(Link=True) as `PET_LINKED_HERO` driven by `=CurrentPetImg`!"""
    ws_pf.Visible = -1  # Briefly visible so Range.Copy() + Linked Paste succeeds cleanly
    ws_pf.Activate()
    ws_pf.Range("B2").Copy()

    ws_dash.Activate()
    pic = ws_dash.Pictures().Paste(Link=True)
    pic.Formula = "=CurrentPetImg"
    pic.Name = "PET_LINKED_HERO"
    pic.Placement = 1  # xlMoveAndSize
    try:
        pic.ShapeRange.Line.Visible = 0  # Remove any Linked Picture frame border
    except Exception:
        pass

    # Fit inside Dashboard `B11:D19` preserving exact aspect ratio of `_PetFrames!B2`
    stage_box = ws_dash.Range("B11:D19")
    pad = 8.0
    max_w = float(stage_box.Width) - 2.0 * pad
    max_h = float(stage_box.Height) - 2.0 * pad
    src_ratio = float(ws_pf.Range("B2").Width) / max(1.0, float(ws_pf.Range("B2").Height))
    tgt_h = max_h
    tgt_w = tgt_h * src_ratio
    if tgt_w > max_w:
        tgt_w = max_w
        tgt_h = tgt_w / src_ratio
    pic.Width = tgt_w
    pic.Height = tgt_h
    pic.Left = float(stage_box.Left) + (float(stage_box.Width) - tgt_w) / 2.0
    pic.Top = float(stage_box.Top) + (float(stage_box.Height) - tgt_h) / 2.0

    # Deeply hide `_PetFrames` so users only ever see the 4 clean sheets!
    ws_pf.Visible = 2  # xlSheetVeryHidden
    return pic


def enhance_pro_macro(excel, theme, fpath: Path, tmp_dir: Path):
    wb = excel.Workbooks.Open(str(fpath))
    try:
        ws_guide = wb.Sheets(1)
        ws_dash = wb.Sheets(2)
        ws_vocab = wb.Sheets(3)
        ws_stats = wb.Sheets(4)

        bgr_soft = hex_to_bgr(theme["bg_soft"])
        bgr_act = hex_to_bgr(theme["accent_light"])
        bgr_line = hex_to_bgr(theme["accent"])
        bgr_ink = hex_to_bgr(theme["text_dark"])

        # 1. Exact edge-to-edge Astra anime landscape banners on Guide & Dashboard
        add_cropped_banner(ws_guide, theme["banner_path"], "G1:N6", "GuideBanner", tmp_dir)
        add_cropped_banner(ws_dash, theme["banner_path"], "F1:S6", "DashBanner", tmp_dir)

        # 2. Dashboard Row 9 — 6 sleek rounded pastel pills (Be Vietnam Pro 10.5pt, spacious!)
        dash_pills = [
            {"name": "BTN_PREV_DAY", "text": "◀ Hôm qua", "weight": 1.0, "fill": bgr_soft, "border": bgr_line, "font": bgr_ink, "action": "BtnPrevDay"},
            {"name": "BTN_TODAY", "text": "📅 Hôm nay", "weight": 1.04, "fill": bgr_act, "border": bgr_line, "font": bgr_ink, "action": "BtnToday"},
            {"name": "BTN_NEXT_DAY", "text": "Ngày mai ▶", "weight": 1.0, "fill": bgr_soft, "border": bgr_line, "font": bgr_ink, "action": "BtnNextDay"},
            {"name": "BTN_FX_TOGGLE", "text": "✨ FX: BẬT", "weight": 1.0, "fill": bgr_act, "border": bgr_line, "font": bgr_ink, "action": "BtnToggleFX"},
            {"name": "BTN_UNDO", "text": "↩ Undo", "weight": 0.88, "fill": bgr_soft, "border": bgr_line, "font": bgr_ink, "action": "BtnUndoLast"},
            {"name": "BTN_DEMO_FX", "text": "🎉 Thử Ăn Mừng", "weight": 1.24, "fill": bgr_act, "border": bgr_line, "font": bgr_ink, "action": "BtnDemoCelebrate"},
        ]
        add_pill_row(ws_dash, "B9:S9", dash_pills, inset=7.0, gap=11.0, max_h=27.0, fsize=10.5)

        # 2b. Dashboard L14:M14 — Standout 🎲 Đổ Xúc Xắc Rounded Rectangle Pill right beside Daily Goal Table!
        bgr_accent = hex_to_bgr(theme["accent"])
        bgr_accent_dk = hex_to_bgr(theme["accent_dark"])
        bgr_white = 0xFFFFFF
        dice_pill = [
            {"name": "BTN_ROLL_DICE", "text": "🎲 Đổ Xúc Xắc", "weight": 1.0, "fill": bgr_accent, "border": bgr_accent_dk, "font": bgr_white, "action": "BtnRollDice"},
        ]
        add_pill_row(ws_dash, "L14:M14", dice_pill, inset=4.0, gap=0.0, max_h=26.0, fsize=10.5)

        # 3. Vocab Row 5 — 2 sleek rounded Flashcard pills
        vocab_pills = [
            {"name": "BTN_HIDE_MEANING", "text": "🙈 Che Nghĩa: TẮT", "weight": 1.0, "fill": bgr_soft, "border": bgr_line, "font": bgr_ink, "action": "BtnToggleHideMeaning"},
            {"name": "BTN_HIDE_WORD", "text": "🙈 Che Từ: TẮT", "weight": 1.0, "fill": bgr_soft, "border": bgr_line, "font": bgr_ink, "action": "BtnToggleHideWord"},
        ]
        add_pill_row(ws_vocab, "B5:G5", vocab_pills, inset=6.0, gap=10.0, max_h=28.0, fsize=10.5)

        # 4. Stats Row 5 — 3 sleek rounded Month Navigation pills (auto-saves Dashboard before switching!)
        stats_pills = [
            {"name": "BTN_PREV_MONTH", "text": "◀ Tháng trước", "weight": 1.0, "fill": bgr_soft, "border": bgr_line, "font": bgr_ink, "action": "BtnPrevMonth"},
            {"name": "BTN_THIS_MONTH", "text": "📅 Tháng này (Tự lưu & nạp)", "weight": 1.35, "fill": bgr_act, "border": bgr_line, "font": bgr_ink, "action": "BtnThisMonth"},
            {"name": "BTN_NEXT_MONTH", "text": "Tháng sau ▶", "weight": 1.0, "fill": bgr_soft, "border": bgr_line, "font": bgr_ink, "action": "BtnNextMonth"},
        ]
        add_pill_row(ws_stats, "B5:K5", stats_pills, inset=8.0, gap=14.0, max_h=27.0, fsize=10.5)

        # Ensure internal _History sheet stays xlSheetVeryHidden (2)
        if wb.Sheets.Count >= 5:
            wb.Sheets(5).Visible = 2

        # 4. Universal 1-click Form Control CheckBoxes over F16:F25 & B30:B35 (works in Excel 2016-365!)
        dash_cb_coords = [(r, 6) for r in range(16, 26)] + [(r, 2) for r in range(30, 36)]
        add_form_checkboxes(ws_dash, dash_cb_coords, on_action="OnDashCheckBoxClick")

        # 5. Named Sprite Stack SPR_HERO_S0..S5 directly from Astra's 640x640 transparent PNGs!
        stage_box = ws_dash.Range("B11:D19")
        pad = 10.0
        side = min(stage_box.Width - 2 * pad, stage_box.Height - 2 * pad)
        pl = stage_box.Left + (stage_box.Width - side) / 2.0
        pt = stage_box.Top + (stage_box.Height - side) / 2.0

        stage_files = [
            "stage_0_sleep.png",
            "stage_1_wakeup.png",
            "stage_2_study.png",
            "stage_3_confident.png",
            "stage_4_crowned.png",
            "stage_5_celebrate.png",
        ]
        for st, fname in enumerate(stage_files):
            img_path = str(theme["sprite_dir"] / fname)
            pic = ws_dash.Shapes.AddPicture(img_path, 0, -1, pl, pt, side, side)
            pic.Name = f"SPR_HERO_S{st}"
            pic.Visible = -1 if st == 5 else 0
            pic.Placement = 1

        ws_guide.Activate()
        excel.CalculateFull()
        wb.Save()
    finally:
        wb.Close(False)


def enhance_universal_offline(excel, theme, fpath: Path, tmp_dir: Path):
    wb = excel.Workbooks.Open(str(fpath))
    try:
        ws_guide = wb.Sheets(1)
        ws_dash = wb.Sheets(2)
        ws_vocab = wb.Sheets(3)
        ws_stats = wb.Sheets(4)
        ws_pf = wb.Worksheets("_PetFrames")

        bgr_soft = hex_to_bgr(theme["bg_soft"])
        bgr_act = hex_to_bgr(theme["accent_light"])
        bgr_line = hex_to_bgr(theme["accent"])
        bgr_ink = hex_to_bgr(theme["text_dark"])

        add_cropped_banner(ws_guide, theme["banner_path"], "G1:N6", "GuideBanner", tmp_dir)
        add_cropped_banner(ws_dash, theme["banner_path"], "F1:S6", "DashBanner", tmp_dir)

        off_pills = [
            {"name": "PILL_OFF_1", "text": "✨ Universal Offline", "weight": 1.0, "fill": bgr_act, "border": bgr_line, "font": bgr_ink},
            {"name": "PILL_OFF_2", "text": "🎯 Mục tiêu 6–10 ở J8", "weight": 1.06, "fill": bgr_soft, "border": bgr_line, "font": bgr_ink},
            {"name": "PILL_OFF_3", "text": "☑ Tích 1-click mọi Office", "weight": 1.08, "fill": bgr_soft, "border": bgr_line, "font": bgr_ink},
            {"name": "PILL_OFF_4", "text": "📚 4 Sheet gọn sạch", "weight": 1.0, "fill": bgr_soft, "border": bgr_line, "font": bgr_ink},
            {"name": "PILL_OFF_5", "text": "🐾 Tự lớn 6 mốc", "weight": 1.0, "fill": bgr_act, "border": bgr_line, "font": bgr_ink},
        ]
        add_pill_row(ws_dash, "B9:S9", off_pills, inset=7.0, gap=10.0, max_h=27.0, fsize=10.0)

        off_dice = [
            {"name": "PILL_DICE_HINT", "text": "🎲 Dropdown / Gõ tay", "weight": 1.0, "fill": bgr_act, "border": bgr_line, "font": bgr_ink},
        ]
        add_pill_row(ws_dash, "L14:M14", off_dice, inset=4.0, gap=0.0, max_h=25.0, fsize=9.5)

        off_stats_pills = [
            {"name": "PILL_ST_1", "text": "📅 Chọn Tháng & Năm tại C4 – E4", "weight": 1.1, "fill": bgr_act, "border": bgr_line, "font": bgr_ink},
            {"name": "PILL_ST_2", "text": "🔎 Lọc chi tiết Tuần 1–5 tại G4", "weight": 1.1, "fill": bgr_soft, "border": bgr_line, "font": bgr_ink},
            {"name": "PILL_ST_3", "text": "📊 Tự tính đúng lịch 5 Tuần & Biểu đồ", "weight": 1.15, "fill": bgr_act, "border": bgr_line, "font": bgr_ink},
        ]
        add_pill_row(ws_stats, "B5:K5", off_stats_pills, inset=8.0, gap=12.0, max_h=27.0, fsize=10.0)

        # 1-Click Form Control CheckBoxes on Dashboard (F16:F25 + B30:B35) AND Vocab Flashcards (D5, G5)!
        dash_cb_coords = [(r, 6) for r in range(16, 26)] + [(r, 2) for r in range(30, 36)]
        add_form_checkboxes(ws_dash, dash_cb_coords)
        add_form_checkboxes(ws_vocab, [(5, 4), (5, 7)])

        # Live 6-stage Dynamic Linked Picture (=CurrentPetImg) with zero Macro!
        add_linked_pet_hero(ws_dash, ws_pf)

        ws_guide.Activate()
        excel.CalculateFull()
        wb.Save()
    finally:
        wb.Close(False)


def main():
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    excel.AutomationSecurity = 3

    with tempfile.TemporaryDirectory(prefix="vocab_banners_") as td:
        tmp_dir = Path(td)
        try:
            print("=== ENHANCING ALL 20 DESKTOP EXCEL WORKBOOKS (10 PRO + 10 OFFLINE) VIA COM ===")
            for theme in THEMES:
                pro_p = ROOT / "templates" / "pro_macro" / f"{theme['file_stem']}_ProMacro.xlsm"
                enhance_pro_macro(excel, theme, pro_p, tmp_dir)
                print(f"  [PRO {theme['num']:02d}/10]     Banners + 8 Pills + SPR_HERO_S0..S5 -> {pro_p.name}")

                off_p = ROOT / "templates" / "excel_universal_offline" / f"{theme['file_stem']}_UniversalOffline.xlsx"
                enhance_universal_offline(excel, theme, off_p, tmp_dir)
                print(f"  [OFFLINE {theme['num']:02d}/10] Banners + Pastel Pills              -> {off_p.name}")
            print("Done! All 20 desktop workbooks enhanced cleanly via Excel COM.")
        finally:
            excel.Quit()


if __name__ == "__main__":
    main()
