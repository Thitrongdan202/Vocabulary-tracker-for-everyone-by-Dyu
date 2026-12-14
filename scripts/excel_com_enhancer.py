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

import argparse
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


def add_pastel_shape_checkboxes(ws, theme: dict, day_coords: list, srs_coords: list, on_action: str = "ToggleVocabCheck") -> int:
    """
    Create custom 17.5x17.5pt Rounded Rectangle CheckBox Shapes (Habit Tracker aesthetic)
    centered over `;;;` boolean cells in ProMacro:
      - Unchecked (FALSE): #FFFFFF fill, 1.25pt dusty pastel border, empty text
      - Checked   (TRUE):  theme accent fill & border, bold crisp white ✓ centered!
    """
    cb_sz = 17.5
    bgr_white = 0xFFFFFF
    bgr_accent = hex_to_bgr(theme["accent"])
    bgr_box_off = hex_to_bgr(theme["check_box"])
    added = 0

    all_items = [(f"CHK_DAY_{i+1}", r, c) for i, (r, c) in enumerate(day_coords)] + [
        (f"CHK_SRS_{i+1}", r, c) for i, (r, c) in enumerate(srs_coords)
    ]
    for shp_name, row_1, col_1 in all_items:
        cell = ws.Cells(row_1, col_1)
        is_chk = bool(cell.Value)
        left = float(cell.Left) + max(0.5, (float(cell.Width) - cb_sz) / 2.0)
        top = float(cell.Top) + max(0.5, (float(cell.Height) - cb_sz) / 2.0)

        shp = ws.Shapes.AddShape(5, left, top, cb_sz, cb_sz)  # msoShapeRoundedRectangle = 5
        shp.Name = shp_name
        shp.LockAspectRatio = -1
        try:
            shp.Adjustments[1] = 0.22
        except Exception:
            pass
        shp.Placement = 1  # xlMoveAndSize

        shp.Fill.Solid()
        shp.Fill.ForeColor.RGB = bgr_accent if is_chk else bgr_white
        shp.Line.Visible = -1
        shp.Line.Weight = 1.25
        shp.Line.ForeColor.RGB = bgr_accent if is_chk else bgr_box_off

        shp.TextFrame.HorizontalAlignment = -4108
        shp.TextFrame.VerticalAlignment = -4108
        tf2 = shp.TextFrame2
        tf2.AutoSize = 0
        tf2.WordWrap = 0
        tf2.VerticalAnchor = 3  # msoAnchorMiddle
        tf2.MarginLeft = 0
        tf2.MarginRight = 0
        tf2.MarginTop = 0
        tf2.MarginBottom = 0

        tr = tf2.TextRange
        tr.Text = "\u2713" if is_chk else ""
        tr.ParagraphFormat.Alignment = 2
        tr.Font.Name = "Be Vietnam Pro"
        tr.Font.Size = 11.5
        tr.Font.Bold = -1
        tr.Font.Fill.ForeColor.RGB = bgr_white

        if on_action:
            shp.OnAction = on_action
        added += 1
    return added


def add_celebration_banner_and_sparks(ws_dash, theme: dict):
    """
    Pre-place permanent CELEB_BANNER right at B10:D10 (Pet Frame header bar, BELOW Rows 1-6
    Title Plaque) and 10 lightweight hidden FX_SPARK_1..10 shapes inside B11:D19 so hitting 100%
    never stutters via AddShape/DeleteShape churn!
    """
    bgr_light = hex_to_bgr(theme["accent_light"])
    bgr_accent = hex_to_bgr(theme["accent"])
    bgr_ink = hex_to_bgr(theme["text_dark"])
    bgr_sec = hex_to_bgr(theme["secondary"])
    bgr_ter = hex_to_bgr(theme["tertiary"])

    hdr = ws_dash.Range("B10:D10")
    cb = ws_dash.Shapes.AddShape(5, float(hdr.Left) + 1.0, float(hdr.Top) - 1.5, float(hdr.Width) - 2.0, 33.0)
    cb.Name = "CELEB_BANNER"
    try:
        cb.Adjustments[1] = 0.28
    except Exception:
        pass
    cb.Fill.Solid()
    cb.Fill.ForeColor.RGB = bgr_light
    cb.Line.Visible = -1
    cb.Line.Weight = 1.5
    cb.Line.ForeColor.RGB = bgr_accent
    cb.Placement = 1

    tf2 = cb.TextFrame2
    tf2.WordWrap = -1
    tf2.VerticalAnchor = 3
    tf2.MarginLeft = 6
    tf2.MarginRight = 6
    tf2.MarginTop = 2
    tf2.MarginBottom = 2
    tr = tf2.TextRange
    tr.Text = f"🎉 CHÚC MỪNG! Đạt 100% hôm nay — {theme['vn_name']} đang ăn mừng!"
    tr.ParagraphFormat.Alignment = 2
    tr.Font.Name = "Be Vietnam Pro"
    tr.Font.Size = 8.8
    tr.Font.Bold = -1
    tr.Font.Fill.ForeColor.RGB = bgr_ink
    cb.Visible = -1  # Initial workbook starts at 8/8 = 100%

    box = ws_dash.Range("B11:D19")
    bx, by, bw, bh = float(box.Left), float(box.Top), float(box.Width), float(box.Height)
    pal = [bgr_accent, bgr_sec, bgr_ter, bgr_light, 0x70E0FF]
    coords = [
        (0.14, 0.16), (0.30, 0.10), (0.50, 0.14), (0.70, 0.10), (0.86, 0.16),
        (0.12, 0.42), (0.88, 0.42), (0.18, 0.68), (0.82, 0.68), (0.50, 0.78),
    ]
    for k, (rx, ry) in enumerate(coords, start=1):
        mso_type = 21 if (k % 2 == 0) else 92  # msoShapeHeart=21, msoShape5pointStar=92
        sz = 10.5 if (k % 3 == 0) else 8.5
        sp = ws_dash.Shapes.AddShape(mso_type, bx + bw * rx - sz / 2.0, by + bh * ry - sz / 2.0, sz, sz)
        sp.Name = f"FX_SPARK_{k}"
        sp.Fill.Solid()
        sp.Fill.ForeColor.RGB = pal[(k - 1) % len(pal)]
        sp.Line.Visible = 0
        sp.Placement = 1
        sp.Visible = 0


def fix_donut_center_textbox(ws_dash, ws_stats, theme: dict):
    """
    Disable ALL Donut slice data labels and embed a crisp formula-linked transparent TextBox
    (`DONUT_PCT_LBL`) dead-center inside Chart 1's hollow white center!
    """
    if ws_dash.ChartObjects().Count < 1:
        return
    ch_obj = ws_dash.ChartObjects(1)
    ch = ch_obj.Chart

    # Remove any slice data labels on all series
    for s_idx in range(1, ch.SeriesCollection().Count + 1):
        try:
            ch.SeriesCollection(s_idx).HasDataLabels = False
        except Exception:
            pass

    # Clean up prior DONUT_PCT_LBL if present
    for k in range(ch.Shapes.Count, 0, -1):
        try:
            if ch.Shapes(k).Name == "DONUT_PCT_LBL":
                ch.Shapes(k).Delete()
        except Exception:
            pass

    prof = theme["chart_profile"]
    if prof == "ragdoll":
        target_formula = f"='{ws_stats.Name}'!$Y$2"
        y_ratio = 0.56
        font_sz = 16.0
    elif prof == "aurora":
        target_formula = f"='{ws_stats.Name}'!$AN$2"
        y_ratio = 0.56
        font_sz = 16.0
    elif prof in ("shorthair", "seal"):
        target_formula = f"='{ws_dash.Name}'!$C$21"
        y_ratio = 0.50
        font_sz = 16.0
    else:
        target_formula = f"='{ws_dash.Name}'!$C$21"
        y_ratio = 0.50
        font_sz = 18.0

    # Ensure PlotArea coordinates are finalized cleanly before computing InsideLeft/InsideTop
    pa = ch.PlotArea
    cx = float(pa.InsideLeft) + float(pa.InsideWidth) / 2.0
    cy = float(pa.InsideTop) + float(pa.InsideHeight) * y_ratio
    tb_w, tb_h = 74.0, 28.0

    tb = ch.Shapes.AddTextbox(1, cx - tb_w / 2.0, cy - tb_h / 2.0, tb_w, tb_h)
    tb.Name = "DONUT_PCT_LBL"
    tb.Fill.Visible = 0
    tb.Line.Visible = 0
    tb.OLEFormat.Object.Formula = target_formula

    tb.TextFrame.HorizontalAlignment = -4108
    tb.TextFrame.VerticalAlignment = -4108
    tf2 = tb.TextFrame2
    tf2.AutoSize = 0
    tf2.WordWrap = 0
    tf2.VerticalAnchor = 3
    tf2.MarginLeft = 0
    tf2.MarginRight = 0
    tf2.MarginTop = 0
    tf2.MarginBottom = 0

    tr = tf2.TextRange
    tr.ParagraphFormat.Alignment = 2
    tr.Font.Name = "Be Vietnam Pro"
    tr.Font.Size = font_sz
    tr.Font.Bold = -1
    tr.Font.Fill.ForeColor.RGB = hex_to_bgr(theme["accent_dark"])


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

        # 4. Custom 1-click Pastel Rounded-Rectangle CheckBoxes (Habit Tracker aesthetic, ZERO black Form CheckBoxes!)
        day_coords = [(r, 6) for r in range(16, 26)]
        srs_coords = [(r, 2) for r in range(30, 36)]
        add_pastel_shape_checkboxes(ws_dash, theme, day_coords, srs_coords, on_action="ToggleVocabCheck")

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

        # 6. Pre-placed Pet-Header Celebration Banner (B10:D10) & hidden FX sparks + Centered Donut TextBox!
        add_celebration_banner_and_sparks(ws_dash, theme)
        fix_donut_center_textbox(ws_dash, ws_stats, theme)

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

        add_cropped_banner(ws_guide, theme["banner_path"], "G1:N6", "GuideBanner", tmp_dir)
        add_cropped_banner(ws_dash, theme["banner_path"], "F1:S6", "DashBanner", tmp_dir)

        # 1-Click Form Control CheckBoxes on Dashboard (F16:F25 + B30:B35) AND Vocab Flashcards (D5, G5)!
        dash_cb_coords = [(r, 6) for r in range(16, 26)] + [(r, 2) for r in range(30, 36)]
        add_form_checkboxes(ws_dash, dash_cb_coords)
        add_form_checkboxes(ws_vocab, [(5, 4), (5, 7)])

        # Live 6-stage Dynamic Linked Picture (=CurrentPetImg) + Centered Donut TextBox!
        add_linked_pet_hero(ws_dash, ws_pf)
        fix_donut_center_textbox(ws_dash, ws_stats, theme)

        ws_guide.Activate()
        excel.CalculateFull()
        wb.Save()
    finally:
        wb.Close(False)


def enhance_donut_only(excel, theme, fpath: Path):
    """Preserve Google Sheets & Mobile Native CheckBoxes 100% intact while centering Chart 1 Donut % TextBox!"""
    wb = excel.Workbooks.Open(str(fpath))
    try:
        ws_guide = wb.Sheets(1)
        ws_dash = wb.Sheets(2)
        ws_stats = wb.Sheets(4)
        fix_donut_center_textbox(ws_dash, ws_stats, theme)
        ws_guide.Activate()
        excel.CalculateFull()
        wb.Save()
    finally:
        wb.Close(False)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--min-num", type=int, default=1)
    parser.add_argument("--max-num", type=int, default=999)
    args = parser.parse_args()
    selected = [t for t in THEMES if args.min_num <= t["num"] <= args.max_num]

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    excel.AutomationSecurity = 3

    with tempfile.TemporaryDirectory(prefix="vocab_banners_") as td:
        tmp_dir = Path(td)
        try:
            print(f"=== ENHANCING {len(selected)*4} WORKBOOKS (PRO + OFFLINE + GS + MOBILE DONUT CENTER) VIA COM ===")
            for idx, theme in enumerate(selected, start=1):
                pro_p = ROOT / "templates" / "pro_macro" / f"{theme['file_stem']}_ProMacro.xlsm"
                enhance_pro_macro(excel, theme, pro_p, tmp_dir)
                print(f"  [PRO {theme['num']:02d} ({idx:02d}/{len(selected)})]     Banners + PastelCheckShapes + CELEB_BANNER + DonutPct -> {pro_p.name}")

                off_p = ROOT / "templates" / "excel_universal_offline" / f"{theme['file_stem']}_UniversalOffline.xlsx"
                enhance_universal_offline(excel, theme, off_p, tmp_dir)
                print(f"  [OFFLINE {theme['num']:02d} ({idx:02d}/{len(selected)})] Banners + FormCheckBoxes + LinkedPet + DonutPct  -> {off_p.name}")

                gs_p = ROOT / "templates" / "google_sheets_edition" / f"{theme['file_stem']}_GoogleSheets.xlsx"
                enhance_donut_only(excel, theme, gs_p)

                mob_p = ROOT / "templates" / "mobile_portrait_sheets" / f"{theme['file_stem']}_MobilePortrait.xlsx"
                enhance_donut_only(excel, theme, mob_p)
            print(f"Done! All {len(selected)*4} workbooks enhanced cleanly via Excel COM.")
        finally:
            excel.Quit()


if __name__ == "__main__":
    main()
