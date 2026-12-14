"""
build_templates.py (v3.0 — Unified 10-Theme 4-Sheet Master Builder)
Generates all 40 workbooks for "Vocabulary Tracker for Everyone by Dyu":
  10 Themes (01-05 Cats + 06-10 Japanese Dogs) x 4 Editions:
    1. templates/pro_macro/*.xlsm                (enhanced by excel_com_enhancer.py with 8 Rounded Pill Shapes + SPR_HERO_S0..S5 + VBA)
    2. templates/excel_universal_offline/*.xlsx  (pure classic formulas + pastel pills, zero macros)
    3. templates/google_sheets_edition/*.xlsx    (Google Sheets Desktop optimized, strictly 4 sheets)
    4. templates/mobile_portrait_sheets/*.xlsx   (1-column rounded vertical layout for Mobile/iPad)

STRICT RULES ENFORCED:
  - READ-ONLY on assets/cats/, assets/dogs/, assets/backgrounds/ (NEVER overwrites Astra's assets!)
  - STRICTLY 4 SHEETS ONLY (NO _Database, NO _Calc!):
      1. 📖 Hướng Dẫn
      2. 🐱 Dashboard (01-05) / 🐶 Dashboard (06-10)
      3. 📚 Kho Từ Vựng (Single Source of Truth: 40 multilingual words + auto SRS)
      4. 📊 Thống Kê Tuần & Tháng (+ hidden off-screen helper Cols N:AB for charts & VBA config)
  - Habit-Tracker Pastel Checkboxes (white bg + pastel ☐ unchecked; theme pastel fill + white ☑ + soft row tint checked!)
  - Widened Badge Status col so '✅ Đã mở khóa' always stays cleanly on 1 single line!
"""

import io
from datetime import date, timedelta
from pathlib import Path
from PIL import Image
import xlsxwriter

from vocab_data import THEMES, build_vocab_rows
from vba_builder import compile_vba_project

ROOT = Path(r"D:\Excel-tracker")
ASSETS = ROOT / "assets"
QR_PATH = ASSETS / "qr_monster.png"
VBA_DIR = ROOT / "vba_scripts"
VBA_BIN = VBA_DIR / "vbaProject.bin"

FONT_TITLE = "Quicksand"
FONT_BODY = "Be Vietnam Pro"

SH_GUIDE = "📖 Hướng Dẫn"
SH_VOCAB = "📚 Kho Từ Vựng"
SH_STATS = "📊 Thống Kê Tuần & Tháng"

TODAY = date.today()


def png_bytes_96dpi(img_path: Path, target_w: int, target_h: int) -> io.BytesIO:
    """In-memory high-res resize normalized strictly to 96 DPI so xlsxwriter sizes images pixel-exact (ZERO writes to assets/)."""
    im = Image.open(img_path).convert("RGBA")
    im.thumbnail((target_w, target_h), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, format="PNG", dpi=(96, 96), optimize=True)
    buf.seek(0)
    return buf


def cropped_banner_bytes(banner_path: Path, target_w: int, target_h: int) -> io.BytesIO:
    """In-memory center-crop resize of Astra's anime scenery banner normalized to 96 DPI (READ-ONLY on assets/)."""
    im = Image.open(banner_path).convert("RGB")
    iw, ih = im.size
    target_ar = target_w / target_h
    cur_ar = iw / ih
    if cur_ar > target_ar:
        new_w = int(ih * target_ar)
        x0 = (iw - new_w) // 2
        im = im.crop((x0, 0, x0 + new_w, ih))
    else:
        new_h = int(iw / target_ar)
        y0 = (ih - new_h) // 2
        im = im.crop((0, y0, iw, y0 + new_h))
    im = im.resize((target_w, target_h), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, format="PNG", dpi=(96, 96), optimize=True)
    buf.seek(0)
    return buf


def make_formats(wb, theme, is_mobile=False):
    t = theme
    base_sz = 12 if is_mobile else 10
    hdr_sz = 13 if is_mobile else 10.5

    def f(**kw):
        props = {
            "font_name": FONT_BODY,
            "font_size": base_sz,
            "font_color": t["text_dark"],
            "valign": "vcenter",
        }
        props.update(kw)
        return wb.add_format(props)

    return {
        "canvas": f(bg_color=t["bg_outer"]),
        # Crisp Milk-White Header Title Plaque (Sakura Shiba Inu style — never drowns text!)
        "plaque_kicker": f(
            font_size=9 if not is_mobile else 10,
            bold=True,
            font_color=t["accent"],
            bg_color="#FFFFFF",
            top=1, left=1, right=1,
            border_color=t["border"],
            align="center",
            valign="bottom",
        ),
        "plaque_title": f(
            font_name=FONT_TITLE,
            font_size=18 if not is_mobile else 17,
            bold=True,
            font_color=t["accent_dark"],
            bg_color="#FFFFFF",
            left=1, right=1,
            border_color=t["border"],
            align="center",
            valign="vcenter",
        ),
        "plaque_sub": f(
            font_size=9.5 if not is_mobile else 10.5,
            bold=True,
            font_color=t["text_muted"],
            bg_color="#FFFFFF",
            bottom=1, left=1, right=1,
            border_color=t["border"],
            align="center",
            valign="top",
        ),
        "banner_frame": f(
            bg_color="#FFFFFF",
            border=1,
            border_color=t["border"],
        ),
        "card_title": f(
            font_name=FONT_TITLE,
            font_size=14 if is_mobile else 12,
            bold=True,
            font_color=t["accent_dark"],
            bg_color=t["bg_soft"],
            border=1,
            border_color=t["border"],
            align="left",
            indent=1,
        ),
        "card_title_center": f(
            font_name=FONT_TITLE,
            font_size=14 if is_mobile else 12,
            bold=True,
            font_color=t["accent_dark"],
            bg_color=t["bg_soft"],
            border=1,
            border_color=t["border"],
            align="center",
        ),
        "card_body": f(
            bg_color=t["card_bg"],
            border=1,
            border_color=t["border"],
            text_wrap=True,
            align="left",
            valign="top",
        ),
        "card_body_center": f(
            bg_color=t["card_bg"],
            border=1,
            border_color=t["border"],
            text_wrap=True,
            align="center",
            valign="vcenter",
        ),
        "kpi_label": f(
            font_size=10 if is_mobile else 9,
            bold=True,
            font_color=t["text_muted"],
            bg_color=t["card_bg"],
            top=2, top_color=t["accent"],
            left=1, right=1,
            left_color=t["border"], right_color=t["border"],
            align="center",
        ),
        "kpi_val": f(
            font_name=FONT_TITLE,
            font_size=22 if is_mobile else 20,
            bold=True,
            font_color=t["accent_dark"],
            bg_color=t["card_bg"],
            left=1, right=1,
            left_color=t["border"], right_color=t["border"],
            align="center",
        ),
        "kpi_pct": f(
            font_name=FONT_TITLE,
            font_size=22 if is_mobile else 20,
            bold=True,
            font_color=t["accent_dark"],
            bg_color=t["card_bg"],
            left=1, right=1,
            left_color=t["border"], right_color=t["border"],
            align="center",
            num_format="0%",
        ),
        "kpi_sub": f(
            font_size=9 if is_mobile else 8.5,
            font_color=t["text_muted"],
            bg_color=t["card_cream"],
            bottom=1, left=1, right=1,
            border_color=t["border"],
            align="center",
        ),
        "ctrl_label": f(
            bold=True,
            font_size=11 if is_mobile else 9.5,
            font_color=t["text_dark"],
            bg_color=t["bg_soft"],
            border=1,
            border_color=t["border"],
            align="right",
        ),
        "ctrl_input": f(
            bold=True,
            font_size=12 if is_mobile else 11,
            font_color=t["accent_dark"],
            bg_color="#FFFFFF",
            border=2,
            border_color=t["accent"],
            align="center",
        ),
        "ctrl_date": f(
            bold=True,
            font_size=12 if is_mobile else 10.5,
            font_color=t["accent_dark"],
            bg_color="#FFFFFF",
            border=2,
            border_color=t["accent"],
            align="center",
            num_format="yyyy-mm-dd",
        ),
        "pill_tray": f(
            bg_color=t["card_cream"],
            border=1,
            border_color=t["border"],
            align="center",
        ),
        "stage_badge": f(
            font_name=FONT_TITLE,
            font_size=14 if is_mobile else 12,
            bold=True,
            font_color=t["accent_dark"],
            bg_color=t["accent_light"],
            border=1,
            border_color=t["accent"],
            align="center",
        ),
        "stage_pct": f(
            font_name=FONT_TITLE,
            font_size=18 if is_mobile else 16,
            bold=True,
            font_color=t["text_dark"],
            bg_color=t["card_bg"],
            border=1,
            border_color=t["border"],
            align="center",
            num_format="0%",
        ),
        "progress_bar": f(
            font_name="Segoe UI Symbol",
            font_size=12 if is_mobile else 11,
            bold=True,
            font_color=t["accent"],
            bg_color=t["card_cream"],
            border=1,
            border_color=t["border"],
            align="center",
        ),
        "tbl_hdr": f(
            font_name=FONT_TITLE,
            font_size=hdr_sz,
            bold=True,
            font_color="#FFFFFF",
            bg_color=t["accent"],
            border=1,
            border_color=t["accent_dark"],
            align="center",
            valign="vcenter",
            text_wrap=True,
        ),
        "tbl_cell": f(
            bg_color="#FFFFFF",
            border=1,
            border_color=t["border"],
            align="left",
            valign="vcenter",
            text_wrap=True,
        ),
        "tbl_cell_alt": f(
            bg_color=t["card_cream"],
            border=1,
            border_color=t["border"],
            align="left",
            valign="vcenter",
            text_wrap=True,
        ),
        "tbl_center": f(
            bg_color="#FFFFFF",
            border=1,
            border_color=t["border"],
            align="center",
            valign="vcenter",
            text_wrap=True,
        ),
        "tbl_center_alt": f(
            bg_color=t["card_cream"],
            border=1,
            border_color=t["border"],
            align="center",
            valign="vcenter",
            text_wrap=True,
        ),
        # HABIT TRACKER STYLE PASTEL CHECKBOX (Unchecked base: cream-white bg + soft theme pastel ☐!)
        "tbl_check": f(
            font_name="Segoe UI Symbol",
            font_size=17 if is_mobile else 15,
            bold=True,
            font_color=t["unchecked_sym"],
            bg_color="#FFFDF9",
            border=1,
            border_color=t["border"],
            align="center",
            valign="vcenter",
        ),
        "tbl_date": f(
            bg_color="#FFFFFF",
            border=1,
            border_color=t["border"],
            align="center",
            valign="vcenter",
            num_format="yyyy-mm-dd",
        ),
        "tbl_date_alt": f(
            bg_color=t["card_cream"],
            border=1,
            border_color=t["border"],
            align="center",
            valign="vcenter",
            num_format="yyyy-mm-dd",
        ),
        "tbl_pct": f(
            bg_color="#FFFFFF",
            border=1,
            border_color=t["border"],
            align="center",
            valign="vcenter",
            bold=True,
            num_format="0%",
        ),
        "tbl_word": f(
            bold=True,
            font_size=12 if is_mobile else 10,
            font_color=t["text_dark"],
            bg_color="#FFFFFF",
            border=1,
            border_color=t["border"],
            align="left",
            valign="vcenter",
            text_wrap=True,
        ),
        "tbl_word_alt": f(
            bold=True,
            font_size=12 if is_mobile else 10,
            font_color=t["text_dark"],
            bg_color=t["card_cream"],
            border=1,
            border_color=t["border"],
            align="left",
            valign="vcenter",
            text_wrap=True,
        ),
        "sec_banner": f(
            font_name=FONT_TITLE,
            font_size=15 if is_mobile else 14,
            bold=True,
            font_color=t["text_dark"],
            bg_color=t["accent_light"],
            border=1,
            border_color=t["accent"],
            align="center",
        ),
        "tip_bar": f(
            font_size=9.5,
            italic=True,
            font_color=t["accent_dark"],
            bg_color=t["bg_soft"],
            border=1,
            border_color=t["border"],
            align="center",
            text_wrap=True,
        ),
        "qr_title": f(
            font_name=FONT_TITLE,
            font_size=13,
            bold=True,
            font_color=t["accent_dark"],
            bg_color=t["accent_light"],
            border=1,
            border_color=t["accent"],
            align="center",
        ),
        "qr_info": f(
            font_size=10,
            bold=True,
            font_color=t["text_dark"],
            bg_color="#FFFFFF",
            border=1,
            border_color=t["border"],
            align="center",
            text_wrap=True,
        ),
        "rank_legend": f(
            font_size=10,
            bold=True,
            font_color=t["text_dark"],
            bg_color="#FFFFFF",
            border=1,
            border_color=t["border"],
            align="center",
            valign="vcenter",
            text_wrap=True,
        ),
        "strip_cap": f(
            font_name=FONT_TITLE,
            font_size=9.5,
            bold=True,
            font_color=t["accent_dark"],
            bg_color=t["bg_soft"],
            border=1,
            border_color=t["border"],
            align="center",
            text_wrap=True,
        ),
        # Conditional formatting styles
        "cf_hide_white": wb.add_format({"font_color": "#FFFFFF", "bg_color": "#FFFFFF"}),
        "cf_new": wb.add_format({"bg_color": "#FFE4EC", "font_color": "#B83B64", "bold": True}),
        "cf_review": wb.add_format({"bg_color": "#FFF2CC", "font_color": "#9C6500", "bold": True}),
        "cf_master": wb.add_format({"bg_color": "#DFF5E3", "font_color": "#266B36", "bold": True}),
        "cf_due": wb.add_format({"bg_color": "#FFE6E6", "font_color": "#B83232", "bold": True}),
        "cf_rank_s": wb.add_format({"bg_color": "#FFF0B3", "font_color": "#996500", "bold": True}),
        "cf_rank_a": wb.add_format({"bg_color": "#DFF5E3", "font_color": "#266B36", "bold": True}),
        "cf_rank_b": wb.add_format({"bg_color": "#E0F0FF", "font_color": "#245C8A", "bold": True}),
        "cf_rank_c": wb.add_format({"bg_color": "#FCE8DC", "font_color": "#9E4B24", "bold": True}),
        "cf_unlocked": wb.add_format({"bg_color": "#DFF5E3", "font_color": "#236634", "bold": True}),
        "cf_locked": wb.add_format({"bg_color": "#F2F2F2", "font_color": "#7A7A7A"}),
        "cf_stage_on": wb.add_format({"bg_color": t["accent_light"], "font_color": t["accent_dark"], "bold": True}),
        "cf_pill_on": wb.add_format({"bg_color": t["accent"], "font_color": "#FFFFFF", "bold": True}),
        # HABIT TRACKER PASTEL CHECKBOX: Checked = rich medium theme pastel fill + crisp white ☑!
        "cf_check_on": wb.add_format({"bg_color": t["accent"], "font_color": "#FFFFFF", "bold": True}),
        # Checked vocabulary row = ultra-soft theme pastel tint!
        "cf_row_on": wb.add_format({"bg_color": t["row_checked"]}),
        # Harmonized theme pastel status badge for 'Đã thuộc'!
        "cf_status_done": wb.add_format({"bg_color": t["accent_light"], "font_color": t["accent_dark"], "bold": True}),
        "cf_status_todo": wb.add_format({"bg_color": "#FFF8E6", "font_color": "#8F6218", "bold": True}),
        # Hidden calc helper plain format
        "calc_cell": wb.add_format({"font_name": FONT_BODY, "font_size": 9, "align": "center"}),
        "calc_pct": wb.add_format({"font_name": FONT_BODY, "font_size": 9, "align": "center", "num_format": "0%"}),
        "calc_date": wb.add_format({"font_name": FONT_BODY, "font_size": 9, "align": "center", "num_format": "yyyy-mm-dd"}),
    }


def paint_canvas(ws, max_row, max_col, fmt):
    for r in range(max_row):
        for c in range(max_col):
            ws.write_blank(r, c, None, fmt)


# =============================================================================
# SHEET 1: 📖 Hướng Dẫn (ALWAYS Tab #1)
# =============================================================================
def build_guide_sheet(wb, ws, theme, fmt, edition, sh_dash, is_mobile=False):
    ws.set_tab_color(theme["tab_color"])
    ws.hide_gridlines(2)
    ws.set_zoom(92 if not is_mobile else 100)
    pet = theme["pet_noun_vn"]

    edition_notes = {
        "pro_macro": (
            "Excel Pro Macro (.xlsm)",
            f"• Nhấn 'Enable Content' khi mở lần đầu để bật bộ 8 nút bo tròn pastel & hiệu ứng ăn mừng.\n"
            f"• Trên {sh_dash}: tích ☑ (hoặc double-click) từng từ — {pet} tiến hóa qua 6 mốc tức thì (<5ms)!\n"
            f"• Chạm 100% mục tiêu (6–10 từ/ngày) -> {pet} ăn mừng cùng mưa hạt pastel lung linh!\n"
            f"• Bấm [Hôm qua] / [Hôm nay] / [Ngày mai] để tự đồng bộ trực tiếp theo Ngày học trên Kho Từ Vựng."
        ),
        "excel_universal_offline": (
            "Excel Universal Offline (.xlsx)",
            f"• 100% công thức chuẩn & Conditional Formatting — tương thích mọi bản Excel Windows/Mac cũ & mới.\n"
            f"• Không cần Macro, mở dùng offline ngay không hiện cảnh báo bảo mật.\n"
            f"• Chọn ☑ tại cột Tích trên {sh_dash} để cập nhật tiến độ, Donut và 6 mốc lớn lên của {pet}!"
        ),
        "google_sheets_edition": (
            "Google Sheets Edition (.xlsx)",
            f"• Tải lên Google Drive -> Mở bằng Google Trang tính (Google Sheets Desktop).\n"
            f"• Chỉ gồm đúng 4 sheet gọn sạch (không có _Database thừa), sẵn sàng cho bạn gắn script lưu dữ liệu riêng."
        ),
        "mobile_portrait_sheets": (
            "Mobile Portrait Sheets (.xlsx)",
            f"• Bố cục 1 cột dọc bo tròn, font chữ to rõ (12–22pt) tối ưu cho điện thoại & iPad.\n"
            f"• Chỉ gồm 4 sheet gọn nhẹ, dễ tích 6–10 từ/ngày và dò bài Flashcard bằng 1 tay trên Google Sheets Mobile."
        ),
    }
    ed_title, ed_desc = edition_notes[edition]

    if is_mobile:
        col_w = [2, 15, 15, 15, 15, 2]
        for idx, w in enumerate(col_w):
            ws.set_column(idx, idx, w)
        paint_canvas(ws, 66, 6, fmt["canvas"])
        for r in range(5):
            ws.set_row(r, 24)
        ws.merge_range("B1:E5", "", fmt["banner_frame"])
        b_buf = cropped_banner_bytes(theme["banner_path"], 640, 210)
        ws.insert_image("B1", "banner.png", {"image_data": b_buf, "x_offset": 2, "y_offset": 2, "x_scale": 0.67, "y_scale": 0.72})

        ws.set_row(5, 20)
        ws.merge_range("B6:E6", f"VOCABULARY / DYU • {theme['num']:02d}", fmt["plaque_kicker"])
        ws.set_row(6, 30)
        ws.merge_range("B7:E7", theme["en_name"], fmt["plaque_title"])
        ws.set_row(7, 22)
        ws.merge_range("B8:E8", theme["scene_vn"], fmt["plaque_sub"])

        cards = [
            ("🎯 1. Chỉnh mục tiêu 6–10 từ/ngày",
             f"Mở tab {sh_dash} -> chọn ô 'Mục tiêu (6–10)' (mặc định 8 từ). Tích ☑ từng từ khi thuộc!"),
            (f"🎉 2. Nuôi {pet} lớn & Ăn mừng 100%",
             f"{pet.capitalize()} lớn qua 6 mốc: 0% Ngủ say -> 20% Tỉnh giấc -> 40% Đọc thẻ -> 70% Cổ vũ -> 90% Phụ kiện -> 100% Ăn mừng!"),
            ("🃏 3. Flashcard Che Nghĩa / Che Từ & SRS",
             "Mở tab 📚 Kho Từ Vựng (nguồn dữ liệu trung tâm duy nhất) -> bật Che Nghĩa / Che Từ để dò bài. Lịch ôn SRS (+1/+3/+7/+14 ngày) chạy tự động!"),
            (f"✨ 4. Phiên bản {ed_title}", ed_desc),
        ]
        cur_r = 9
        for title, body in cards:
            ws.set_row(cur_r, 28)
            ws.merge_range(cur_r, 1, cur_r, 4, title, fmt["card_title"])
            ws.set_row(cur_r + 1, 90)
            ws.merge_range(cur_r + 1, 1, cur_r + 1, 4, body, fmt["card_body"])
            ws.set_row(cur_r + 2, 10)
            cur_r += 3

        ws.set_row(cur_r, 30)
        ws.merge_range(cur_r, 1, cur_r, 4, "⚡ Ủng hộ Dyu 1 lon Monster nhé!", fmt["qr_title"])
        for rr in range(cur_r + 1, cur_r + 16):
            ws.set_row(rr, 22)
        ws.merge_range(cur_r + 1, 1, cur_r + 15, 4, "", fmt["card_body_center"])
        ws.insert_image(cur_r + 1, 1, str(QR_PATH), {"x_offset": 96, "y_offset": 8, "x_scale": 0.37, "y_scale": 0.37})
        ws.set_row(cur_r + 16, 46)
        ws.merge_range(cur_r + 16, 1, cur_r + 16, 4, "THAN TRONG DUY  •  1903 6969 0770 14\nTechcombank  •  Dự án mở miễn phí 100%", fmt["qr_info"])
        return

    # DESKTOP GUIDE SHEET (Cols A..O — Sakura Shiba Inu inspired clean Left Plaque + Right Full Scenery!)
    col_w = [3, 15, 15, 15, 15, 2.5, 15, 15, 15, 15, 2.5, 14, 14, 14, 3]
    for idx, w in enumerate(col_w):
        ws.set_column(idx, idx, w)
    paint_canvas(ws, 46, 15, fmt["canvas"])

    # Rows 1..6: Left crisp white Title Plaque (B1:E6) + Right crisp full-bleed Anime Scenery Banner (G1:N6)!
    for r in range(6):
        ws.set_row(r, 24)
    ws.merge_range("B1:E2", f"VOCABULARY / DYU  •  {theme['num']:02d}", fmt["plaque_kicker"])
    ws.merge_range("B3:E4", theme["en_name"], fmt["plaque_title"])
    ws.merge_range("B5:E6", theme["scene_vn"], fmt["plaque_sub"])
    ws.merge_range("G1:N6", "", fmt["banner_frame"])
    # For non-COM editions (Google Sheets), insert cropped banner directly; COM editions refine exact pixel fit!
    if edition not in ("pro_macro", "excel_universal_offline"):
        b_buf = cropped_banner_bytes(theme["banner_path"], 960, 210)
        ws.insert_image("G1", "guide_banner.png", {"image_data": b_buf, "x_offset": 2, "y_offset": 2, "x_scale": 0.87, "y_scale": 0.88})

    ws.set_row(6, 10)
    ws.set_row(7, 32)
    ws.merge_range("B8:N8", f"✨ HƯỚNG DẪN SỬ DỤNG NHANH  —  {theme['vn_name'].upper()}  ({ed_title}) ✨", fmt["sec_banner"])
    ws.set_row(8, 10)

    # 4 Guide Cards (B10:J30) + VietQR Card (L10:N30)
    ws.set_row(9, 28)
    ws.merge_range("B10:E10", "🎯 BƯỚC 1: Chỉnh Mục Tiêu 6–10 Từ/Ngày", fmt["card_title"])
    ws.merge_range("G10:J10", f"🎉 BƯỚC 2: Tích Từ & Hiệu Ứng {pet.capitalize()} Ăn Mừng", fmt["card_title"])
    ws.merge_range("L10:N10", "⚡ Ủng hộ Dyu lon Monster", fmt["qr_title"])

    for r in range(10, 19):
        ws.set_row(r, 21)
    ws.merge_range(
        "B11:E19",
        f"1. Chuyển sang tab {sh_dash}.\n"
        f"2. Chọn ô 'Mục tiêu (6–10)' tại J8 (mặc định 8 từ/ngày — có thể đổi từ 6 đến 10 từ).\n"
        f"3. Tích ☑ trực tiếp trên bảng 10 từ hôm nay — mỗi ô tích đều phối màu pastel đồng tông dịu mắt.\n"
        f"4. Bấm thanh nút bo tròn [Hôm qua] • [Hôm nay] • [Ngày mai] để xem & đồng bộ ngày học!",
        fmt["card_body"],
    )
    ws.merge_range(
        "G11:J19",
        f"1. Tích ☑ (hoặc double-click ô checkbox trên bản Pro Macro) mỗi khi thuộc thêm 1 từ.\n"
        f"2. Thanh tiến độ, biểu đồ Donut và hình ảnh {pet} tự tiến hóa qua 6 mốc (0% -> 20% -> 40% -> 70% -> 90% -> 100%).\n"
        f"3. Chạm 100% mục tiêu ngày với [FX: BẬT], {pet} nhảy ăn mừng cùng mưa hạt pastel lung linh!",
        fmt["card_body"],
    )

    ws.set_row(19, 10)
    ws.set_row(20, 28)
    ws.merge_range("B21:E21", "🃏 BƯỚC 3: Flashcard Che Nghĩa/Che Từ & SRS", fmt["card_title"])
    ws.merge_range("G21:J21", "✨ BƯỚC 4: 4 Sheet Gọn Sạch — Không _Database", fmt["card_title"])

    for r in range(21, 30):
        ws.set_row(r, 21)
    ws.merge_range(
        "B22:E30",
        f"1. Mở tab 📚 Kho Từ Vựng (nguồn dữ liệu trung tâm duy nhất, có sẵn 40 từ IELTS / HSK / JLPT / Giao tiếp).\n"
        f"2. Bấm nút bo tròn [Che Nghĩa] hoặc [Che Từ] (ĐANG BẬT) để ẩn đáp án tự dò bài cực nhanh.\n"
        f"3. Cột 'Ngày ôn tiếp theo' tự tính lịch Spaced Repetition (+1, +3, +7, +14 ngày) và tự đẩy lên {sh_dash}!",
        fmt["card_body"],
    )
    ws.merge_range("G22:J30", ed_desc, fmt["card_body"])

    # VietQR Monster Card (L11:N30)
    ws.merge_range("L11:N27", "", fmt["card_body_center"])
    ws.insert_image("L11", str(QR_PATH), {"x_offset": 24, "y_offset": 8, "x_scale": 0.37, "y_scale": 0.37})
    ws.merge_range("L28:N30", "THAN TRONG DUY\n1903 6969 0770 14 • Techcombank\nCảm ơn bạn đã tiếp năng lượng!", fmt["qr_info"])

    # Bottom 6-Stage Evolution Showcase Strip (Rows 32..44) — uses Astra's locked growth_strip.png!
    ws.set_row(30, 10)
    ws.set_row(31, 28)
    ws.merge_range("B32:N32", f"🐾 6 KHOẢNH KHẮC TIẾN HÓA CỦA {theme['vn_name'].upper()} (0% → 100% ĂN MỪNG: {theme['celebrate_vn'].upper()})", fmt["card_title_center"])

    if theme["strip_has_labels"]:
        for r in range(32, 43):
            ws.set_row(r, 22)
        ws.merge_range("B33:N43", "", fmt["card_body_center"])
        s_buf = png_bytes_96dpi(theme["sprite_dir"] / "growth_strip.png", 1180, 260)
        ws.insert_image("B33", "growth_strip.png", {"image_data": s_buf, "x_offset": 30, "y_offset": 12, "x_scale": 1.0, "y_scale": 1.0})
    else:
        # For Dogs (06-10), Astra's growth_strip.png is 1410x235 art-only -> normalize to exact 96 DPI fit!
        for r in range(32, 41):
            ws.set_row(r, 22)
        ws.merge_range("B33:N41", "", fmt["card_body_center"])
        s_buf = png_bytes_96dpi(theme["sprite_dir"] / "growth_strip.png", 1180, 215)
        ws.insert_image("B33", "dog_strip.png", {"image_data": s_buf, "x_offset": 32, "y_offset": 14, "x_scale": 1.0, "y_scale": 1.0})
        ws.set_row(41, 34)
        ws.set_row(42, 10)
        caps = [
            ("B42:C42", "0% (0 từ)\nNgủ say"),
            ("D42:E42", "20% (1–2 từ)\nTỉnh giấc"),
            ("F42:G42", "40% (3–4 từ)\nĐọc thẻ"),
            ("H42:I42", "70% (5–7 từ)\nCổ vũ"),
            ("J42:K42", "90% (8–9 từ)\nPhụ kiện"),
            ("L42:N42", "100% Đủ KPI\nĂn mừng!"),
        ]
        for rng, txt in caps:
            ws.merge_range(rng, txt, fmt["strip_cap"])


# =============================================================================
# SHEET 3: 📚 Kho Từ Vựng (SINGLE SOURCE OF TRUTH — 40 Sample Words!)
# =============================================================================
def build_vocab_sheet(wb, ws, theme, fmt, vocab_rows, edition, sh_dash, is_mobile=False):
    ws.set_tab_color(theme["secondary"])
    ws.freeze_panes(7, 2)
    ws.set_zoom(95 if not is_mobile else 100)

    col_w = [2.5, 6, 22, 22, 12, 34, 46, 15, 14, 14, 8, 15, 19, 9]
    for idx, w in enumerate(col_w):
        ws.set_column(idx, idx, w)
    ws.set_column(13, 13, 8, None, {"hidden": True})  # Hidden SRS_Rank helper

    ws.set_row(0, 10)
    ws.set_row(1, 34)
    ws.merge_range("B2:M2", f"📚 KHO TỪ VỰNG TRUNG TÂM & FLASHCARD SRS  —  {theme['vn_name']}", fmt["sec_banner"])
    ws.set_row(2, 24)
    ws.merge_range("B3:M3", "Nguồn dữ liệu trung tâm duy nhất • Tự tính lịch ôn Spaced Repetition (+1 / +3 / +7 / +14 ngày) • Bật Che Nghĩa / Che Từ để dò bài!", fmt["tip_bar"])
    ws.set_row(3, 8)

    ws.set_row(4, 34)
    if edition == "pro_macro":
        ws.merge_range("B5:D5", "", fmt["pill_tray"])
        ws.merge_range("E5:G5", "", fmt["pill_tray"])
        ws.merge_range(
            "H5:M5",
            f'=IF(AND(\'{SH_STATS}\'!$AB$18=FALSE,\'{SH_STATS}\'!$AB$19=FALSE),"👀 Đang hiển thị đầy đủ — Bấm nút bo tròn bên trái để bật chế độ Flashcard!",IF(\'{SH_STATS}\'!$AB$18,"🙈 ĐANG CHE NGHĨA — Hãy tự nhớ nghĩa Tiếng Việt!","🙈 ĐANG CHE TỪ — Hãy nhìn nghĩa đoán lại từ vựng!"))',
            fmt["tip_bar"],
        )
    else:
        ws.merge_range("B5:C5", "🙈 Che Nghĩa:", fmt["ctrl_label"])
        ws.write_string("D5", "TẮT", fmt["ctrl_input"])
        ws.data_validation("D5", {"validate": "list", "source": ["TẮT", "ĐANG BẬT"]})
        ws.conditional_format("D5", {"type": "cell", "criteria": "==", "value": '"ĐANG BẬT"', "format": fmt["cf_pill_on"]})

        ws.merge_range("E5:F5", "🙈 Che Từ:", fmt["ctrl_label"])
        ws.write_string("G5", "TẮT", fmt["ctrl_input"])
        ws.data_validation("G5", {"validate": "list", "source": ["TẮT", "ĐANG BẬT"]})
        ws.conditional_format("G5", {"type": "cell", "criteria": "==", "value": '"ĐANG BẬT"', "format": fmt["cf_pill_on"]})

        ws.merge_range(
            "H5:M5",
            '=IF(AND(D5="TẮT",G5="TẮT"),"👀 Đang hiển thị đầy đủ — Chọn ĐANG BẬT ở D5 hoặc G5 để tự dò bài!",IF(D5="ĐANG BẬT","🙈 ĐANG CHE NGHĨA — Hãy tự nhớ nghĩa Tiếng Việt!","🙈 ĐANG CHE TỪ — Hãy nhìn nghĩa đoán từ vựng!"))',
            fmt["tip_bar"],
        )

    ws.set_row(5, 8)
    ws.set_row(6, 36)
    headers = [
        "STT", "Từ vựng", "Phiên âm\n(IPA/Pinyin/Romaji)", "Từ loại",
        "Nghĩa Tiếng Việt", "Ví dụ thực tế", "Chủ đề", "Ngày học",
        "Mức độ nhớ", "Lần ôn", "Ngày ôn\ntiếp theo", "Trạng thái ôn", "SRS_Rank",
    ]
    for idx, h in enumerate(headers):
        ws.write(6, 1 + idx, h, fmt["tbl_hdr"])

    max_data_row = 250
    for idx in range(max_data_row - 7):
        r = 7 + idx
        ex_r = r + 1
        alt = (idx % 2 == 1)
        f_txt = fmt["tbl_cell_alt"] if alt else fmt["tbl_cell"]
        f_ctr = fmt["tbl_center_alt"] if alt else fmt["tbl_center"]
        f_dt = fmt["tbl_date_alt"] if alt else fmt["tbl_date"]
        f_w = fmt["tbl_word_alt"] if alt else fmt["tbl_word"]

        if idx < 50:
            ws.set_row(r, 38 if is_mobile else 34)
        ws.write_formula(r, 1, f'=IF(C{ex_r}="","",ROW()-7)', f_ctr)

        if idx < len(vocab_rows):
            item = vocab_rows[idx]
            ws.write_string(r, 2, item["word"], f_w)
            ws.write_string(r, 3, item["phonetic"], f_ctr)
            ws.write_string(r, 4, item["pos"], f_ctr)
            ws.write_string(r, 5, item["meaning"], f_txt)
            ws.write_string(r, 6, item["example"], f_txt)
            ws.write_string(r, 7, item["topic"], f_ctr)
            ws.write_datetime(r, 8, item["learn_date"], f_dt)
            ws.write_string(r, 9, item["status"], f_ctr)
            ws.write_number(r, 10, item["reviews"], f_ctr)
        else:
            for c in [2, 3, 4, 5, 6, 7, 8, 9, 10]:
                ws.write_blank(r, c, None, f_dt if c == 8 else (f_ctr if c in (3, 4, 7, 9, 10) else f_txt))

        srs_f = f'=IF(I{ex_r}="","",IF(J{ex_r}="Thuộc lòng",I{ex_r}+14,IF(J{ex_r}="Mới học",I{ex_r}+1,IF(K{ex_r}>=2,I{ex_r}+7,I{ex_r}+3))))'
        ws.write_formula(r, 11, srs_f, f_dt)
        st_f = f'=IF(C{ex_r}="","",IF(J{ex_r}="Thuộc lòng","✅ Đã thuộc",IF(L{ex_r}<=\'{sh_dash}\'!$G$8,"🔔 Cần ôn hôm nay","⏳ Sắp tới")))'
        ws.write_formula(r, 12, st_f, f_ctr)
        rk_f = f'=IF(AND(C{ex_r}<>"",L{ex_r}<=\'{sh_dash}\'!$G$8,J{ex_r}<>"Thuộc lòng"),COUNTIFS($L$8:L{ex_r},"<="&\'{sh_dash}\'!$G$8,$C$8:C{ex_r},"<>",$J$8:J{ex_r},"<>Thuộc lòng"),"")'
        ws.write_formula(r, 13, rk_f, f_ctr)

    ws.data_validation("E8:E250", {"validate": "list", "source": ["Danh từ", "Động từ", "Tính từ", "Trạng từ", "Cụm từ"]})
    ws.data_validation("J8:J250", {"validate": "list", "source": ["Mới học", "Đang ôn", "Thuộc lòng"]})

    if edition == "pro_macro":
        ws.conditional_format("F8:G250", {"type": "formula", "criteria": f"='{SH_STATS}'!$AB$18=TRUE", "format": fmt["cf_hide_white"]})
        ws.conditional_format("C8:D250", {"type": "formula", "criteria": f"='{SH_STATS}'!$AB$19=TRUE", "format": fmt["cf_hide_white"]})
    else:
        ws.conditional_format("F8:G250", {"type": "formula", "criteria": '=$D$5="ĐANG BẬT"', "format": fmt["cf_hide_white"]})
        ws.conditional_format("C8:D250", {"type": "formula", "criteria": '=$G$5="ĐANG BẬT"', "format": fmt["cf_hide_white"]})

    ws.conditional_format("J8:J250", {"type": "cell", "criteria": "==", "value": '"Mới học"', "format": fmt["cf_new"]})
    ws.conditional_format("J8:J250", {"type": "cell", "criteria": "==", "value": '"Đang ôn"', "format": fmt["cf_review"]})
    ws.conditional_format("J8:J250", {"type": "cell", "criteria": "==", "value": '"Thuộc lòng"', "format": fmt["cf_master"]})
    ws.conditional_format("M8:M250", {"type": "text", "criteria": "containing", "value": "Cần ôn", "format": fmt["cf_due"]})
    ws.conditional_format("M8:M250", {"type": "text", "criteria": "containing", "value": "Đã thuộc", "format": fmt["cf_master"]})


# =============================================================================
# SHEET 4: 📊 Thống Kê Tuần & Tháng + Hidden Chart Feed & VBA Config (Cols N..AB)
# ZERO _Database, ZERO _Calc! Every metric calculates LIVE from 📚 Kho Từ Vựng!
# =============================================================================
def build_stats_sheet(wb, ws, theme, fmt, sh_dash, is_mobile=False):
    ws.set_tab_color(theme["tertiary"])
    ws.hide_gridlines(2)
    ws.set_zoom(92 if not is_mobile else 100)

    # Notice Col G (index 6) widened to 21 (+7 chars!) so '✅ Đã mở khóa' NEVER wraps onto 2 lines!
    col_w = [3, 14, 15, 14, 13, 13, 21, 15, 13, 15, 24, 3]
    for idx, w in enumerate(col_w):
        ws.set_column(idx, idx, w)
    # Hidden helper zone Cols N..AB (indices 13..27) cleanly outside user view!
    ws.set_column(13, 27, 13, None, {"hidden": True})

    paint_canvas(ws, 33, len(col_w), fmt["canvas"])

    ws.set_row(0, 10)
    ws.set_row(1, 36)
    ws.merge_range("B2:K2", f"📊 THỐNG KÊ TUẦN & THÁNG  —  {theme['vn_name']}", fmt["sec_banner"])
    ws.set_row(2, 10)

    # ------------------------------------------------------------------
    # HIDDEN CHART & METRIC HELPER ENGINE (Cols N=13 .. AB=27)
    # 100% universal Excel & Google Sheets formulas reading ONLY 📚 Kho Từ Vựng!
    # ------------------------------------------------------------------
    # Cols N..S (13..18), rows 2..31: 30-day rolling series ending at Dashboard!$G$8
    #   N(13): Date
    #   O(14): Date Label (dd/mm)
    #   P(15): Words Learned that day (COUNTIFS on Kho Tu Vung)
    #   Q(16): Reviews logged that day (SUMIFS on Lần ôn)
    #   R(17): Cumulative 30-day words
    #   S(18): Consecutive Streak counter (resets to 0 if P=0, increments if P>0!)
    #   T(19): Daily KPI Target line (for Combo chart)
    for i in range(30):
        r = 1 + i  # Excel rows 2..31
        ex_r = r + 1
        days_back = 29 - i
        dt_f = f"='{sh_dash}'!$G$8-{days_back}"
        ws.write_formula(r, 13, dt_f, fmt["calc_date"])
        ws.write_formula(r, 14, f'=TEXT(N{ex_r},"dd/mm")', fmt["calc_cell"])
        ws.write_formula(r, 15, f"=COUNTIFS('{SH_VOCAB}'!$I$8:$I$250,N{ex_r},'{SH_VOCAB}'!$C$8:$C$250,\"<>\")", fmt["calc_cell"])
        ws.write_formula(r, 16, f"=SUMIFS('{SH_VOCAB}'!$K$8:$K$250,'{SH_VOCAB}'!$I$8:$I$250,N{ex_r})", fmt["calc_cell"])
        if i == 0:
            ws.write_formula(r, 17, f"=P{ex_r}", fmt["calc_cell"])
            ws.write_formula(r, 18, f"=IF(P{ex_r}>0,1,0)", fmt["calc_cell"])
        else:
            ws.write_formula(r, 17, f"=R{ex_r-1}+P{ex_r}", fmt["calc_cell"])
            ws.write_formula(r, 18, f"=IF(P{ex_r}>0,S{ex_r-1}+1,0)", fmt["calc_cell"])
        ws.write_formula(r, 19, f"=ROUND('{sh_dash}'!$J$8/4,0)", fmt["calc_cell"])

    # Cols U..V (20..21): Topics (rows 2..7), 5 Word Types (rows 10..14), Mastery Levels (rows 17..19)
    for idx, tp in enumerate(["IELTS Academic", "Giao tiếp", "JLPT", "HSK", "Công việc", "Đời sống"], start=1):
        ws.write_string(idx, 20, tp, fmt["calc_cell"])
        ws.write_formula(idx, 21, f"=COUNTIF('{SH_VOCAB}'!$H$8:$H$250,U{idx+1})", fmt["calc_cell"])

    for idx, pos in enumerate(["Danh từ", "Động từ", "Tính từ", "Trạng từ", "Cụm từ"], start=9):
        ws.write_string(idx, 20, pos, fmt["calc_cell"])
        ws.write_formula(idx, 21, f"=COUNTIF('{SH_VOCAB}'!$E$8:$E$250,U{idx+1})", fmt["calc_cell"])

    for idx, ml in enumerate(["Mới học", "Đang ôn", "Thuộc lòng"], start=16):
        ws.write_string(idx, 20, ml, fmt["calc_cell"])
        ws.write_formula(idx, 21, f"=COUNTIF('{SH_VOCAB}'!$J$8:$J$250,U{idx+1})", fmt["calc_cell"])

    # Cols W..Y (22..24): Donut/Gauge Slices + Week-vs-Week + Weekly Retention
    # Rows 2..3 (indices 1..2): Daily & Monthly Completion Donuts
    ws.write_string(1, 22, "Hoàn thành", fmt["calc_cell"])
    ws.write_formula(1, 23, f"=MIN(1,'{sh_dash}'!$C$21)", fmt["calc_pct"])
    ws.write_formula(1, 24, f"=MIN(1,'{sh_dash}'!$R$11)", fmt["calc_pct"])
    ws.write_string(2, 22, "Còn lại", fmt["calc_cell"])
    ws.write_formula(2, 23, "=MAX(0,1-X2)", fmt["calc_pct"])
    ws.write_formula(2, 24, "=MAX(0,1-Y2)", fmt["calc_pct"])

    # Rows 6..8 (indices 5..7): Half-Radial Gauge (Monthly)
    ws.write_string(5, 22, "Đạt được", fmt["calc_cell"])
    ws.write_formula(5, 23, "=Y2", fmt["calc_pct"])
    ws.write_string(6, 22, "Chưa đạt", fmt["calc_cell"])
    ws.write_formula(6, 23, "=Y3", fmt["calc_pct"])
    ws.write_string(7, 22, "Nền", fmt["calc_cell"])
    ws.write_number(7, 23, 1.0, fmt["calc_pct"])

    # Rows 11..17 (indices 10..16): This Week vs Last Week (7 days: P25:P31 vs P18:P24)
    for d, dn in enumerate(["T2", "T3", "T4", "T5", "T6", "T7", "CN"]):
        r = 10 + d
        ws.write_string(r, 22, dn, fmt["calc_cell"])
        ws.write_formula(r, 23, f"=P{25+d}", fmt["calc_cell"])
        ws.write_formula(r, 24, f"=P{18+d}", fmt["calc_cell"])

    # Rows 20..24 (indices 19..23): 5-Week Retention Speed (%)
    for w_idx in range(5):
        r = 19 + w_idx
        ws.write_string(r, 22, f"Tuần {w_idx+1}", fmt["calc_cell"])
        ws.write_formula(r, 23, f"=H{10+w_idx}", fmt["calc_pct"])

    # Cols AA..AB (26..27): Pure-ASCII VBA Unicode Config Table (ZERO _Calc tab needed!)
    vba_cfg = [
        (1, "FX_ENABLED", True),
        (2, "THEME_ACCENT", theme["accent"]),
        (3, "THEME_ACCENT_DARK", theme["accent_dark"]),
        (4, "THEME_SOFT", theme["bg_soft"]),
        (5, "THEME_TEXT_DARK", theme["text_dark"]),
        (6, "BTN_FX_ON", "✨ FX: BẬT"),
        (7, "BTN_FX_OFF", "🔕 FX: TẮT"),
        (10, "MSG_CELEBRATE", f"🎉 CHÚC MỪNG! Đạt 100% mục tiêu hôm nay — {theme['vn_name']} đang ăn mừng!"),
        (11, "MSG_DAY_SWITCH", "📅 Đã đồng bộ Kho Từ Vựng & chuyển sang ngày:"),
        (12, "MSG_FX_ON", "✨ Đã BẬT hiệu ứng hoạt ảnh ăn mừng!"),
        (13, "MSG_FX_OFF", "🔕 Đã TẮT hiệu ứng hoạt ảnh ăn mừng"),
        (15, "MSG_UNDO_OK", "↩ Đã hoàn tác thao tác gần nhất!"),
        (16, "MSG_UNDO_EMPTY", "Chưa có thao tác gần đây để hoàn tác!"),
        (18, "HIDE_MEANING_FLAG", False),
        (19, "HIDE_WORD_FLAG", False),
        (20, "BTN_HIDE_M_OFF", "🙈 Che Nghĩa: TẮT"),
        (21, "BTN_HIDE_M_ON", "🙈 Che Nghĩa: ĐANG BẬT"),
        (22, "BTN_HIDE_W_OFF", "🙈 Che Từ: TẮT"),
        (23, "BTN_HIDE_W_ON", "🙈 Che Từ: ĐANG BẬT"),
        (24, "LBL_MASTERED", "Thuộc lòng"),
        (25, "LBL_NEW", "Mới học"),
        (26, "THEME_LIGHT", theme["accent_light"]),
    ]
    for row_1, key, val in vba_cfg:
        ws.write_string(row_1 - 1, 26, key, fmt["calc_cell"])
        if isinstance(val, bool):
            ws.write_boolean(row_1 - 1, 27, val, fmt["calc_cell"])
        else:
            ws.write_string(row_1 - 1, 27, str(val), fmt["calc_cell"])

    # ------------------------------------------------------------------
    # VISIBLE MONTHLY SUMMARY & 5-WEEK TABLE (Cols B..K)
    # ------------------------------------------------------------------
    ws.set_row(3, 24)
    ws.set_row(4, 36)
    ws.set_row(5, 20)
    kpis = [
        ("B", "C", "TỔNG TỪ HỌC (30 NGÀY)", "=SUM(P2:P31)", fmt["kpi_val"], "từ đã lưu trong tháng"),
        ("D", "E", "TỔNG LƯỢT ÔN SRS", "=SUM(Q2:Q31)", fmt["kpi_val"], "lượt ôn tích lũy"),
        ("F", "G", "HOÀN THÀNH THÁNG", "=IFERROR(SUM(E10:E14)/SUM(G10:G14),0)", fmt["kpi_pct"], "so với mục tiêu tháng"),
        ("H", "I", "CHUỖI STREAK CAO NHẤT", "=MAX(S2:S31)", fmt["kpi_val"], "ngày học liên tiếp"),
        ("J", "K", "TỪ ĐÃ THUỘC LÒNG", f'=COUNTIF(\'{SH_VOCAB}\'!$J$8:$J$250,"Thuộc lòng")', fmt["kpi_val"], "từ đạt mốc Thuộc lòng"),
    ]
    for c1, c2, lbl, form, vfmt, sub in kpis:
        ws.merge_range(f"{c1}4:{c2}4", lbl, fmt["kpi_label"])
        ws.merge_range(f"{c1}5:{c2}5", form, vfmt)
        ws.merge_range(f"{c1}6:{c2}6", sub, fmt["kpi_sub"])

    ws.set_row(6, 12)
    ws.set_row(7, 28)
    ws.merge_range("B8:K8", "📅 CHI TIẾT 5 TUẦN TRONG THÁNG & XẾP HẠNG CHĂM CHỈ (RANK S / A / B / C)", fmt["card_title"])

    ws.set_row(8, 36)
    w_hdrs = [
        "Tuần", "Từ ngày", "Đến ngày", "Từ mới", "Lượt ôn",
        "Mục tiêu", "% Hoàn thành", "Ngày học", "Xếp hạng", "Nhận xét",
    ]
    for idx, h in enumerate(w_hdrs):
        ws.write(8, 1 + idx, h, fmt["tbl_hdr"])

    week_slices = [
        ("Tuần 1", 2, 7),
        ("Tuần 2", 8, 13),
        ("Tuần 3", 14, 19),
        ("Tuần 4", 20, 25),
        ("Tuần 5", 26, 31),
    ]
    for i, (wname, r1, r2) in enumerate(week_slices):
        r = 9 + i
        ex_r = r + 1
        ws.set_row(r, 28)
        ws.write_string(r, 1, wname, fmt["tbl_word"])
        ws.write_formula(r, 2, f"=N{r1}", fmt["tbl_date"])
        ws.write_formula(r, 3, f"=N{r2}", fmt["tbl_date"])
        ws.write_formula(r, 4, f"=SUM(P{r1}:P{r2})", fmt["tbl_center"])
        ws.write_formula(r, 5, f"=SUM(Q{r1}:Q{r2})", fmt["tbl_center"])
        ws.write_formula(r, 6, f"='{sh_dash}'!$J$8", fmt["tbl_center"])
        ws.write_formula(r, 7, f"=IF(G{ex_r}>0,E{ex_r}/G{ex_r},0)", fmt["tbl_pct"])
        ws.write_formula(r, 8, f'=COUNTIF(P{r1}:P{r2},">0")', fmt["tbl_center"])
        ws.write_formula(r, 9, f'=IF(H{ex_r}>=0.95,"⭐ Rank S",IF(H{ex_r}>=0.8,"🏅 Rank A",IF(H{ex_r}>=0.6,"✨ Rank B","🌱 Rank C")))', fmt["tbl_center"])
        ws.write_formula(r, 10, f'=IF(H{ex_r}>=0.95,"Xuất sắc tuyệt đối!",IF(H{ex_r}>=0.8,"Phong độ rất ổn định!",IF(H{ex_r}>=0.6,"Khá tốt, tăng tốc nhé!","Khởi động nhẹ nhàng")))', fmt["tbl_cell"])

    ws.conditional_format("J10:J14", {"type": "text", "criteria": "containing", "value": "Rank S", "format": fmt["cf_rank_s"]})
    ws.conditional_format("J10:J14", {"type": "text", "criteria": "containing", "value": "Rank A", "format": fmt["cf_rank_a"]})
    ws.conditional_format("J10:J14", {"type": "text", "criteria": "containing", "value": "Rank B", "format": fmt["cf_rank_b"]})
    ws.conditional_format("J10:J14", {"type": "text", "criteria": "containing", "value": "Rank C", "format": fmt["cf_rank_c"]})

    # Unlockable Badges (Cols B..G — Col G is width 21 so '✅ Đã mở khóa' sits on 1 SINGLE LINE!)
    ws.set_row(15, 14)
    ws.set_row(16, 28)
    ws.merge_range("B17:G17", "🏆 HUY HIỆU MỞ KHÓA (TỰ ĐỘNG)", fmt["card_title"])
    ws.merge_range("I17:K17", "📈 TIẾN ĐỘ 5 TUẦN TRONG THÁNG", fmt["card_title"])

    ws.set_row(17, 32)
    ws.merge_range("B18:C18", "Huy hiệu", fmt["tbl_hdr"])
    ws.merge_range("D18:E18", "Điều kiện mở khóa", fmt["tbl_hdr"])
    ws.write("F18", "Tiến độ", fmt["tbl_hdr"])
    ws.write("G18", "Trạng thái", fmt["tbl_hdr"])

    badges = [
        ("🌱 Mầm Non Chăm Chỉ", "Tích lũy >= 25 từ mới trong tháng", "=SUM(P2:P31)", 25),
        ("💧 Chuỗi 7 Ngày Bền Bỉ", "Đạt Streak >= 7 ngày liên tiếp", "=MAX(S2:S31)", 7),
        ("📚 Thủ Khoa Từ Vựng", "Lưu trữ >= 35 từ trong Kho Từ Vựng", f"=COUNTA('{SH_VOCAB}'!C8:C250)", 35),
        ("🎯 Kỷ Luật Thép", "Đạt >= 20 từ ở mốc Thuộc lòng", f'=COUNTIF(\'{SH_VOCAB}\'!J8:J250,"Thuộc lòng")', 20),
        ("🧠 Bậc Thầy Trí Nhớ", "Hoàn thành >= 80 lượt ôn SRS", "=SUM(Q2:Q31)", 80),
        ("👑 Nhà Vô Địch Tuần S", "Đạt ít nhất 1 tuần xếp hạng Rank S", '=COUNTIF(J10:J14,"*Rank S*")', 1),
    ]
    for idx, (bname, bdesc, val_f, req) in enumerate(badges):
        r = 18 + idx
        ex_r = r + 1
        ws.set_row(r, 30)
        ws.merge_range(r, 1, r, 2, bname, fmt["tbl_word"])
        ws.merge_range(r, 3, r, 4, bdesc, fmt["tbl_cell"])
        ws.write_formula(r, 5, val_f, fmt["tbl_center"])
        ws.write_formula(r, 6, f'=IF(F{ex_r}>={req},"☑ Đã mở khóa","🔒 Chưa mở")', fmt["tbl_center"])

    ws.conditional_format("G19:G24", {"type": "text", "criteria": "containing", "value": "Đã mở", "format": fmt["cf_unlocked"]})
    ws.conditional_format("G19:G24", {"type": "text", "criteria": "containing", "value": "Chưa mở", "format": fmt["cf_locked"]})

    ws.set_row(25, 10)
    ws.set_row(26, 28)
    ws.merge_range("B27:G27", "🎖️ THANG XẾP HẠNG CHĂM CHỈ", fmt["card_title"])
    ws.set_row(27, 46)
    ws.merge_range(
        "B28:G28",
        "⭐ Rank S: ≥ 95% (Xuất sắc)   •   🏅 Rank A: 80% – 94% (Ổn định)\n"
        "✨ Rank B: 60% – 79% (Khá tốt)   •   🌱 Rank C: < 60% (Khởi động)",
        fmt["rank_legend"],
    )

    ch = wb.add_chart({"type": "column"})
    ch.show_hidden_data()
    ch.add_series({
        "name": "Từ mới",
        "categories": [SH_STATS, 9, 1, 13, 1],
        "values": [SH_STATS, 9, 4, 13, 4],
        "fill": {"color": theme["accent"]},
        "border": {"none": True},
    })
    ch.add_series({
        "name": "Lượt ôn SRS",
        "categories": [SH_STATS, 9, 1, 13, 1],
        "values": [SH_STATS, 9, 5, 13, 5],
        "fill": {"color": theme["secondary"]},
        "border": {"none": True},
    })
    ch.set_title({"name": "Từ mới & Lượt ôn 5 tuần", "name_font": {"name": FONT_TITLE, "size": 11, "bold": True, "color": theme["text_dark"]}})
    ch.set_chartarea({"fill": {"color": "#FFFFFF"}, "border": {"color": theme["border"], "width": 1.25}})
    ch.set_plotarea({"fill": {"color": theme["card_cream"]}, "border": {"none": True}})
    ch.set_legend({"position": "bottom", "font": {"name": FONT_BODY, "size": 9, "color": theme["text_dark"]}})
    ch.set_x_axis({"num_font": {"name": FONT_BODY, "size": 9, "color": theme["text_dark"]}})
    ch.set_y_axis({"num_font": {"name": FONT_BODY, "size": 9, "color": theme["text_dark"]}, "major_gridlines": {"visible": True, "line": {"color": "#EFEFEF"}}})
    ws.insert_chart("I18", ch, {"x_offset": 4, "y_offset": 4, "x_scale": 0.78, "y_scale": 1.06})


# =============================================================================
# UNIQUE 3-CHART BUILDERS READING HIDDEN COLS N..Y OF 📊 Thống Kê Tuần & Tháng
# =============================================================================
def style_chart_common(chart, theme, title_txt):
    chart.show_hidden_data()
    chart.set_title({
        "name": title_txt,
        "name_font": {"name": FONT_TITLE, "size": 11, "bold": True, "color": theme["text_dark"]},
    })
    chart.set_chartarea({"fill": {"color": "#FFFFFF"}, "border": {"color": theme["border"], "width": 1.5}})
    chart.set_plotarea({"fill": {"color": theme["card_cream"]}, "border": {"none": True}})
    chart.set_legend({"position": "bottom", "font": {"name": FONT_BODY, "size": 8.5, "color": theme["text_dark"]}})


def create_theme_charts(wb, theme):
    """3 signature charts per theme reading live from SH_STATS hidden Cols N..Y — ZERO 0% stray labels!"""
    prof = theme["chart_profile"]
    accent = theme["accent"]
    sec = theme["secondary"]
    ter = theme["tertiary"]
    soft = theme["accent_light"]
    dark = theme["text_dark"]

    if prof == "calico":
        c1 = wb.add_chart({"type": "doughnut"})
        c1.set_hole_size(64)
        c1.add_series({
            "name": "Mục tiêu ngày",
            "categories": [SH_STATS, 1, 22, 2, 22],
            "values": [SH_STATS, 1, 23, 2, 23],
            "points": [{"fill": {"color": accent}}, {"fill": {"color": soft}}],
            "data_labels": {
                "percentage": True,
                "custom": [
                    {"font": {"name": FONT_TITLE, "size": 12, "bold": True, "color": "#FFFFFF"}},
                    {"delete": True},
                ],
            },
        })
        style_chart_common(c1, theme, "🌸 Tỷ lệ hoàn thành ngày")

        c2 = wb.add_chart({"type": "area"})
        c2.add_series({
            "name": "Tổng từ tích lũy 30 ngày",
            "categories": [SH_STATS, 1, 14, 30, 14],
            "values": [SH_STATS, 1, 17, 30, 17],
            "fill": {"color": soft},
            "border": {"color": accent, "width": 2.2},
        })
        style_chart_common(c2, theme, "🍓 Tích lũy từ vựng 30 ngày")
        c2.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "interval_unit": 5})
        c2.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#F2E6EA"}}})

        c3 = wb.add_chart({"type": "bar"})
        c3.add_series({
            "name": "Số từ",
            "categories": [SH_STATS, 1, 20, 6, 20],
            "values": [SH_STATS, 1, 21, 6, 21],
            "fill": {"color": sec},
            "border": {"none": True},
            "data_labels": {"value": True, "font": {"name": FONT_BODY, "size": 8.5, "bold": True, "color": dark}},
        })
        style_chart_common(c3, theme, "🎀 Top chủ đề từ vựng")
        c3.set_legend({"none": True})
        c3.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#F2E6EA"}}})
        c3.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8.5, "color": dark}})
        return [c1, c2, c3]

    if prof == "ragdoll":
        c1 = wb.add_chart({"type": "doughnut"})
        c1.set_hole_size(62)
        c1.set_rotation(270)
        c1.add_series({
            "name": "Tiến độ Tháng",
            "categories": [SH_STATS, 5, 22, 7, 22],
            "values": [SH_STATS, 5, 23, 7, 23],
            "points": [
                {"fill": {"color": accent}},
                {"fill": {"color": soft}},
                {"fill": {"none": True}, "border": {"none": True}},
            ],
        })
        style_chart_common(c1, theme, "🍵 Radial Gauge Mục tiêu Tháng")
        c1.set_legend({"none": True})

        c2 = wb.add_chart({"type": "column", "subtype": "stacked"})
        c2.add_series({
            "name": "Từ mới",
            "categories": [SH_STATS, 17, 14, 30, 14],
            "values": [SH_STATS, 17, 15, 30, 15],
            "fill": {"color": accent},
            "border": {"none": True},
        })
        c2.add_series({
            "name": "Lượt ôn SRS",
            "categories": [SH_STATS, 17, 14, 30, 14],
            "values": [SH_STATS, 17, 16, 30, 16],
            "fill": {"color": sec},
            "border": {"none": True},
        })
        style_chart_common(c2, theme, "🌿 Từ mới vs Lượt ôn (14 ngày)")
        c2.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}})
        c2.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#E6EFE7"}}})

        c3 = wb.add_chart({"type": "column"})
        c3.add_series({
            "name": "7 ngày qua",
            "categories": [SH_STATS, 24, 14, 30, 14],
            "values": [SH_STATS, 24, 15, 30, 15],
            "fill": {"color": ter},
            "border": {"none": True},
            "gap": 110,
            "data_labels": {"value": True, "font": {"name": FONT_BODY, "size": 8.5, "bold": True, "color": dark}},
        })
        style_chart_common(c3, theme, "✨ Sparkline Bars — 7 ngày qua")
        c3.set_legend({"none": True})
        c3.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8.5, "color": dark}})
        c3.set_y_axis({"visible": False, "major_gridlines": {"visible": False}})
        return [c1, c2, c3]

    if prof == "fold":
        c1 = wb.add_chart({"type": "doughnut"})
        c1.set_hole_size(68)
        c1.add_series({
            "name": "Tiến độ ngày",
            "categories": [SH_STATS, 1, 22, 2, 22],
            "values": [SH_STATS, 1, 23, 2, 23],
            "points": [{"fill": {"color": accent}}, {"fill": {"color": soft}}],
            "data_labels": {
                "percentage": True,
                "custom": [
                    {"font": {"name": FONT_TITLE, "size": 12, "bold": True, "color": "#FFFFFF"}},
                    {"delete": True},
                ],
            },
        })
        style_chart_common(c1, theme, "🌙 Vòng tròn tiến độ ngày")

        c2 = wb.add_chart({"type": "radar", "subtype": "filled"})
        c2.add_series({
            "name": "5 loại từ",
            "categories": [SH_STATS, 9, 20, 13, 20],
            "values": [SH_STATS, 9, 21, 13, 21],
            "fill": {"color": soft, "transparency": 25},
            "border": {"color": accent, "width": 2.2},
        })
        style_chart_common(c2, theme, "✨ Radar Cân bằng 5 loại từ")
        c2.set_legend({"none": True})

        c3 = wb.add_chart({"type": "line"})
        c3.add_series({
            "name": "Hoàn thành tuần",
            "categories": [SH_STATS, 19, 22, 23, 22],
            "values": [SH_STATS, 19, 23, 23, 23],
            "line": {"color": accent, "width": 2.6},
            "marker": {"type": "circle", "size": 7, "fill": {"color": ter}, "border": {"color": accent}},
            "smooth": True,
            "data_labels": {"value": True, "position": "above", "num_format": "0%", "font": {"name": FONT_BODY, "size": 8.5, "bold": True, "color": dark}},
        })
        style_chart_common(c3, theme, "🌌 Tốc độ hoàn thành 5 tuần")
        c3.set_legend({"none": True})
        c3.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8.5, "color": dark}})
        c3.set_y_axis({"min": 0, "max": 1.8, "num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "num_format": "0%", "major_gridlines": {"visible": True, "line": {"color": "#ECE6F7"}}})
        return [c1, c2, c3]

    if prof == "munchkin":
        c1 = wb.add_chart({"type": "doughnut"})
        c1.set_hole_size(60)
        c1.add_series({
            "name": "Mục tiêu ngày",
            "categories": [SH_STATS, 1, 22, 2, 22],
            "values": [SH_STATS, 1, 23, 2, 23],
            "points": [{"fill": {"color": accent}}, {"fill": {"color": soft}}],
            "data_labels": {
                "percentage": True,
                "custom": [
                    {"font": {"name": FONT_TITLE, "size": 12, "bold": True, "color": "#FFFFFF"}},
                    {"delete": True},
                ],
            },
        })
        style_chart_common(c1, theme, "🍯 Hoàn thành mục tiêu ngày")

        c2 = wb.add_chart({"type": "column"})
        c2.add_series({
            "name": "Từ học/ngày",
            "categories": [SH_STATS, 17, 14, 30, 14],
            "values": [SH_STATS, 17, 15, 30, 15],
            "fill": {"color": sec},
            "border": {"none": True},
        })
        line_ch = wb.add_chart({"type": "line"})
        line_ch.add_series({
            "name": "Mốc chuẩn/ngày",
            "categories": [SH_STATS, 17, 14, 30, 14],
            "values": [SH_STATS, 17, 19, 30, 19],
            "line": {"color": accent, "width": 2.4, "dash_type": "dash"},
            "marker": {"type": "none"},
        })
        c2.combine(line_ch)
        style_chart_common(c2, theme, "🍂 Từ học mỗi ngày vs Đường KPI")
        c2.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}})
        c2.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#F5EAE0"}}})

        c3 = wb.add_chart({"type": "bar", "subtype": "percent_stacked"})
        c3.add_series({
            "name": "Mới học",
            "categories": [SH_STATS, 16, 20, 16, 20],
            "values": [SH_STATS, 16, 21, 16, 21],
            "fill": {"color": ter},
            "data_labels": {"value": True, "font": {"name": FONT_BODY, "size": 9.5, "bold": True, "color": "#FFFFFF"}},
        })
        c3.add_series({
            "name": "Đang ôn",
            "categories": [SH_STATS, 16, 20, 16, 20],
            "values": [SH_STATS, 17, 21, 17, 21],
            "fill": {"color": sec},
            "data_labels": {"value": True, "font": {"name": FONT_BODY, "size": 9.5, "bold": True, "color": dark}},
        })
        c3.add_series({
            "name": "Thuộc lòng",
            "categories": [SH_STATS, 16, 20, 16, 20],
            "values": [SH_STATS, 18, 21, 18, 21],
            "fill": {"color": accent},
            "data_labels": {"value": True, "font": {"name": FONT_BODY, "size": 9.5, "bold": True, "color": "#FFFFFF"}},
        })
        style_chart_common(c3, theme, "🧡 100% Stacked Bar — Mức độ thuộc")
        c3.set_y_axis({"visible": False})
        c3.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}})
        return [c1, c2, c3]

    # shorthair / snow hokkaido: Dual Donut + Clustered Bar (This vs Last Week) + Area Spline SRS
    c1 = wb.add_chart({"type": "doughnut"})
    c1.set_hole_size(48)
    c1.add_series({
        "name": "Mục tiêu Ngày",
        "categories": [SH_STATS, 1, 22, 2, 22],
        "values": [SH_STATS, 1, 23, 2, 23],
        "points": [{"fill": {"color": accent}}, {"fill": {"color": soft}}],
    })
    c1.add_series({
        "name": "Mục tiêu Tháng",
        "categories": [SH_STATS, 1, 22, 2, 22],
        "values": [SH_STATS, 1, 24, 2, 24],
        "points": [{"fill": {"color": sec}}, {"fill": {"color": "#E6F2F2"}}],
    })
    style_chart_common(c1, theme, "☁️ Dual Donut — Ngày & Tháng")

    c2 = wb.add_chart({"type": "bar", "subtype": "clustered"})
    c2.add_series({
        "name": "Tuần này",
        "categories": [SH_STATS, 10, 22, 16, 22],
        "values": [SH_STATS, 10, 23, 16, 23],
        "fill": {"color": accent},
        "border": {"none": True},
    })
    c2.add_series({
        "name": "Tuần trước",
        "categories": [SH_STATS, 10, 22, 16, 22],
        "values": [SH_STATS, 10, 24, 16, 24],
        "fill": {"color": soft},
        "border": {"none": True},
    })
    style_chart_common(c2, theme, "🌤️ So sánh Tuần này vs Tuần trước")
    c2.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#E4F0F7"}}})
    c2.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8.5, "color": dark}})

    c3 = wb.add_chart({"type": "area"})
    c3.add_series({
        "name": "Lượt ôn SRS",
        "categories": [SH_STATS, 17, 14, 30, 14],
        "values": [SH_STATS, 17, 16, 30, 16],
        "fill": {"color": soft},
        "border": {"color": accent, "width": 2.2},
    })
    style_chart_common(c3, theme, "🌈 Nhịp ôn tập SRS 14 ngày")
    c3.set_legend({"none": True})
    c3.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}})
    c3.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#E4F0F7"}}})
    return [c1, c2, c3]


# =============================================================================
# SHEET 2: 🐱/🐶 Dashboard (UNIFIED NEON MASTER LAYOUT FOR ALL 10 TEMPLATES!)
# =============================================================================
def build_dashboard_sheet(wb, ws, theme, fmt, vocab_rows, edition, is_mobile=False):
    ws.set_tab_color(theme["accent"])
    ws.hide_gridlines(2)
    ws.set_zoom(86 if not is_mobile else 100)

    c1, c2, c3 = create_theme_charts(wb, theme)
    hero_sprite = theme["sprite_dir"] / "stage_5_celebrate.png"
    daily_target = theme["daily_target"]
    icon = theme["dash_icon"]
    pet = theme["pet_noun_vn"]

    if is_mobile:
        col_w = [2, 8, 17, 17, 25, 2]
        for idx, w in enumerate(col_w):
            ws.set_column(idx, idx, w)
        paint_canvas(ws, 94, 6, fmt["canvas"])

        # Top Anime Scenery Banner + Clean Milk-White Plaque directly below
        for r in range(5):
            ws.set_row(r, 24)
        ws.merge_range("B1:E5", "", fmt["banner_frame"])
        b_buf = cropped_banner_bytes(theme["banner_path"], 640, 210)
        ws.insert_image("B1", "mob_banner.png", {"image_data": b_buf, "x_offset": 2, "y_offset": 2, "x_scale": 0.74, "y_scale": 0.72})

        ws.set_row(5, 20)
        ws.merge_range("B6:E6", f"VOCABULARY / DYU • {theme['num']:02d}", fmt["plaque_kicker"])
        ws.set_row(6, 30)
        ws.merge_range("B7:E7", theme["en_name"], fmt["plaque_title"])
        ws.set_row(7, 28)
        ws.merge_range("B8:C8", "🗓️ Ngày học:", fmt["ctrl_label"])
        ws.merge_range("D8:E8", TODAY, fmt["ctrl_date"])
        ws.set_row(8, 28)
        ws.merge_range("B9:C9", "🎯 Mục tiêu (6–10):", fmt["ctrl_label"])
        ws.merge_range("D9:E9", daily_target, fmt["ctrl_input"])
        ws.data_validation("D9", {"validate": "list", "source": ["6", "7", "8", "9", "10"]})

        # Hidden sync refs G8, J8, R11 so Stats & Vocab formulas stay 100% consistent!
        ws.set_column(6, 18, 2, None, {"hidden": True})
        ws.write_formula("G8", "=D8", fmt["ctrl_date"])
        ws.write_formula("J8", "=D9", fmt["ctrl_input"])
        ws.write_formula("R11", f"='{SH_STATS}'!$F$5", fmt["kpi_pct"])

        ws.set_row(9, 10)
        ws.set_row(10, 28)
        ws.merge_range("B11:E11", f"{icon} {theme['vn_name']}", fmt["card_title_center"])
        for r in range(11, 19):
            ws.set_row(r, 28)
        ws.merge_range("B12:E19", "", fmt["card_body_center"])
        h_buf = png_bytes_96dpi(hero_sprite, 265, 265)
        ws.insert_image("B12", "mob_hero.png", {"image_data": h_buf, "x_offset": 105, "y_offset": 10, "x_scale": 1.0, "y_scale": 1.0})

        ws.set_row(19, 28)
        ws.merge_range("B20:E20", '=IF(C21>=1,"🎉 100% ĂN MỪNG!",IF(C21>=0.85,"👑 90% PHỤ KIỆN",IF(C21>=0.6,"✨ 70% CỔ VŨ",IF(C21>=0.35,"📖 40% ĐỌC THẺ",IF(C21>0,"🐾 20% TỈNH GIẤC","💤 0% NGỦ SAY")))))', fmt["stage_badge"])
        ws.set_row(20, 28)
        ws.write_string("B21", "Đạt:", fmt["ctrl_label"])
        ws.write_formula("C21", "=IF(D9>0,MIN(1.5,B25/D9),0)", fmt["stage_pct"], 1.0)
        ws.merge_range("D21:E21", '=B25&"/"&D9&" từ hôm nay"', fmt["card_body_center"])
        ws.set_row(21, 26)
        ws.merge_range("B22:E22", '=REPT("█",MIN(10,ROUND(C21*10,0)))&REPT("░",MAX(0,10-ROUND(C21*10,0)))', fmt["progress_bar"])

        ws.set_row(22, 10)
        ws.set_row(23, 24)
        ws.set_row(24, 38)
        ws.set_row(25, 20)
        ws.merge_range("B24:C24", "ĐÃ TÍCH HÔM NAY", fmt["kpi_label"])
        ws.merge_range("B25:C25", '=COUNTIF(B34:B43,"☑")', fmt["kpi_val"])
        ws.merge_range("B26:C26", '="Mục tiêu: "&D9&" từ"', fmt["kpi_sub"])

        ws.merge_range("D24:E24", "CẦN ÔN SRS", fmt["kpi_label"])
        ws.merge_range("D25:E25", f"=COUNTIFS('{SH_VOCAB}'!$L$8:$L$250,\"<=\"&D8,'{SH_VOCAB}'!$C$8:$C$250,\"<>\",'{SH_VOCAB}'!$J$8:$J$250,\"<>Thuộc lòng\")", fmt["kpi_val"])
        ws.merge_range("D26:E26", "lịch ôn tự động", fmt["kpi_sub"])

        ws.set_row(26, 8)
        ws.set_row(27, 24)
        ws.set_row(28, 38)
        ws.set_row(29, 20)
        ws.merge_range("B28:C28", "CHUỖI STREAK 🔥", fmt["kpi_label"])
        ws.merge_range("B29:C29", f"=MAX('{SH_STATS}'!$S$2:$S$31)", fmt["kpi_val"])
        ws.merge_range("B30:C30", "ngày liên tiếp", fmt["kpi_sub"])

        ws.merge_range("D28:E28", "HOÀN THÀNH TUẦN", fmt["kpi_label"])
        ws.merge_range("D29:E29", f"=IFERROR(SUM('{SH_STATS}'!$P$25:$P$31)/(D9*2),0)", fmt["kpi_pct"])
        ws.merge_range("D30:E30", '="Tháng: "&TEXT(R11,"0%")', fmt["kpi_sub"])

        ws.set_row(30, 12)
        ws.set_row(31, 30)
        ws.merge_range("B32:E32", "🎯 TÍCH 6–10 TỪ VỰNG HÔM NAY", fmt["card_title"])
        ws.set_row(32, 40)
        ws.write("B33", "Tích", fmt["tbl_hdr"])
        ws.write("C33", "Từ vựng", fmt["tbl_hdr"])
        ws.write("D33", "Phiên âm", fmt["tbl_hdr"])
        ws.write("E33", "Nghĩa Tiếng Việt", fmt["tbl_hdr"])

        for i in range(10):
            r = 33 + i
            ws.set_row(r, 46)
            item = vocab_rows[i]
            alt = (i % 2 == 1)
            ws.write_string(r, 1, "☑" if i < daily_target else "☐", fmt["tbl_check"])
            ws.write_string(r, 2, item["word"], fmt["tbl_word_alt"] if alt else fmt["tbl_word"])
            ws.write_string(r, 3, item["phonetic"], fmt["tbl_center_alt"] if alt else fmt["tbl_center"])
            ws.write_string(r, 4, item["meaning"], fmt["tbl_cell_alt"] if alt else fmt["tbl_cell"])
        ws.data_validation("B34:B43", {"validate": "list", "source": ["☐", "☑"]})
        ws.conditional_format("B34:B43", {"type": "cell", "criteria": "==", "value": '"☑"', "format": fmt["cf_check_on"]})
        ws.conditional_format("C34:E43", {"type": "formula", "criteria": '=$B34="☑"', "format": fmt["cf_row_on"]})

        for r in range(43, 93):
            ws.set_row(r, 22)
        ws.merge_range("B45:E45", "📊 BIỂU ĐỒ CHUYÊN BIỆT", fmt["card_title_center"])
        ws.insert_chart("B46", c1, {"x_offset": 4, "y_offset": 6, "x_scale": 0.96, "y_scale": 0.90})
        ws.insert_chart("B60", c2, {"x_offset": 4, "y_offset": 6, "x_scale": 0.96, "y_scale": 0.90})
        ws.insert_chart("B74", c3, {"x_offset": 4, "y_offset": 6, "x_scale": 0.96, "y_scale": 0.90})
        return

    # ------------------------------------------------------------------
    # DESKTOP MASTER LAYOUT (Unified for ALL 10 Templates: 01-05 Cats & 06-10 Dogs!)
    # ------------------------------------------------------------------
    col_w = [
        2.5,               # A margin
        13.5, 13.5, 13.5,  # B..D: Title Plaque / Pet Companion Card
        2.2,               # E gutter
        8.5, 15.5, 11.5,   # F..H: Checkbox / Date / Word
        12, 11.5, 15,      # I..K: Phonetic / Meaning
        15, 13.5, 9.5,     # L..N: Meaning / Status / Gutter
        12, 12, 12,        # O..Q: KPI 4 / Chart 1
        12.5, 12.5,        # R..S: KPI 5 / Chart 1
        2.5,               # T margin
    ]
    for idx, w in enumerate(col_w):
        ws.set_column(idx, idx, w)
    paint_canvas(ws, 57, 20, fmt["canvas"])

    # Rows 1..6: Left crisp Milk-White Title Plaque (B1:D6) + Right Full-Bleed Anime Scenery Banner (F1:S6)!
    for r in range(6):
        ws.set_row(r, 24)
    ws.merge_range("B1:D2", f"VOCABULARY / DYU  •  {theme['num']:02d}", fmt["plaque_kicker"])
    ws.merge_range("B3:D4", theme["en_name"], fmt["plaque_title"])
    ws.merge_range("B5:D6", theme["scene_vn"], fmt["plaque_sub"])
    ws.merge_range("F1:S6", "", fmt["banner_frame"])
    if edition not in ("pro_macro", "excel_universal_offline"):
        b_buf = cropped_banner_bytes(theme["banner_path"], 1140, 200)
        ws.insert_image("F1", "dash_banner.png", {"image_data": b_buf, "x_offset": 2, "y_offset": 2, "x_scale": 1.07, "y_scale": 0.93})

    ws.set_row(6, 10)
    # Row 8 (index 7): Date, Daily Target (6-10) & Full-Width Status Bar
    ws.set_row(7, 34)
    ws.merge_range("B8:D8", f"{icon} {theme['vn_name']}", fmt["card_title_center"])
    ws.write_string("F8", "🗓️ Ngày:", fmt["ctrl_label"])
    ws.write_datetime("G8", TODAY, fmt["ctrl_date"])
    ws.merge_range("H8:I8", "🎯 Mục tiêu (6–10):", fmt["ctrl_label"])
    ws.write_number("J8", daily_target, fmt["ctrl_input"])
    ws.data_validation("J8", {"validate": "list", "source": ["6", "7", "8", "9", "10"]})
    ws.merge_range(
        "K8:S8",
        f'="📌 Đang xem ngày "&TEXT(G8,"dd/mm/yyyy")&"  •  Tích đủ "&J8&" từ hôm nay để {pet} ăn mừng 100%!"',
        fmt["tip_bar"],
    )

    # Row 9 (index 8): Sleek Pastel Pill Action Tray (excel_com_enhancer injects Rounded Rectangle Shapes!)
    if edition in ("pro_macro", "excel_universal_offline"):
        ws.set_row(8, 34)
        ws.merge_range("B9:S9", "", fmt["pill_tray"])
    else:
        ws.set_row(8, 10)

    # Rows 10..12: 5 Full Crisp Milk-White KPI Cards (Synchronized for ALL 10 Templates!)
    ws.set_row(9, 25)
    ws.set_row(10, 38)
    ws.set_row(11, 20)
    ws.set_row(12, 10)

    ws.merge_range("F10:H10", "ĐÃ TÍCH HÔM NAY", fmt["kpi_label"])
    ws.merge_range("F11:H11", '=COUNTIF(F16:F25,"☑")', fmt["kpi_val"])
    ws.merge_range("F12:H12", '="Mục tiêu: "&$J$8&" từ/ngày"', fmt["kpi_sub"])

    ws.merge_range("I10:K10", "TỪ CẦN ÔN SRS", fmt["kpi_label"])
    ws.merge_range("I11:K11", f"=COUNTIFS('{SH_VOCAB}'!$L$8:$L$250,\"<=\"&$G$8,'{SH_VOCAB}'!$C$8:$C$250,\"<>\",'{SH_VOCAB}'!$J$8:$J$250,\"<>Thuộc lòng\")", fmt["kpi_val"])
    ws.merge_range("I12:K12", "tự lọc từ Kho Từ Vựng", fmt["kpi_sub"])

    ws.merge_range("L10:N10", "CHUỖI STREAK 🔥", fmt["kpi_label"])
    ws.merge_range("L11:N11", f"=MAX('{SH_STATS}'!$S$2:$S$31)", fmt["kpi_val"])
    ws.merge_range("L12:N12", "ngày học liên tiếp", fmt["kpi_sub"])

    ws.merge_range("O10:Q10", "HOÀN THÀNH TUẦN", fmt["kpi_label"])
    ws.merge_range("O11:Q11", f"=IFERROR(SUM('{SH_STATS}'!$P$25:$P$31)/($J$8*2),0)", fmt["kpi_pct"])
    ws.merge_range("O12:Q12", "7 ngày gần nhất", fmt["kpi_sub"])

    ws.merge_range("R10:S10", "HOÀN THÀNH THÁNG", fmt["kpi_label"])
    ws.merge_range("R11:S11", f"='{SH_STATS}'!$F$5", fmt["kpi_pct"])
    ws.merge_range("R12:S12", "30 ngày qua", fmt["kpi_sub"])

    # Left Column (B10:D26): Pet Companion Stage Card (Crisp white frame showing Astra's 640x640 art!)
    ws.merge_range("B10:D10", f"{icon} {pet.upper()} ĐỒNG HÀNH", fmt["card_title_center"])
    for r in range(13, 26):
        ws.set_row(r, 31)
    ws.merge_range("B11:D19", "", fmt["card_body_center"])
    if edition != "pro_macro":
        h_buf = png_bytes_96dpi(hero_sprite, 260, 260)
        ws.insert_image("B11", "hero_pet.png", {"image_data": h_buf, "x_offset": 26, "y_offset": 12, "x_scale": 1.0, "y_scale": 1.0})

    ws.set_row(19, 30)
    ws.merge_range(
        "B20:D20",
        '=IF(C21>=1,"🎉 100% ĂN MỪNG!",IF(C21>=0.85,"👑 90% ĐỘI PHỤ KIỆN",IF(C21>=0.6,"✨ 70% ĐANG CỔ VŨ",IF(C21>=0.35,"📖 40% ĐỌC THẺ TỪ",IF(C21>0,"🐾 20% TỈNH GIẤC","💤 0% ĐANG NGỦ SAY")))))',
        fmt["stage_badge"],
    )
    ws.set_row(20, 30)
    ws.write_string("B21", "Tiến độ:", fmt["ctrl_label"])
    ws.write_formula("C21", "=IF($J$8>0,MIN(1.5,F11/$J$8),0)", fmt["stage_pct"], 1.0)
    ws.write_formula("D21", '=F11&"/"&$J$8&" từ"', fmt["card_body_center"])

    ws.set_row(21, 28)
    ws.merge_range("B22:D22", '=REPT("█",MIN(10,ROUND(C21*10,0)))&REPT("░",MAX(0,10-ROUND(C21*10,0)))', fmt["progress_bar"])

    ws.set_row(22, 30)
    ws.set_row(23, 30)
    ws.merge_range("B24:D24", "🐾 6 MỐC TIẾN HÓA NGÀY", fmt["card_title_center"])
    ws.set_row(24, 30)
    ws.set_row(25, 30)
    for col_i, txt in enumerate(["0% Ngủ", "20% Tỉnh", "40% Thẻ"]):
        ws.write_string(24, 1 + col_i, txt, fmt["tbl_center"])
    for col_i, txt in enumerate(["70% Cổ vũ", "90% Mũ", "100% 🎉"]):
        ws.write_string(25, 1 + col_i, txt, fmt["tbl_center"])
    ws.conditional_format("B25", {"type": "formula", "criteria": "=$C$21>=0", "format": fmt["cf_stage_on"]})
    ws.conditional_format("C25", {"type": "formula", "criteria": "=$C$21>0", "format": fmt["cf_stage_on"]})
    ws.conditional_format("D25", {"type": "formula", "criteria": "=$C$21>=0.35", "format": fmt["cf_stage_on"]})
    ws.conditional_format("B26", {"type": "formula", "criteria": "=$C$21>=0.60", "format": fmt["cf_stage_on"]})
    ws.conditional_format("C26", {"type": "formula", "criteria": "=$C$21>=0.85", "format": fmt["cf_stage_on"]})
    ws.conditional_format("D26", {"type": "formula", "criteria": "=$C$21>=1", "format": fmt["cf_stage_on"]})

    # Middle Panel (F14:M25): Daily 6-10 Word Checklist with HABIT-TRACKER PASTEL CHECKBOXES!
    ws.set_row(13, 28)
    ws.merge_range("F14:M14", f"🎯 MỤC TIÊU TỪ VỰNG HÔM NAY (Tích đủ 6–10 từ để {pet} ăn mừng!)", fmt["card_title"])
    ws.set_row(14, 30)
    ws.write("F15", "Tích", fmt["tbl_hdr"])
    ws.merge_range("G15:H15", "Từ vựng", fmt["tbl_hdr"])
    ws.merge_range("I15:J15", "Phiên âm", fmt["tbl_hdr"])
    ws.merge_range("K15:L15", "Nghĩa Tiếng Việt", fmt["tbl_hdr"])
    ws.write("M15", "Trạng thái", fmt["tbl_hdr"])

    for i in range(10):
        r = 15 + i
        ex_r = r + 1
        item = vocab_rows[i]
        alt = (i % 2 == 1)
        f_w = fmt["tbl_word_alt"] if alt else fmt["tbl_word"]
        f_c = fmt["tbl_center_alt"] if alt else fmt["tbl_center"]
        f_t = fmt["tbl_cell_alt"] if alt else fmt["tbl_cell"]
        ws.write_string(r, 5, "☑" if i < daily_target else "☐", fmt["tbl_check"])
        ws.merge_range(r, 6, r, 7, item["word"], f_w)
        ws.merge_range(r, 8, r, 9, item["phonetic"], f_c)
        ws.merge_range(r, 10, r, 11, item["meaning"], f_t)
        ws.write_formula(r, 12, f'=IF(F{ex_r}="☑","☑ Đã thuộc","📝 Đang học")', f_c)

    ws.data_validation("F16:F25", {"validate": "list", "source": ["☐", "☑"]})
    # HABIT TRACKER PASTEL CHECKBOX + FULL SOFT ROW HIGHLIGHT + HARMONIZED STATUS PILL!
    ws.conditional_format("F16:F25", {"type": "cell", "criteria": "==", "value": '"☑"', "format": fmt["cf_check_on"]})
    ws.conditional_format("G16:L25", {"type": "formula", "criteria": '=$F16="☑"', "format": fmt["cf_row_on"]})
    ws.conditional_format("M16:M25", {"type": "text", "criteria": "containing", "value": "Đã thuộc", "format": fmt["cf_status_done"]})
    ws.conditional_format("M16:M25", {"type": "text", "criteria": "containing", "value": "Đang học", "format": fmt["cf_status_todo"]})

    # Right Top Panel (O14:S25): Chart 1 (Donut / Gauge / Progress Ring / Dual Donut)
    ws.insert_chart("O14", c1, {"x_offset": 4, "y_offset": 2, "x_scale": 0.96, "y_scale": 1.32})

    # Middle-Bottom Panel (B28:S36): SRS Review Queue
    ws.set_row(26, 12)
    ws.set_row(27, 28)
    ws.merge_range("B28:S28", "🔔 TỪ CẦN ÔN HÔM NAY (LỊCH SPACED REPETITION TỰ LỌC TỪ KHO TỪ VỰNG)", fmt["card_title"])
    ws.set_row(28, 30)
    ws.write("B29", "STT", fmt["tbl_hdr"])
    ws.merge_range("C29:D29", "Từ vựng", fmt["tbl_hdr"])
    ws.merge_range("E29:G29", "Phiên âm", fmt["tbl_hdr"])
    ws.merge_range("H29:K29", "Nghĩa Tiếng Việt", fmt["tbl_hdr"])
    ws.merge_range("L29:Q29", "Ví dụ thực tế", fmt["tbl_hdr"])
    ws.merge_range("R29:S29", "Mức nhớ", fmt["tbl_hdr"])

    for i in range(6):
        r = 29 + i
        rank_n = i + 1
        ws.set_row(r, 34)
        alt = (i % 2 == 1)
        f_c = fmt["tbl_center_alt"] if alt else fmt["tbl_center"]
        f_w = fmt["tbl_word_alt"] if alt else fmt["tbl_word"]
        f_t = fmt["tbl_cell_alt"] if alt else fmt["tbl_cell"]
        ws.write_formula(r, 1, f'=IF(C{r+1}="","",{rank_n})', f_c)
        ws.merge_range(r, 2, r, 3, f'=IFERROR(INDEX(\'{SH_VOCAB}\'!$C$8:$C$250,MATCH({rank_n},\'{SH_VOCAB}\'!$N$8:$N$250,0)),"")', f_w)
        ws.merge_range(r, 4, r, 6, f'=IFERROR(INDEX(\'{SH_VOCAB}\'!$D$8:$D$250,MATCH({rank_n},\'{SH_VOCAB}\'!$N$8:$N$250,0)),"")', f_c)
        ws.merge_range(r, 7, r, 10, f'=IFERROR(INDEX(\'{SH_VOCAB}\'!$F$8:$F$250,MATCH({rank_n},\'{SH_VOCAB}\'!$N$8:$N$250,0)),"")', f_t)
        ws.merge_range(r, 11, r, 16, f'=IFERROR(INDEX(\'{SH_VOCAB}\'!$G$8:$G$250,MATCH({rank_n},\'{SH_VOCAB}\'!$N$8:$N$250,0)),"")', f_t)
        ws.merge_range(r, 17, r, 18, f'=IFERROR(INDEX(\'{SH_VOCAB}\'!$J$8:$J$250,MATCH({rank_n},\'{SH_VOCAB}\'!$N$8:$N$250,0)),"")', f_c)

    ws.conditional_format("R30:S35", {"type": "cell", "criteria": "==", "value": '"Mới học"', "format": fmt["cf_new"]})
    ws.conditional_format("R30:S35", {"type": "cell", "criteria": "==", "value": '"Đang ôn"', "format": fmt["cf_review"]})

    # Bottom Analytics Deck (B38:S55): Chart 2 (Left) & Chart 3 (Right)
    ws.set_row(36, 12)
    ws.set_row(37, 28)
    ws.merge_range("B38:S38", f"📊 CỤM BIỂU ĐỒ ĐẶC TRƯNG — {theme['charts_vn'].upper()}", fmt["card_title"])
    for r in range(38, 56):
        ws.set_row(r, 22)
    ws.insert_chart("B39", c2, {"x_offset": 4, "y_offset": 4, "x_scale": 1.60, "y_scale": 1.22})
    ws.insert_chart("L39", c3, {"x_offset": 4, "y_offset": 4, "x_scale": 1.44, "y_scale": 1.22})


# =============================================================================
# MASTER BUILDER FOR ALL 40 WORKBOOKS (10 THEMES x 4 EDITIONS)
# =============================================================================
def build_single_workbook(theme, edition, out_path: Path):
    is_mobile = (edition == "mobile_portrait_sheets")
    sh_dash = f"{theme['dash_icon']} Dashboard"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    wb = xlsxwriter.Workbook(str(out_path))
    wb.set_properties({
        "title": f"Vocabulary Tracker for Everyone by Dyu — {theme['en_name']}",
        "author": "Dyu (Than Trong Duy)",
        "comments": f"Edition: {edition} | Theme: {theme['vn_name']} | 4-Sheet Clean Architecture",
    })

    if edition == "pro_macro":
        wb.add_vba_project(str(VBA_BIN))

    fmt = make_formats(wb, theme, is_mobile=is_mobile)
    vocab_rows = build_vocab_rows(theme, TODAY)

    # STRICTLY 4 SHEETS ONLY (ZERO _Database, ZERO _Calc!)
    ws_guide = wb.add_worksheet(SH_GUIDE)
    ws_dash = wb.add_worksheet(sh_dash)
    ws_vocab = wb.add_worksheet(SH_VOCAB)
    ws_stats = wb.add_worksheet(SH_STATS)

    if edition == "pro_macro":
        wb.set_vba_name("ThisWorkbook")
        ws_guide.set_vba_name("Sheet1")
        ws_dash.set_vba_name("Sheet2")
        ws_vocab.set_vba_name("Sheet3")
        ws_stats.set_vba_name("Sheet4")

    build_vocab_sheet(wb, ws_vocab, theme, fmt, vocab_rows, edition, sh_dash, is_mobile=is_mobile)
    build_stats_sheet(wb, ws_stats, theme, fmt, sh_dash, is_mobile=is_mobile)
    build_dashboard_sheet(wb, ws_dash, theme, fmt, vocab_rows, edition, is_mobile=is_mobile)
    build_guide_sheet(wb, ws_guide, theme, fmt, edition, sh_dash, is_mobile=is_mobile)

    ws_guide.activate()

    for ws in [ws_guide, ws_dash, ws_vocab, ws_stats]:
        if is_mobile:
            ws.set_portrait()
        else:
            ws.set_landscape()
        ws.fit_to_pages(1, 0)

    wb.close()


def main():
    print("1/2 Compiling unified 4-sheet VBA binary (vbaProject.bin)...")
    compile_vba_project(VBA_DIR, VBA_BIN)

    print("2/2 Building all 40 clean 4-sheet workbooks (10 themes x 4 editions, LOCKED Astra assets)...")
    editions = [
        ("pro_macro", "xlsm", "ProMacro"),
        ("excel_universal_offline", "xlsx", "UniversalOffline"),
        ("google_sheets_edition", "xlsx", "GoogleSheets"),
        ("mobile_portrait_sheets", "xlsx", "MobilePortrait"),
    ]

    count = 0
    for theme in THEMES:
        for folder, ext, suffix in editions:
            fname = f"{theme['file_stem']}_{suffix}.{ext}"
            out_path = ROOT / "templates" / folder / fname
            build_single_workbook(theme, folder, out_path)
            count += 1
            print(f"  [{count:02d}/40] {out_path.relative_to(ROOT)}")

    print(f"Done! Built all {count} clean 4-sheet workbooks in {ROOT / 'templates'}")


if __name__ == "__main__":
    main()
