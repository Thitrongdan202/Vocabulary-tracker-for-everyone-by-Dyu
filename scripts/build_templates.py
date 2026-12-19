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

import argparse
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

FONT_HERO = "Dancing Script"
FONT_HEADING = "Mali"
FONT_BODY = "Be Vietnam Pro"

SH_GUIDE = "📖 Hướng Dẫn"
SH_VOCAB = "📚 Kho Từ Vựng"
SH_STATS = "📊 Thống Kê Tuần & Tháng"
SH_CALC = "_Calc"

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
        "flat_tip": f(
            font_size=9.5 if not is_mobile else 10,
            italic=True,
            font_color=t["accent_dark"],
            bg_color=t["card_cream"],
            align="center",
            valign="vcenter",
            text_wrap=True,
        ),
        "canvas": f(bg_color=t["bg_outer"]),
        # Crisp Milk-White Header Title Plaque (Sakura Shiba Inu style — never drowns text!)
        "plaque_kicker": f(
            font_size=8.5 if (t.get("christmas_mode") and not is_mobile) else (9 if not is_mobile else 10),
            bold=True,
            font_color=t["accent"],
            bg_color="#FFFFFF",
            top=6 if t.get("christmas_mode") else 1,
            left=6 if t.get("christmas_mode") else 1,
            right=6 if t.get("christmas_mode") else 1,
            border_color=t.get("festive_border", t["border"]) if t.get("christmas_mode") else t["border"],
            align="center",
            valign="bottom",
        ),
        "plaque_title": f(
            font_name=FONT_HERO,
            font_size=26 if not is_mobile else 24,
            bold=True,
            font_color=t["accent_dark"],
            bg_color="#FFFFFF",
            left=6 if t.get("christmas_mode") else 1,
            right=6 if t.get("christmas_mode") else 1,
            border_color=t.get("festive_border", t["border"]) if t.get("christmas_mode") else t["border"],
            align="center",
            valign="vcenter",
            text_wrap=True,
        ),
        "plaque_sub": f(
            font_size=9.5 if not is_mobile else 10.5,
            bold=True,
            font_color=t["text_muted"],
            bg_color="#FFFFFF",
            bottom=6 if t.get("christmas_mode") else 1,
            left=6 if t.get("christmas_mode") else 1,
            right=6 if t.get("christmas_mode") else 1,
            border_color=t.get("festive_border", t["border"]) if t.get("christmas_mode") else t["border"],
            align="center",
            valign="top",
        ),
        "banner_frame": f(
            bg_color="#FFFFFF",
            border=6 if t.get("christmas_mode") else 1,
            border_color=t.get("festive_border", t["border"]) if t.get("christmas_mode") else t["border"],
        ),
        "card_title": f(
            font_name=FONT_HEADING,
            font_size=13.5 if is_mobile else 12.5,
            bold=True,
            font_color=t["accent_dark"],
            bg_color=t["bg_soft"],
            border=1,
            border_color=t["border"],
            align="left",
            indent=1,
        ),
        "card_title_center": f(
            font_name=FONT_HEADING,
            font_size=13.5 if is_mobile else 12.5,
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
        "pet_frame": f(
            bg_color=t["card_bg"],
            border=6 if t.get("christmas_mode") else 1,
            border_color=t.get("festive_border", t["border"]) if t.get("christmas_mode") else t["border"],
            text_wrap=True,
            align="center",
            valign="vcenter",
        ),
        "kpi_label": f(
            font_size=10 if is_mobile else 9,
            bold=True,
            font_color="#FFF9E8" if t.get("christmas_mode") else t["text_muted"],
            bg_color=t["accent"] if t.get("christmas_mode") else t["card_bg"],
            top=6 if t.get("christmas_mode") else 2,
            top_color=t.get("festive_border", t["accent"]) if t.get("christmas_mode") else t["accent"],
            left=1, right=1,
            left_color=t.get("festive_border", t["border"]) if t.get("christmas_mode") else t["border"],
            right_color=t.get("festive_border", t["border"]) if t.get("christmas_mode") else t["border"],
            align="center",
        ),
        "kpi_val": f(
            font_name=FONT_BODY,
            font_size=22 if is_mobile else 20,
            bold=True,
            font_color=t["accent_dark"],
            bg_color=t["card_bg"],
            left=1, right=1,
            left_color=t["border"], right_color=t["border"],
            align="center",
        ),
        "kpi_pct": f(
            font_name=FONT_BODY,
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
            font_name=FONT_HEADING,
            font_size=12.0 if is_mobile else 10.5,
            bold=True,
            font_color=t["accent_dark"],
            bg_color=t["bg_soft"],
            border=1,
            border_color=t["border"],
            align="center",
            text_wrap=True,
        ),
        "stage_pct": f(
            font_name=FONT_BODY,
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
            font_name=FONT_BODY,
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
        # SUNFLOWER-GARDEN NATIVE 1-CLICK PASTEL CHECKBOX (Unchecked FALSE: pure #FFFFFF + soft theme pastel square outline!)
        "tbl_check": f(
            font_name=FONT_BODY,
            font_size=14 if is_mobile else 12,
            bold=True,
            font_color=t["check_box"],
            bg_color="#FFFFFF",
            border=1,
            border_color=t["border"],
            align="center",
            valign="vcenter",
        ),
        # UNIVERSAL 2016-365 FORM CONTROL CHECKBOX CELL (;;; hides TRUE/FALSE text cleanly underneath Form Checkbox!)
        "tbl_check_hidden": f(
            font_name=FONT_BODY,
            font_size=10,
            bg_color="#FFFFFF",
            border=1,
            border_color=t["border"],
            align="center",
            valign="vcenter",
            num_format=";;;",
        ),
        "ctrl_chk_hidden": f(
            font_name=FONT_BODY,
            font_size=10,
            bg_color="#FFFFFF",
            border=2,
            border_color=t["accent"],
            align="center",
            valign="vcenter",
            num_format=";;;",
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
            font_name=FONT_HEADING,
            font_size=16 if is_mobile else 16.5,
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
            font_name=FONT_HEADING,
            font_size=12.5,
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
            font_name=FONT_BODY,
            font_size=9.5,
            bold=True,
            font_color=t["accent_dark"],
            bg_color=t["bg_soft"],
            border=1,
            border_color=t["border"],
            align="center",
            text_wrap=True,
        ),
        # Conditional formatting styles (Harmonized theme-pastel palette — zero harsh green/black!)
        "cf_hide_white": wb.add_format({"font_color": "#FFFFFF", "bg_color": "#FFFFFF"}),
        "cf_new": wb.add_format({"bg_color": "#FFEAF0", "font_color": "#B54068", "bold": True}),
        "cf_review": wb.add_format({"bg_color": "#FFF4D4", "font_color": "#9A6310", "bold": True}),
        "cf_master": wb.add_format({"bg_color": t["accent_light"], "font_color": t["accent_dark"], "bold": True}),
        "cf_upcoming": wb.add_format({"bg_color": t["bg_soft"], "font_color": t["text_muted"], "bold": True}),
        "cf_due": wb.add_format({"bg_color": "#FFE5E5", "font_color": "#B53838", "bold": True}),
        "cf_rank_s": wb.add_format({"bg_color": "#FFF0B3", "font_color": "#996500", "bold": True}),
        "cf_rank_a": wb.add_format({"bg_color": t["accent_light"], "font_color": t["accent_dark"], "bold": True}),
        "cf_rank_b": wb.add_format({"bg_color": "#E0F0FF", "font_color": "#245C8A", "bold": True}),
        "cf_rank_c": wb.add_format({"bg_color": "#FCE8DC", "font_color": "#9E4B24", "bold": True}),
        "cf_unlocked": wb.add_format({"bg_color": t["accent_light"], "font_color": t["accent_dark"], "bold": True}),
        "cf_locked": wb.add_format({"bg_color": "#F5F2F3", "font_color": "#8A7E82"}),
        "cf_stage_on": wb.add_format({"bg_color": t["accent_light"], "font_color": t["accent_dark"], "bold": True}),
        "cf_stage_100": wb.add_format({"bg_color": t["accent"], "font_color": "#FFFFFF", "bold": True}),
        "cf_pill_on": wb.add_format({"bg_color": t["accent"], "font_color": "#FFFFFF", "bold": True}),
        # SUNFLOWER-GARDEN CHECKED CHECKBOX: ultra-soft pastel cell wash + medium theme accent checkbox square (white tick)!
        "cf_check_on": wb.add_format({"bg_color": t["check_bg_on"], "font_color": t["accent"], "bold": True}),
        "cf_check_on_hidden": wb.add_format({"bg_color": t["check_bg_on"], "num_format": ";;;"}),
        # Checked vocabulary row = airy ultra-soft theme pastel wash!
        "cf_row_on": wb.add_format({"bg_color": t["row_checked"]}),
        # Highlight selected week row on Stats sheet!
        "cf_week_hl": wb.add_format({"bg_color": t["check_bg_on"], "font_color": t["accent_dark"], "bold": True}),
        # Harmonized theme pastel status badges!
        "cf_status_done": wb.add_format({"bg_color": t["accent_light"], "font_color": t["accent_dark"], "bold": True}),
        "cf_status_todo": wb.add_format({"bg_color": "#FFF6DF", "font_color": "#946214", "bold": True}),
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
            f"• Nhấn 'Enable Content' khi mở lần đầu để bật 12 nút bo tròn pastel, 🎲 Đổ Xúc Xắc & tự lưu lịch sử.\n"
            f"• Trên {sh_dash}: tích 1-click Form CheckBox (chạy mượt cả Office 2016/2019/2021/365) -> {pet} tiến hóa 6 mốc (<5ms)!\n"
            f"• Chạm 100% mục tiêu (6–10 từ/ngày) -> thẻ ăn mừng góc trái trên + mưa hạt pastel lung linh!\n"
            f"• Chuyển [Hôm qua]/[Hôm nay]/[Ngày mai] & [Tháng trước]/[Tháng này]/[Tháng sau] tự động Save & Load mượt mà!"
        ),
        "excel_universal_offline": (
            "Excel Offline Mọi Đời",
            f"• Dùng ô tích bấm thẳng cực nhạy + ảnh {pet} tự lớn qua 6 mốc khi tích từ — chạy mượt mọi bản Excel Win/Mac!\n"
            f"• Không cần bật Macro: bấm thẳng vào ô vuông cột Tích trên {sh_dash} để thấy {pet} lớn dần từng bước.\n"
            f"• Trong 📚 Kho Từ Vựng: bấm ô vuông Che Nghĩa hoặc Che Từ để tự dò bài mọi lúc mọi nơi!"
        ),
        "google_sheets_edition": (
            "Google Sheets Desktop",
            f"• Tải lên Google Drive -> Mở bằng Google Trang tính (Google Sheets Desktop).\n"
            f"• Bố cục 4 thẻ bảng gọn gàng, sạch sẽ, hỗ trợ ô tích 1 chạm trên Google Sheets!"
        ),
        "mobile_portrait_sheets": (
            "Mobile Portrait Sheets",
            f"• Thiết kế 1 cột dọc bo tròn, chữ to rõ tối ưu cho điện thoại & iPad.\n"
            f"• Chạm nhẹ vào ô vuông để tích thuộc 6–10 từ mỗi ngày và dò bài bằng 1 tay trên Google Sheets Mobile."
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
        ws.merge_range(
            "B6:E6",
            "❄️ ✦ 🎄 PHIÊN BẢN KỈ NIỆM GIÁNG SINH 🎄 ✦ ❄️" if theme.get("christmas_mode") else f"VOCABULARY / DYU • {theme['num']:02d}",
            fmt["plaque_kicker"],
        )
        ws.set_row(6, 44)
        ws.merge_range("B7:E7", theme["en_name"], fmt["plaque_title"])
        ws.set_row(7, 22)
        ws.merge_range("B8:E8", theme["scene_vn"], fmt["plaque_sub"])

        cards = [
            ("🎯 1. Chọn Mục Tiêu Ngày (6–10 Từ)",
             f"Mở {sh_dash} -> chọn số từ ở ô Mục tiêu ngày (gợi ý 6–10 từ, mặc định 8). Bấm thẳng vào ô vuông để tích thuộc nhé!"),
            (f"🎉 2. Nuôi {pet.capitalize()} Lớn & Ăn Mừng 100%",
             f"{pet.capitalize()} lớn qua 6 mốc: 0% Ngủ say -> 20% Tỉnh giấc -> 40% Đọc thẻ -> 70% Cổ vũ -> 90% Phụ kiện -> 100% Ăn mừng!"),
            ("🃏 3. Tự Dò Bài Che Nghĩa / Che Từ",
             "Mở 📚 Kho Từ Vựng -> bật Che Nghĩa hoặc Che Từ để dò bài. Hệ thống tự nhắc các từ cần ôn lại lên Dashboard!"),
            (f"✨ 4. {ed_title}", ed_desc),
        ]
        cur_r = 9
        for title, body in cards:
            ws.set_row(cur_r, 34)
            ws.merge_range(cur_r, 1, cur_r, 4, title, fmt["card_title"])
            ws.set_row(cur_r + 1, 92)
            ws.merge_range(cur_r + 1, 1, cur_r + 1, 4, body, fmt["card_body"])
            ws.set_row(cur_r + 2, 10)
            cur_r += 3

        ws.set_row(cur_r, 34)
        ws.merge_range(cur_r, 1, cur_r, 4, "⚡ Mời Dyu một lon Monster nhé!", fmt["qr_title"])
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
    for r, rh in enumerate([22, 22, 38, 38, 22, 22]):
        ws.set_row(r, rh)
    ws.merge_range("B1:E2", f"VOCABULARY / DYU  •  {theme['num']:02d}", fmt["plaque_kicker"])
    ws.merge_range("B3:E4", theme["en_name"], fmt["plaque_title"])
    ws.merge_range("B5:E6", theme["scene_vn"], fmt["plaque_sub"])
    ws.merge_range("G1:N6", "", fmt["banner_frame"])
    # For non-COM editions (Google Sheets), insert cropped banner directly; COM editions refine exact pixel fit!
    if edition not in ("pro_macro", "excel_universal_offline"):
        b_buf = cropped_banner_bytes(theme["banner_path"], 960, 220)
        ws.insert_image("G1", "guide_banner.png", {"image_data": b_buf, "x_offset": 2, "y_offset": 2, "x_scale": 0.87, "y_scale": 0.96})

    ws.set_row(6, 10)
    ws.set_row(7, 42)
    ws.merge_range("B8:N8", f"✨ Hướng Dẫn Sử Dụng Nhanh — {theme['vn_name']} ({ed_title}) ✨", fmt["sec_banner"])
    ws.set_row(8, 10)

    # 4 Guide Cards (B10:J30) + VietQR Card (L10:N30)
    ws.set_row(9, 32)
    ws.merge_range("B10:E10", "🎯 Bước 1: Chọn Mục Tiêu & Bộ Từ Hôm Nay", fmt["card_title"])
    ws.merge_range("G10:J10", f"🎉 Bước 2: Tích Thuộc & Đón {pet.capitalize()} Lớn Lên", fmt["card_title"])
    ws.merge_range("L10:N10", "⚡ Mời Dyu một lon Monster", fmt["qr_title"])

    for r in range(10, 19):
        ws.set_row(r, 21)
    ws.merge_range(
        "B11:E19",
        f"1. Chuyển sang {sh_dash}, chọn số lượng ở ô 'Mục tiêu ngày' (gợi ý 6–10 từ/ngày).\n"
        f"2. Chọn sẵn từ trong danh sách hoặc gõ tay trực tiếp bất kỳ từ mới nào bạn thích.\n"
        f"3. Bấm thẳng vào ô vuông màu pastel dịu để tích đã thuộc (bấm lại nếu muốn bỏ tích).\n"
        f"4. Thao tác nhẹ nhàng, sạch sẽ — không hiện chữ kỹ thuật rườm rà!",
        fmt["card_body"],
    )
    ws.merge_range(
        "G11:J19",
        f"1. Mỗi lần tích thêm 1 từ, vòng tròn tiến độ và {pet} sẽ lớn dần qua 6 khoảnh khắc siêu cưng.\n"
        f"2. Hoàn thành hết đợt từ 'Đang ôn', hệ thống tự đẩy thêm từ 'Mới học' sang 'Đang ôn' để bạn học tiếp.\n"
        f"3. Ở bảng Từ Cần Ôn Hôm Nay: bấm tích 'Đã ôn' hoặc đổi 'Mức ôn' để tự động nhắc lại sau +1/+3/+7/+14 ngày!",
        fmt["card_body"],
    )

    ws.set_row(19, 10)
    ws.set_row(20, 32)
    ws.merge_range("B21:E21", "🃏 Bước 3: Tự Dò Bài Che Nghĩa / Che Từ", fmt["card_title"])
    ws.merge_range("G21:J21", f"✨ Bước 4: Về Bản {ed_title}", fmt["card_title"])

    for r in range(21, 30):
        ws.set_row(r, 21)
    ws.merge_range(
        "B22:E30",
        f"1. Mở 📚 Kho Từ Vựng (có sẵn 40 từ mẫu IELTS / HSK / JLPT / Giao tiếp để bạn bắt đầu ngay).\n"
        f"2. Bật chế độ Che Nghĩa hoặc Che Từ để tự kiểm tra trí nhớ nhanh.\n"
        f"3. Cột 'Ngày ôn tiếp theo' tự động tính lịch nhắc lại và đưa từ cần ôn lên {sh_dash}!",
        fmt["card_body"],
    )
    ws.merge_range("G22:J30", ed_desc, fmt["card_body"])

    # VietQR Monster Card (L11:N30)
    ws.merge_range("L11:N27", "", fmt["card_body_center"])
    ws.insert_image("L11", str(QR_PATH), {"x_offset": 24, "y_offset": 8, "x_scale": 0.37, "y_scale": 0.37})
    ws.merge_range("L28:N30", "THAN TRONG DUY\n1903 6969 0770 14 • Techcombank\nCảm ơn bạn đã tiếp năng lượng!", fmt["qr_info"])

    # Bottom 6-Stage Evolution Showcase Strip (Rows 32..44) — uses Astra's locked growth_strip.png!
    ws.set_row(30, 10)
    ws.set_row(31, 32)
    ws.merge_range("B32:N32", f"🐾 Sáu Khoảnh Khắc Của {theme['vn_name']} (0% → 100% Ăn Mừng: {theme['celebrate_vn']})", fmt["card_title_center"])

    if theme["strip_has_labels"] and (theme["sprite_dir"] / "growth_strip.png").exists():
        for r in range(32, 43):
            ws.set_row(r, 22)
        ws.merge_range("B33:N43", "", fmt["card_body_center"])
        s_buf = png_bytes_96dpi(theme["sprite_dir"] / "growth_strip.png", 1180, 260)
        ws.insert_image("B33", "growth_strip.png", {"image_data": s_buf, "x_offset": 32, "y_offset": 28, "x_scale": 1.0, "y_scale": 1.0})
    elif (theme["sprite_dir"] / "growth_strip.png").exists():
        # For Dogs (06-10) & 11-20 with art-only growth_strip.png -> normalize to exact 96 DPI fit!
        for r in range(32, 41):
            ws.set_row(r, 22)
        ws.merge_range("B33:N41", "", fmt["card_body_center"])
        s_buf = png_bytes_96dpi(theme["sprite_dir"] / "growth_strip.png", 1180, 215)
        ws.insert_image("B33", "dog_strip.png", {"image_data": s_buf, "x_offset": 32, "y_offset": 14, "x_scale": 1.0, "y_scale": 1.0})
        ws.set_row(41, 34)
        ws.set_row(42, 10)
        caps = [
            ("B42:C42", "0% (0 từ)\nNgủ say"),
            ("D42:E42", "10% (1+ từ)\nTỉnh giấc"),
            ("F42:G42", "35% (3–4 từ)\nĐọc thẻ"),
            ("H42:I42", "60% (5–6 từ)\nCổ vũ"),
            ("J42:K42", "80% (7–9 từ)\nPhụ kiện"),
            ("L42:N42", "100% Đủ KPI\nĂn mừng!"),
        ]
        for rng, txt in caps:
            ws.merge_range(rng, txt, fmt["strip_cap"])
    else:
        for r in range(32, 41):
            ws.set_row(r, 22)
        ws.merge_range("B33:N41", "", fmt["card_body_center"])
        stage_files = [
            "stage_0_sleep.png",
            "stage_1_wakeup.png",
            "stage_2_study.png",
            "stage_3_confident.png",
            "stage_4_crowned.png",
            "stage_5_celebrate.png",
        ]
        for s_idx, s_fname in enumerate(stage_files):
            sp_buf = png_bytes_96dpi(theme["sprite_dir"] / s_fname, 168, 168)
            ws.insert_image("B33", f"guide_stage_{s_idx}.png", {
                "image_data": sp_buf,
                "x_offset": 38 + s_idx * 196,
                "y_offset": 16,
                "x_scale": 1.0,
                "y_scale": 1.0,
            })
        ws.set_row(41, 34)
        ws.set_row(42, 10)
        caps = [
            ("B42:C42", "0% (0 từ)\nNgủ say"),
            ("D42:E42", "10% (1+ từ)\nTỉnh giấc"),
            ("F42:G42", "35% (3–4 từ)\nĐọc thẻ"),
            ("H42:I42", "60% (5–6 từ)\nCổ vũ"),
            ("J42:K42", "80% (7–9 từ)\nPhụ kiện"),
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

    col_w = [2.5, 6, 22, 22, 16, 34, 46, 17, 14, 14, 8, 15, 19, 9, 12, 9, 9]
    for idx, w in enumerate(col_w):
        ws.set_column(idx, idx, w)
    ws.set_column(13, 16, 9, None, {"hidden": True})  # Hidden: N=SRS_Rank, O=LastReviewDate, P=Pool_Order, Q=Pool_Rank

    ws.set_row(0, 10)
    ws.set_row(1, 42)
    ws.merge_range("B2:M2", f"📚 Kho Từ Vựng & Tự Dò Bài — {theme['vn_name']}", fmt["sec_banner"])
    ws.set_row(2, 24)
    ws.merge_range("B3:M3", "Kho lưu trữ toàn bộ từ vựng của bạn • Tự tính lịch nhắc ôn lại (+1 / +3 / +7 / +14 ngày) • Bật Che Nghĩa / Che Từ để dò bài!", fmt["tip_bar"])
    ws.set_row(3, 8)

    ws.set_row(4, 34)
    if edition == "pro_macro":
        ws.merge_range("B5:D5", "", fmt["pill_tray"])
        ws.merge_range("E5:G5", "", fmt["pill_tray"])
        ws.merge_range(
            "H5:M5",
            f'=IF(AND(\'{SH_STATS}\'!$AB$18=FALSE,\'{SH_STATS}\'!$AB$19=FALSE),"👀 Đang hiển thị đầy đủ — Bấm nút Che Nghĩa / Che Từ bên trái để dò bài nhé!",IF(\'{SH_STATS}\'!$AB$18,"🙈 Đang che nghĩa — Hãy tự nhớ lại nghĩa Tiếng Việt nhé!","🙈 Đang che từ — Hãy nhìn nghĩa đoán lại từ vựng nhé!"))',
            fmt["tip_bar"],
        )
    elif edition == "excel_universal_offline":
        ws.merge_range("B5:C5", "🙈 Che Nghĩa:", fmt["ctrl_label"])
        ws.write_boolean("D5", False, fmt["ctrl_chk_hidden"])
        ws.conditional_format("D5", {"type": "formula", "criteria": "=D5=TRUE", "format": fmt["cf_check_on_hidden"]})

        ws.merge_range("E5:F5", "🙈 Che Từ:", fmt["ctrl_label"])
        ws.write_boolean("G5", False, fmt["ctrl_chk_hidden"])
        ws.conditional_format("G5", {"type": "formula", "criteria": "=G5=TRUE", "format": fmt["cf_check_on_hidden"]})

        ws.merge_range(
            "H5:M5",
            '=IF(AND(D5=FALSE,G5=FALSE),"👀 Đang hiển thị đầy đủ — Bấm vào ô vuông Che Nghĩa hoặc Che Từ bên trái để tự dò bài nhé!",IF(D5=TRUE,"🙈 Đang che nghĩa — Hãy tự nhớ lại nghĩa Tiếng Việt nhé!","🙈 Đang che từ — Hãy nhìn nghĩa đoán lại từ vựng nhé!"))',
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
        "Mức ôn", "Lần ôn", "Ngày ôn\ntiếp theo", "Trạng thái ôn",
        "SRS_Rank", "LastReviewDate", "Pool_Order", "Pool_Rank",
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

        srs_f = f'=IF(I{ex_r}="","",IF(J{ex_r}="Thuộc lòng",IF(O{ex_r}="",I{ex_r},O{ex_r})+14,IF(J{ex_r}="Mới học",IF(O{ex_r}="",I{ex_r},O{ex_r})+1,IF(K{ex_r}>=2,IF(O{ex_r}="",I{ex_r},O{ex_r})+7,IF(O{ex_r}="",I{ex_r},O{ex_r})+3))))'
        ws.write_formula(r, 11, srs_f, f_dt)
        if is_mobile:
            d_w_rng, d_c_rng, d_dt_ref = f"'{sh_dash}'!$C$34:$C$43", f"'{sh_dash}'!$B$34:$B$43", f"'{sh_dash}'!$D$8"
        else:
            d_w_rng, d_c_rng, d_dt_ref = f"'{sh_dash}'!$G$16:$G$25", f"'{sh_dash}'!$F$16:$F$25", f"'{sh_dash}'!$G$8"
        # 2-Way live status synced straight to Dashboard checkboxes (works LIVE even without VBA!)
        st_f = f'=IF(C{ex_r}="","",IF(COUNTIFS({d_w_rng},C{ex_r},{d_c_rng},TRUE)>0,"★ Đã thuộc",IF(COUNTIFS({d_w_rng},C{ex_r},{d_c_rng},FALSE)>0,"✎ Chưa ôn",IF(J{ex_r}="Thuộc lòng","★ Đã thuộc",IF(L{ex_r}<={d_dt_ref},"🔔 Cần ôn hôm nay","⏳ Chưa ôn")))))'
        ws.write_formula(r, 12, st_f, f_ctr)
        rk_f = f'=IF(AND(C{ex_r}<>"",L{ex_r}<={d_dt_ref},J{ex_r}<>"Thuộc lòng"),COUNTIFS($L$8:L{ex_r},"<="&{d_dt_ref},$C$8:C{ex_r},"<>",$J$8:J{ex_r},"<>Thuộc lòng"),"")'
        ws.write_formula(r, 13, rk_f, f_ctr)
        ws.write_blank(r, 14, None, fmt["calc_date"])
        # Dynamic unmastered pool order: Đang ôn FIRST (row 8..250), then Mới học (1008..1250)!
        po_f = f'=IF(OR(C{ex_r}="",J{ex_r}="Thuộc lòng"),"",IF(J{ex_r}="Đang ôn",ROW(),1000+ROW()))'
        pr_f = f'=IF(P{ex_r}="","",COUNTIF($P$8:$P$250,"<="&P{ex_r}))'
        ws.write_formula(r, 15, po_f, fmt["calc_cell"])
        ws.write_formula(r, 16, pr_f, fmt["calc_cell"])

    # Clean, locale-proof Data Validation Dropdowns referencing hidden lookup lists on Sheet 4!
    ws.data_validation("E8:E250", {
        "validate": "list",
        "source": f"='{SH_STATS}'!$AC$2:$AC$7",
        "input_title": "Từ loại",
        "input_message": "Danh từ • Động từ • Tính từ • Trạng từ • Cụm từ / Idiom • Giới từ / Khác",
    })
    ws.data_validation("H8:H250", {
        "validate": "list",
        "source": f"='{SH_STATS}'!$AD$2:$AD$9",
        "input_title": "Chủ đề từ vựng",
        "input_message": "IELTS Academic • Giao tiếp • Công việc • Đời sống • HSK • JLPT • TOPIK • Chuyên ngành",
    })
    ws.data_validation("J8:J250", {
        "validate": "list",
        "source": f"='{SH_STATS}'!$AE$2:$AE$4",
        "input_title": "Mức ôn (3 cấp)",
        "input_message": "Mới học (chờ ôn) • Đang ôn (ưu tiên Dashboard/Xúc Xắc) • Thuộc lòng (+14 ngày)",
    })

    if edition == "pro_macro":
        ws.conditional_format("F8:G250", {"type": "formula", "criteria": f"='{SH_STATS}'!$AB$18=TRUE", "format": fmt["cf_hide_white"]})
        ws.conditional_format("C8:D250", {"type": "formula", "criteria": f"='{SH_STATS}'!$AB$19=TRUE", "format": fmt["cf_hide_white"]})
    elif edition == "excel_universal_offline":
        ws.conditional_format("F8:G250", {"type": "formula", "criteria": "=$D$5=TRUE", "format": fmt["cf_hide_white"]})
        ws.conditional_format("C8:D250", {"type": "formula", "criteria": "=$G$5=TRUE", "format": fmt["cf_hide_white"]})
    else:
        ws.conditional_format("F8:G250", {"type": "formula", "criteria": '=$D$5="ĐANG BẬT"', "format": fmt["cf_hide_white"]})
        ws.conditional_format("C8:D250", {"type": "formula", "criteria": '=$G$5="ĐANG BẬT"', "format": fmt["cf_hide_white"]})

    ws.conditional_format("J8:J250", {"type": "cell", "criteria": "==", "value": '"Mới học"', "format": fmt["cf_new"]})
    ws.conditional_format("J8:J250", {"type": "cell", "criteria": "==", "value": '"Đang ôn"', "format": fmt["cf_review"]})
    ws.conditional_format("J8:J250", {"type": "cell", "criteria": "==", "value": '"Thuộc lòng"', "format": fmt["cf_master"]})
    ws.conditional_format("M8:M250", {"type": "text", "criteria": "containing", "value": "Cần ôn", "format": fmt["cf_due"]})
    ws.conditional_format("M8:M250", {"type": "text", "criteria": "containing", "value": "Đã thuộc", "format": fmt["cf_master"]})
    ws.conditional_format("M8:M250", {"type": "text", "criteria": "containing", "value": "Chưa ôn", "format": fmt["cf_status_todo"]})


# =============================================================================
# SHEET 4: 📊 Thống Kê Tuần & Tháng + Hidden Chart Feed & Lookup Tables (Cols N..AI)
# Dynamic Calendar Month / Year / Week Selector — reacts 100% live to 📚 Kho Từ Vựng!
# =============================================================================
def build_stats_sheet(wb, ws, theme, fmt, sh_dash, edition, is_mobile=False):
    ws.set_tab_color(theme["tertiary"])
    ws.hide_gridlines(2)
    ws.set_zoom(92 if not is_mobile else 100)

    # Notice Col G (index 6) widened to 21 (+7 chars!) so '★ Đã mở khóa' NEVER wraps onto 2 lines!
    col_w = [3, 14, 15, 14, 13, 13, 21, 15, 13, 15, 24, 3]
    for idx, w in enumerate(col_w):
        ws.set_column(idx, idx, w)
    # Hidden helper zone Cols N..AS (indices 13..44) cleanly outside user view!
    ws.set_column(13, 45, 13, None, {"hidden": True})

    paint_canvas(ws, 36, len(col_w), fmt["canvas"])

    ws.set_row(0, 10)
    ws.set_row(1, 42)
    ws.merge_range("B2:K2", f"📊 Thống Kê Tuần & Tháng — {theme['vn_name']}", fmt["sec_banner"])
    ws.set_row(2, 8)

    # ------------------------------------------------------------------
    # ROW 4 & ROW 5: DYNAMIC MONTH / YEAR / WEEK SELECTOR BAR + PILL TRAY!
    # ------------------------------------------------------------------
    ws.set_row(3, 32)
    ws.write_string("B4", "📅 Tháng:", fmt["ctrl_label"])
    ws.write_number("C4", TODAY.month, fmt["ctrl_input"])
    ws.write_string("D4", "🗓️ Năm:", fmt["ctrl_label"])
    ws.write_number("E4", TODAY.year, fmt["ctrl_input"])
    ws.write_string("F4", "🔎 Xem tuần:", fmt["ctrl_label"])
    ws.write_string("G4", "Cả tháng", fmt["ctrl_input"])
    ws.merge_range(
        "H4:K4",
        '="📌 Đang xem: Tháng "&C4&"/"&E4&" ("&G4&")  •  "&TEXT(DATE(E4,C4,1),"dd/mm/yyyy")&" → "&TEXT(EOMONTH(DATE(E4,C4,1),0),"dd/mm/yyyy")',
        fmt["tip_bar"],
    )

    ws.data_validation("C4", {"validate": "list", "source": "=$AF$12:$AF$23", "input_title": "Chọn Tháng", "input_message": "Chọn tháng 1 – 12"})
    ws.data_validation("E4", {"validate": "list", "source": "=$AF$25:$AF$30", "input_title": "Chọn Năm", "input_message": "Chọn năm 2025 – 2030"})
    ws.data_validation("G4", {"validate": "list", "source": "=$AF$5:$AF$10", "input_title": "Lọc theo Tuần", "input_message": "Xem Cả tháng hoặc soi chi tiết Tuần 1 – Tuần 5"})

    if edition == "pro_macro":
        ws.set_row(4, 34)
        ws.merge_range("B5:K5", "", fmt["pill_tray"])
    else:
        ws.set_row(4, 24)
        ws.merge_range("B5:K5", "✨ Mẹo nhỏ: Chọn Tháng, Năm hoặc Tuần ở trên để xem lại hành trình học tập chi tiết của bạn nhé!", fmt["flat_tip"])
    ws.set_row(5, 10)

    # ------------------------------------------------------------------
    # HIDDEN CHART, LOOKUP & CALENDAR HELPER ENGINE (Cols N=13 .. AI=34)
    # 100% universal Excel & Google Sheets formulas reading ONLY 📚 Kho Từ Vựng!
    # ------------------------------------------------------------------
    # Cols N..T (13..19), rows 2..31: Dashboard 30-day rolling series ending at Dashboard!$G$8
    dash_done_ref = f"'{sh_dash}'!$B$25" if is_mobile else f"'{sh_dash}'!$F$11"
    for i in range(30):
        r = 1 + i  # Excel rows 2..31
        ex_r = r + 1
        days_back = 29 - i
        dt_f = f"='{sh_dash}'!$G$8-{days_back}"
        ws.write_formula(r, 13, dt_f, fmt["calc_date"])
        ws.write_formula(r, 14, f'=TEXT(N{ex_r},"dd/mm")', fmt["calc_cell"])
        ws.write_formula(r, 15, f"=IF(N{ex_r}='{sh_dash}'!$G$8,{dash_done_ref},COUNTIFS('{SH_VOCAB}'!$I$8:$I$250,N{ex_r},'{SH_VOCAB}'!$C$8:$C$250,\"<>\"))", fmt["calc_cell"])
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

    pos_radar = [
        ("Danh từ", "Danh từ"),
        ("Động từ", "Động từ"),
        ("Tính từ", "Tính từ"),
        ("Trạng từ", "Trạng từ"),
        ("Cụm từ / Idiom", "Cụm từ*"),
    ]
    for offset, (lbl, crit) in enumerate(pos_radar):
        idx = 9 + offset
        ws.write_string(idx, 20, lbl, fmt["calc_cell"])
        ws.write_formula(idx, 21, f'=COUNTIF(\'{SH_VOCAB}\'!$E$8:$E$250,"{crit}")', fmt["calc_cell"])

    for idx, ml in enumerate(["Mới học", "Đang ôn", "Thuộc lòng"], start=16):
        ws.write_string(idx, 20, ml, fmt["calc_cell"])
        ws.write_formula(idx, 21, f"=COUNTIF('{SH_VOCAB}'!$J$8:$J$250,U{idx+1})", fmt["calc_cell"])

    # Cols W..Y (22..24): Donut/Gauge Slices + Week-vs-Week + 5-Week Retention Speed
    ws.write_string(1, 22, "Hoàn thành", fmt["calc_cell"])
    ws.write_formula(1, 23, f"=MIN(1,'{sh_dash}'!$C$21)", fmt["calc_pct"])
    ws.write_formula(1, 24, f"=MIN(1,'{sh_dash}'!$R$11)", fmt["calc_pct"])
    ws.write_string(2, 22, "Còn lại", fmt["calc_cell"])
    ws.write_formula(2, 23, "=MAX(0,1-X2)", fmt["calc_pct"])
    ws.write_formula(2, 24, "=MAX(0,1-Y2)", fmt["calc_pct"])

    ws.write_string(5, 22, "Đạt được", fmt["calc_cell"])
    ws.write_formula(5, 23, "=X2", fmt["calc_pct"])
    ws.write_string(6, 22, "Chưa đạt", fmt["calc_cell"])
    ws.write_formula(6, 23, "=X3", fmt["calc_pct"])
    ws.write_string(7, 22, "Nền", fmt["calc_cell"])
    ws.write_number(7, 23, 1.0, fmt["calc_pct"])

    for d, dn in enumerate(["T2", "T3", "T4", "T5", "T6", "T7", "CN"]):
        r = 10 + d
        ws.write_string(r, 22, dn, fmt["calc_cell"])
        ws.write_formula(r, 23, f"=P{25+d}", fmt["calc_cell"])
        ws.write_formula(r, 24, f"=P{18+d}", fmt["calc_cell"])

    # Rows 20..24 (indices 19..23): 5-Week Retention Speed (%) -> reads dynamic H13:H17!
    for w_idx in range(5):
        r = 19 + w_idx
        ws.write_string(r, 22, f"Tuần {w_idx+1}", fmt["calc_cell"])
        ws.write_formula(r, 23, f"=H{13+w_idx}", fmt["calc_pct"])

    # Cols AA..AB (26..27): Pure-ASCII VBA Unicode Config Table
    vba_cfg = [
        (1, "FX_ENABLED", True),
        (2, "THEME_ACCENT", theme["accent"]),
        (3, "THEME_ACCENT_DARK", theme["accent_dark"]),
        (4, "THEME_SOFT", theme["bg_soft"]),
        (5, "THEME_TEXT_DARK", theme["text_dark"]),
        (6, "BTN_FX_ON", "✨ FX: BẬT"),
        (7, "BTN_FX_OFF", "🔕 FX: TẮT"),
        (10, "MSG_CELEBRATE", f"🎉 CHÚC MỪNG! Đạt 100% mục tiêu hôm nay — {theme['vn_name']} đang ăn mừng!"),
        (11, "MSG_DAY_SWITCH", "📅 Đã tự động lưu & nạp ngày:"),
        (12, "MSG_FX_ON", "✨ Đã BẬT hiệu ứng hoạt ảnh ăn mừng!"),
        (13, "MSG_FX_OFF", "🔕 Đã TẮT hiệu ứng hoạt ảnh ăn mừng"),
        (15, "MSG_UNDO_OK", "↺ Đã hoàn tác thao tác gần nhất!"),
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
        (27, "LBL_REVIEWING", "Đang ôn"),
        (28, "LBL_ALL_MONTH", "Cả tháng"),
        (29, "MSG_SRS_DONE", "★ Đã ôn SRS (+1 lượt) & cập nhật lịch ôn mới!"),
        (30, "MSG_MONTH_SWITCH", "📊 Đã tự lưu & chuyển sang Tháng:"),
        (31, "SH_VOCAB_NAME", SH_VOCAB),
        (32, "MSG_DICE_FULL", "🎲 Đã rút ngẫu nhiên 10 từ cần ôn — bấm lại để đổi bộ khác!"),
        (33, "MSG_DICE_PARTIAL", "🎲 Đã giữ các từ đã thuộc & đổi mới các dòng chưa tích!"),
        (34, "MSG_PROMOTE_PRE", "🌱 Xong đợt ôn! Đã tự động đẩy"),
        (35, "MSG_PROMOTE_POST", "từ 'Mới học' sang 'Đang ôn'!"),
        (36, "CHECK_BOX_COLOR", theme["check_box"]),
    ]
    for row_1, key, val in vba_cfg:
        ws.write_string(row_1 - 1, 26, key, fmt["calc_cell"])
        if isinstance(val, bool):
            ws.write_boolean(row_1 - 1, 27, val, fmt["calc_cell"])
        else:
            ws.write_string(row_1 - 1, 27, str(val), fmt["calc_cell"])

    # Cols AC..AE (28..30): Standardized Dropdown Lookup Lists (locale-proof!)
    ws.write_string(0, 28, "POS_List", fmt["calc_cell"])
    for idx, val in enumerate(["Danh từ", "Động từ", "Tính từ", "Trạng từ", "Cụm từ / Idiom", "Giới từ / Khác"], start=1):
        ws.write_string(idx, 28, val, fmt["calc_cell"])

    ws.write_string(0, 29, "Topic_List", fmt["calc_cell"])
    for idx, val in enumerate(["IELTS Academic", "Giao tiếp", "Công việc", "Đời sống", "HSK", "JLPT", "TOPIK", "Chuyên ngành"], start=1):
        ws.write_string(idx, 29, val, fmt["calc_cell"])

    ws.write_string(0, 30, "Mastery_List", fmt["calc_cell"])
    for idx, val in enumerate(["Mới học", "Đang ôn", "Thuộc lòng"], start=1):
        ws.write_string(idx, 30, val, fmt["calc_cell"])

    # Col AF (31): Active Period Start/End (AF2:AF3) + Week Filter (AF5:AF10) + Months (AF12:AF23) + Years (AF25:AF30)
    ws.write_string(0, 31, "Period_Filter", fmt["calc_cell"])
    ws.write_formula(1, 31, '=IF($G$4="Cả tháng",DATE($E$4,$C$4,1),IFERROR(INDEX($C$13:$C$17,MATCH($G$4,$B$13:$B$17,0)),DATE($E$4,$C$4,1)))', fmt["calc_date"])
    ws.write_formula(2, 31, '=IF($G$4="Cả tháng",EOMONTH(DATE($E$4,$C$4,1),0),IFERROR(INDEX($D$13:$D$17,MATCH($G$4,$B$13:$B$17,0)),EOMONTH(DATE($E$4,$C$4,1),0)))', fmt["calc_date"])
    for idx, val in enumerate(["Cả tháng", "Tuần 1", "Tuần 2", "Tuần 3", "Tuần 4", "Tuần 5"], start=4):
        ws.write_string(idx, 31, val, fmt["calc_cell"])
    for m in range(1, 13):
        ws.write_number(10 + m, 31, m, fmt["calc_cell"])
    for idx, yr in enumerate(range(2025, 2031), start=24):
        ws.write_number(idx, 31, yr, fmt["calc_cell"])

    # Cols AG..AI (32..34), rows 2..32: Dynamic 31-day Calendar Helper for Selected Month ($C$4 / $E$4)!
    ws.write_string(0, 32, "Cal_Date", fmt["calc_cell"])
    ws.write_string(0, 33, "Cal_Words", fmt["calc_cell"])
    ws.write_string(0, 34, "Cal_Streak", fmt["calc_cell"])
    for d in range(1, 32):
        r = d  # Excel rows 2..32
        ex_r = r + 1
        ws.write_formula(r, 32, f'=IF(DAY(EOMONTH(DATE($E$4,$C$4,1),0))>={d},DATE($E$4,$C$4,{d}),"")', fmt["calc_date"])
        ws.write_formula(r, 33, f'=IF(AG{ex_r}="",0,IF(AG{ex_r}=\'{sh_dash}\'!$G$8,{dash_done_ref},COUNTIFS(\'{SH_VOCAB}\'!$I$8:$I$250,AG{ex_r},\'{SH_VOCAB}\'!$C$8:$C$250,"<>")))', fmt["calc_cell"])
        if d == 1:
            ws.write_formula(r, 34, f"=IF(AH{ex_r}>0,1,0)", fmt["calc_cell"])
        else:
            ws.write_formula(r, 34, f"=IF(AH{ex_r}>0,AI{ex_r-1}+1,0)", fmt["calc_cell"])

    # Col AJ (35), rows 2..41: Dynamic Unmastered Dropdown Pool (Đang ôn FIRST, then Mới học — ZERO extra tabs!)
    ws.write_string(0, 35, "Unmastered_Pool", fmt["calc_cell"])
    for idx in range(1, 41):
        ws.write_formula(idx, 35, f'=IFERROR(INDEX(\'{SH_VOCAB}\'!$C$8:$C$250,MATCH({idx},\'{SH_VOCAB}\'!$Q$8:$Q$250,0)),"")', fmt["calc_cell"])

    # Cols AK..AM (36..38), rows 2..7: Topic Mastery Breakdown (Theme 16 Stacked Bar)
    ws.write_string(0, 36, "Topic_Mastered", fmt["calc_cell"])
    ws.write_string(0, 37, "Topic_Review", fmt["calc_cell"])
    ws.write_string(0, 38, "Topic_New", fmt["calc_cell"])
    for idx in range(1, 7):
        ex_r = idx + 1
        ws.write_formula(idx, 36, f'=COUNTIFS(\'{SH_VOCAB}\'!$H$8:$H$250,$U{ex_r},\'{SH_VOCAB}\'!$J$8:$J$250,"Thuộc lòng")', fmt["calc_cell"])
        ws.write_formula(idx, 37, f'=COUNTIFS(\'{SH_VOCAB}\'!$H$8:$H$250,$U{ex_r},\'{SH_VOCAB}\'!$J$8:$J$250,"Đang ôn")', fmt["calc_cell"])
        ws.write_formula(idx, 38, f'=COUNTIFS(\'{SH_VOCAB}\'!$H$8:$H$250,$U{ex_r},\'{SH_VOCAB}\'!$J$8:$J$250,"Mới học")', fmt["calc_cell"])

    # Col AN (39), rows 2..4: Daily Completion Radial Gauge (Theme 17 — live reactive to today's checkboxes!)
    ws.write_string(0, 39, "Daily_Gauge", fmt["calc_cell"])
    ws.write_formula(1, 39, "=X2", fmt["calc_pct"])
    ws.write_formula(2, 39, "=X3", fmt["calc_pct"])
    ws.write_number(3, 39, 1.0, fmt["calc_pct"])

    # Cols AO..AP (40..41), rows 2..31: 30-Day Cumulative Mastered vs Learning (Theme 18 Stacked Area — synced live via Col M!)
    ws.write_string(0, 40, "Cum_Mastered", fmt["calc_cell"])
    ws.write_string(0, 41, "Cum_Learning", fmt["calc_cell"])
    for i in range(30):
        r = 1 + i
        ex_r = r + 1
        ws.write_formula(r, 40, f'=COUNTIFS(\'{SH_VOCAB}\'!$I$8:$I$250,"<="&N{ex_r},\'{SH_VOCAB}\'!$M$8:$M$250,"★ Đã thuộc")', fmt["calc_cell"])
        ws.write_formula(r, 41, f'=COUNTIFS(\'{SH_VOCAB}\'!$I$8:$I$250,"<="&N{ex_r},\'{SH_VOCAB}\'!$M$8:$M$250,"<>★ Đã thuộc",\'{SH_VOCAB}\'!$C$8:$C$250,"<>")', fmt["calc_cell"])

    # Cols AQ..AS (42..44), rows 13..17: 5-Week Mastery Split (Theme 20 100% Stacked Column)
    ws.write_string(0, 42, "Wk_New", fmt["calc_cell"])
    ws.write_string(0, 43, "Wk_Rev", fmt["calc_cell"])
    ws.write_string(0, 44, "Wk_Mas", fmt["calc_cell"])
    for w_idx in range(5):
        r = 12 + w_idx
        ex_r = r + 1
        ws.write_formula(r, 42, f'=IF($C{ex_r}="",0,COUNTIFS(\'{SH_VOCAB}\'!$I$8:$I$250,">="&$C{ex_r},\'{SH_VOCAB}\'!$I$8:$I$250,"<="&$D{ex_r},\'{SH_VOCAB}\'!$J$8:$J$250,"Mới học"))', fmt["calc_cell"])
        ws.write_formula(r, 43, f'=IF($C{ex_r}="",0,COUNTIFS(\'{SH_VOCAB}\'!$I$8:$I$250,">="&$C{ex_r},\'{SH_VOCAB}\'!$I$8:$I$250,"<="&$D{ex_r},\'{SH_VOCAB}\'!$J$8:$J$250,"Đang ôn"))', fmt["calc_cell"])
        ws.write_formula(r, 44, f'=IF($C{ex_r}="",0,COUNTIFS(\'{SH_VOCAB}\'!$I$8:$I$250,">="&$C{ex_r},\'{SH_VOCAB}\'!$I$8:$I$250,"<="&$D{ex_r},\'{SH_VOCAB}\'!$J$8:$J$250,"Thuộc lòng"))', fmt["calc_cell"])

    # ------------------------------------------------------------------
    # VISIBLE MONTHLY/WEEKLY SUMMARY KPIS (Rows 7..9 -> values at Row 8!)
    # ------------------------------------------------------------------
    ws.set_row(6, 24)
    ws.set_row(7, 36)
    ws.set_row(8, 20)
    kpis = [
        ("B", "C", "TỔNG TỪ HỌC TRONG KỲ", '=IF($AF$2="",0,SUMIFS($AH$2:$AH$32,$AG$2:$AG$32,">="&$AF$2,$AG$2:$AG$32,"<="&$AF$3))', fmt["kpi_val"], '="Tháng "&$C$4&"/"&$E$4&" ("&$G$4&")"'),
        ("D", "E", "TỔNG LƯỢT ÔN TẬP", f'=IF($AF$2="",0,SUMIFS(\'{SH_VOCAB}\'!$K$8:$K$250,\'{SH_VOCAB}\'!$I$8:$I$250,">="&$AF$2,\'{SH_VOCAB}\'!$I$8:$I$250,"<="&$AF$3))', fmt["kpi_val"], "lượt ôn trong kỳ đang xem"),
        ("F", "G", "HOÀN THÀNH KỲ NÀY", '=IF($G$4="Cả tháng",IFERROR(SUM(E13:E17)/SUM(G13:G17),0),IFERROR(INDEX(H13:H17,MATCH($G$4,B13:B17,0)),0))', fmt["kpi_pct"], "so với mục tiêu kỳ đang xem"),
        ("H", "I", "STREAK CAO NHẤT THÁNG", "=MAX(AI2:AI32)", fmt["kpi_val"], "ngày liên tiếp trong tháng"),
        ("J", "K", "TỪ ĐÃ THUỘC LÒNG", f'=IF($AF$2="",0,COUNTIFS(\'{SH_VOCAB}\'!$I$8:$I$250,">="&$AF$2,\'{SH_VOCAB}\'!$I$8:$I$250,"<="&$AF$3,\'{SH_VOCAB}\'!$M$8:$M$250,"★ Đã thuộc"))', fmt["kpi_val"], "từ đạt mốc Thuộc lòng"),
    ]
    for c1, c2, lbl, form, vfmt, sub in kpis:
        ws.merge_range(f"{c1}7:{c2}7", lbl, fmt["kpi_label"])
        ws.merge_range(f"{c1}8:{c2}8", form, vfmt)
        if isinstance(sub, str) and sub.startswith("="):
            ws.merge_range(f"{c1}9:{c2}9", sub, fmt["kpi_sub"])
        else:
            ws.merge_range(f"{c1}9:{c2}9", sub, fmt["kpi_sub"])

    # ------------------------------------------------------------------
    # DYNAMIC 5-WEEK CALENDAR TABLE (Rows 11..17 — exact calendar weeks of C4/E4!)
    # ------------------------------------------------------------------
    ws.set_row(9, 10)
    ws.set_row(10, 32)
    ws.merge_range("B11:K11", '="📅 Chi Tiết 5 Tuần Tháng "&$C$4&"/"&$E$4&" & Xếp Hạng Chăm Chỉ (Rank S / A / B / C)"', fmt["card_title"])

    ws.set_row(11, 36)
    w_hdrs = [
        "Tuần", "Từ ngày", "Đến ngày", "Từ mới", "Lượt ôn",
        "Mục tiêu", "% Hoàn thành", "Ngày học", "Xếp hạng", "Nhận xét",
    ]
    for idx, h in enumerate(w_hdrs):
        ws.write(11, 1 + idx, h, fmt["tbl_hdr"])

    cal_weeks = [
        ("Tuần 1", 1, 7),
        ("Tuần 2", 8, 14),
        ("Tuần 3", 15, 21),
        ("Tuần 4", 22, 28),
        ("Tuần 5", 29, 31),
    ]
    for i, (wname, d1, d2) in enumerate(cal_weeks):
        r = 12 + i  # Excel rows 13..17
        ex_r = r + 1
        ws.set_row(r, 28)
        ws.write_string(r, 1, wname, fmt["tbl_word"])
        if d1 <= 28:
            ws.write_formula(r, 2, f"=DATE($E$4,$C$4,{d1})", fmt["tbl_date"])
            ws.write_formula(r, 3, f"=MIN(DATE($E$4,$C$4,{d2}),EOMONTH(DATE($E$4,$C$4,1),0))", fmt["tbl_date"])
        else:
            # Week 5 safely returns "" for 28-day February!
            ws.write_formula(r, 2, '=IF(DAY(EOMONTH(DATE($E$4,$C$4,1),0))>=29,DATE($E$4,$C$4,29),"")', fmt["tbl_date"])
            ws.write_formula(r, 3, '=IF(DAY(EOMONTH(DATE($E$4,$C$4,1),0))>=29,EOMONTH(DATE($E$4,$C$4,1),0),"")', fmt["tbl_date"])
        ws.write_formula(r, 4, f'=IF(C{ex_r}="",0,SUMIFS($AH$2:$AH$32,$AG$2:$AG$32,">="&C{ex_r},$AG$2:$AG$32,"<="&D{ex_r}))', fmt["tbl_center"])
        ws.write_formula(r, 5, f'=IF(C{ex_r}="",0,SUMIFS(\'{SH_VOCAB}\'!$K$8:$K$250,\'{SH_VOCAB}\'!$I$8:$I$250,">="&C{ex_r},\'{SH_VOCAB}\'!$I$8:$I$250,"<="&D{ex_r}))', fmt["tbl_center"])
        ws.write_formula(r, 6, f'=IF(C{ex_r}="",0,MAX(1,ROUND((D{ex_r}-C{ex_r}+1)/7*\'{sh_dash}\'!$J$8,0)))', fmt["tbl_center"])
        ws.write_formula(r, 7, f'=IF(G{ex_r}>0,E{ex_r}/G{ex_r},0)', fmt["tbl_pct"])
        ws.write_formula(r, 8, f'=IF(C{ex_r}="",0,COUNTIFS($AG$2:$AG$32,">="&C{ex_r},$AG$2:$AG$32,"<="&D{ex_r},$AH$2:$AH$32,">0"))', fmt["tbl_center"])
        ws.write_formula(r, 9, f'=IF(C{ex_r}="","—",IF(H{ex_r}>=0.95,"⭐ Rank S",IF(H{ex_r}>=0.8,"🏅 Rank A",IF(H{ex_r}>=0.6,"✨ Rank B","🌱 Rank C"))))', fmt["tbl_center"])
        ws.write_formula(r, 10, f'=IF(C{ex_r}="","Tháng này có 28 ngày",IF(H{ex_r}>=0.95,"Xuất sắc tuyệt đối!",IF(H{ex_r}>=0.8,"Phong độ rất ổn định!",IF(H{ex_r}>=0.6,"Khá tốt, tăng tốc nhé!","Khởi động nhẹ nhàng"))))', fmt["tbl_cell"])

    ws.conditional_format("B13:K17", {"type": "formula", "criteria": "=$B13=$G$4", "format": fmt["cf_week_hl"]})
    ws.conditional_format("J13:J17", {"type": "text", "criteria": "containing", "value": "Rank S", "format": fmt["cf_rank_s"]})
    ws.conditional_format("J13:J17", {"type": "text", "criteria": "containing", "value": "Rank A", "format": fmt["cf_rank_a"]})
    ws.conditional_format("J13:J17", {"type": "text", "criteria": "containing", "value": "Rank B", "format": fmt["cf_rank_b"]})
    ws.conditional_format("J13:J17", {"type": "text", "criteria": "containing", "value": "Rank C", "format": fmt["cf_rank_c"]})

    # Unlockable Badges (Cols B..G — Col G width 21 so '★ Đã mở khóa' sits cleanly on 1 SINGLE LINE!)
    ws.set_row(17, 12)
    ws.set_row(18, 32)
    ws.merge_range("B19:G19", "🏆 Huy Hiệu Mở Khóa (Tự Động Theo Tháng)", fmt["card_title"])
    ws.merge_range("I19:K19", "📈 Tiến Độ 5 Tuần Trong Tháng", fmt["card_title"])

    ws.set_row(19, 32)
    ws.merge_range("B20:C20", "Huy hiệu", fmt["tbl_hdr"])
    ws.merge_range("D20:E20", "Điều kiện mở khóa", fmt["tbl_hdr"])
    ws.write("F20", "Tiến độ", fmt["tbl_hdr"])
    ws.write("G20", "Trạng thái", fmt["tbl_hdr"])

    badges = [
        ("🌱 Mầm Non Chăm Chỉ", "Tích lũy >= 15 từ mới trong tháng đang xem", "=SUM(E13:E17)", 15),
        ("💧 Chuỗi 7 Ngày Bền Bỉ", "Đạt Streak >= 7 ngày liên tiếp trong tháng", "=MAX(AI2:AI32)", 7),
        ("📚 Thủ Khoa Từ Vựng", "Lưu trữ >= 35 từ trong Kho Từ Vựng", f"=COUNTA('{SH_VOCAB}'!C8:C250)", 35),
        ("🎯 Kỷ Luật Thép", "Đạt >= 20 từ ở mốc Thuộc lòng", f'=COUNTIF(\'{SH_VOCAB}\'!J8:J250,"Thuộc lòng")', 20),
        ("🧠 Bậc Thầy Trí Nhớ", "Hoàn thành >= 30 lượt ôn tập trong tháng", "=SUM(F13:F17)", 30),
        ("👑 Nhà Vô Địch Tuần S", "Đạt ít nhất 1 tuần xếp hạng Rank S", '=COUNTIF(J13:J17,"*Rank S*")', 1),
    ]
    for idx, (bname, bdesc, val_f, req) in enumerate(badges):
        r = 20 + idx  # Excel rows 21..26
        ex_r = r + 1
        ws.set_row(r, 30)
        ws.merge_range(r, 1, r, 2, bname, fmt["tbl_word"])
        ws.merge_range(r, 3, r, 4, bdesc, fmt["tbl_cell"])
        ws.write_formula(r, 5, val_f, fmt["tbl_center"])
        ws.write_formula(r, 6, f'=IF(F{ex_r}>={req},"★ Đã mở khóa","🔒 Chưa mở")', fmt["tbl_center"])

    ws.conditional_format("G21:G26", {"type": "text", "criteria": "containing", "value": "Đã mở", "format": fmt["cf_unlocked"]})
    ws.conditional_format("G21:G26", {"type": "text", "criteria": "containing", "value": "Chưa mở", "format": fmt["cf_locked"]})

    ws.set_row(26, 10)
    ws.set_row(27, 32)
    ws.merge_range("B28:G28", "🎖️ Thang Xếp Hạng Chăm Chỉ", fmt["card_title"])
    ws.set_row(28, 46)
    ws.merge_range(
        "B29:G29",
        "⭐ Rank S: ≥ 95% (Xuất sắc)   •   🏅 Rank A: 80% – 94% (Ổn định)\n"
        "✨ Rank B: 60% – 79% (Khá tốt)   •   🌱 Rank C: < 60% (Khởi động)",
        fmt["rank_legend"],
    )

    ch = wb.add_chart({"type": "column"})
    ch.show_hidden_data()
    ch.add_series({
        "name": "Từ mới",
        "categories": [SH_STATS, 12, 1, 16, 1],
        "values": [SH_STATS, 12, 4, 16, 4],
        "fill": {"color": theme["accent"]},
        "border": {"none": True},
    })
    ch.add_series({
        "name": "Lượt ôn tập",
        "categories": [SH_STATS, 12, 1, 16, 1],
        "values": [SH_STATS, 12, 5, 16, 5],
        "fill": {"color": theme["secondary"]},
        "border": {"none": True},
    })
    ch.set_title({"name": "Từ mới & Lượt ôn 5 tuần", "name_font": {"name": FONT_HEADING, "size": 12, "bold": True, "color": theme["text_dark"]}})
    ch.set_chartarea({"fill": {"color": "#FFFFFF"}, "border": {"color": theme["border"], "width": 1.25}})
    ch.set_plotarea({"fill": {"color": theme["card_cream"]}, "border": {"none": True}})
    ch.set_legend({"position": "bottom", "font": {"name": FONT_BODY, "size": 9, "color": theme["text_dark"]}})
    ch.set_x_axis({"num_font": {"name": FONT_BODY, "size": 9, "color": theme["text_dark"]}})
    ch.set_y_axis({"num_font": {"name": FONT_BODY, "size": 9, "color": theme["text_dark"]}, "major_gridlines": {"visible": True, "line": {"color": "#EFEFEF"}}})
    ws.insert_chart("I20", ch, {"x_offset": 4, "y_offset": 4, "x_scale": 0.78, "y_scale": 1.06})


# =============================================================================
# UNIQUE 3-CHART BUILDERS READING HIDDEN COLS N..Y OF 📊 Thống Kê Tuần & Tháng
# =============================================================================
def style_chart_common(chart, theme, title_txt):
    chart.show_hidden_data()
    chart.set_title({
        "name": title_txt,
        "name_font": {"name": FONT_HEADING, "size": 12, "bold": True, "color": theme["text_dark"]},
    })
    chart.set_chartarea({"fill": {"color": "#FFFFFF"}, "border": {"color": theme["border"], "width": 1.5}})
    chart.set_plotarea({"fill": {"color": theme["card_cream"]}, "border": {"none": True}})
    chart.set_legend({"position": "bottom", "font": {"name": FONT_BODY, "size": 8.5, "color": theme["text_dark"]}})


def create_theme_charts(wb, theme, use_calc_buf=False):
    """3 signature charts per theme reading live from SH_STATS (or _Calc display buffer on ProMacro!)."""
    prof = theme["chart_profile"]
    accent = theme["accent"]
    sec = theme["secondary"]
    ter = theme["tertiary"]
    soft = theme["accent_light"]
    dark = theme["text_dark"]

    donut_cats = [SH_CALC, 1, 0, 2, 0] if use_calc_buf else [SH_STATS, 1, 22, 2, 22]
    donut_vals = [SH_CALC, 1, 1, 2, 1] if use_calc_buf else [SH_STATS, 1, 23, 2, 23]
    month_vals = [SH_CALC, 1, 3, 2, 3] if use_calc_buf else [SH_STATS, 1, 24, 2, 24]
    gauge_cats = [SH_CALC, 4, 0, 6, 0] if use_calc_buf else [SH_STATS, 5, 22, 7, 22]
    gauge_vals = [SH_CALC, 4, 1, 6, 1] if use_calc_buf else [SH_STATS, 5, 23, 7, 23]
    aurora_g_v = [SH_CALC, 4, 1, 6, 1] if use_calc_buf else [SH_STATS, 1, 39, 3, 39]
    cum30_vals = [SH_CALC, 1, 6, 30, 6] if use_calc_buf else [SH_STATS, 1, 17, 30, 17]
    d14_vals = [SH_CALC, 17, 5, 30, 5] if use_calc_buf else [SH_STATS, 17, 15, 30, 15]
    d7_vals = [SH_CALC, 24, 5, 30, 5] if use_calc_buf else [SH_STATS, 24, 15, 30, 15]
    wk5_pct = [SH_CALC, 1, 8, 5, 8] if use_calc_buf else [SH_STATS, 19, 23, 23, 23]
    wk5_new = [SH_CALC, 1, 7, 5, 7] if use_calc_buf else [SH_STATS, 12, 4, 16, 4]
    m_new_v = [SH_CALC, 1, 9, 1, 9] if use_calc_buf else [SH_STATS, 16, 21, 16, 21]
    m_rev_v = [SH_CALC, 2, 9, 2, 9] if use_calc_buf else [SH_STATS, 17, 21, 17, 21]
    m_mas_v = [SH_CALC, 3, 9, 3, 9] if use_calc_buf else [SH_STATS, 18, 21, 18, 21]
    cum_m_vals = [SH_CALC, 1, 10, 30, 10] if use_calc_buf else [SH_STATS, 1, 40, 30, 40]
    cum_l_vals = [SH_CALC, 1, 11, 30, 11] if use_calc_buf else [SH_STATS, 1, 41, 30, 41]
    wk_m_new = [SH_CALC, 1, 12, 5, 12] if use_calc_buf else [SH_STATS, 12, 42, 16, 42]
    wk_m_rev = [SH_CALC, 1, 13, 5, 13] if use_calc_buf else [SH_STATS, 12, 43, 16, 43]
    wk_m_mas = [SH_CALC, 1, 14, 5, 14] if use_calc_buf else [SH_STATS, 12, 44, 16, 44]
    this_wk_v = [SH_CALC, 24, 5, 30, 5] if use_calc_buf else [SH_STATS, 10, 23, 16, 23]

    if prof == "calico":
        c1 = wb.add_chart({"type": "doughnut"})
        c1.set_hole_size(64)
        c1.add_series({
            "name": "Mục tiêu ngày",
            "categories": donut_cats,
            "values": donut_vals,
            "points": [{"fill": {"color": accent}}, {"fill": {"color": soft}}],
        })
        style_chart_common(c1, theme, "🌸 Tỷ lệ hoàn thành ngày")

        c2 = wb.add_chart({"type": "area"})
        c2.add_series({
            "name": "Tổng từ tích lũy 30 ngày",
            "categories": [SH_STATS, 1, 14, 30, 14],
            "values": cum30_vals,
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
            "name": "Tiến độ hôm nay",
            "categories": gauge_cats,
            "values": gauge_vals,
            "points": [
                {"fill": {"color": accent}},
                {"fill": {"color": soft}},
                {"fill": {"none": True}, "border": {"none": True}},
            ],
        })
        style_chart_common(c1, theme, "🍵 Radial Gauge — Tiến độ hôm nay")
        c1.set_legend({"none": True})

        c2 = wb.add_chart({"type": "column", "subtype": "stacked"})
        c2.add_series({
            "name": "Từ mới",
            "categories": [SH_STATS, 17, 14, 30, 14],
            "values": d14_vals,
            "fill": {"color": accent},
            "border": {"none": True},
        })
        c2.add_series({
            "name": "Lượt ôn tập",
            "categories": [SH_STATS, 17, 14, 30, 14],
            "values": [SH_STATS, 17, 16, 30, 16],
            "fill": {"color": sec},
            "border": {"none": True},
        })
        style_chart_common(c2, theme, "🌿 Từ mới vs Lượt ôn tập (14 ngày)")
        c2.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}})
        c2.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#E6EFE7"}}})

        c3 = wb.add_chart({"type": "column"})
        c3.add_series({
            "name": "7 ngày qua",
            "categories": [SH_STATS, 24, 14, 30, 14],
            "values": d7_vals,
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
            "categories": donut_cats,
            "values": donut_vals,
            "points": [{"fill": {"color": accent}}, {"fill": {"color": soft}}],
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
            "values": wk5_pct,
            "line": {"color": accent, "width": 2.6},
            "marker": {"type": "circle", "size": 7, "fill": {"color": ter}, "border": {"color": accent}},
            "smooth": True,
            "data_labels": {"value": True, "position": "above", "num_format": "0%", "font": {"name": FONT_BODY, "size": 8.5, "bold": True, "color": dark}},
        })
        style_chart_common(c3, theme, "🌌 Tốc độ hoàn thành 5 tuần")
        c3.set_legend({"none": True})
        c3.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8.5, "color": dark}})
        c3.set_y_axis({"min": 0, "num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "num_format": "0%", "major_gridlines": {"visible": True, "line": {"color": "#ECE6F7"}}})
        return [c1, c2, c3]

    if prof == "munchkin":
        c1 = wb.add_chart({"type": "doughnut"})
        c1.set_hole_size(60)
        c1.add_series({
            "name": "Mục tiêu ngày",
            "categories": donut_cats,
            "values": donut_vals,
            "points": [{"fill": {"color": accent}}, {"fill": {"color": soft}}],
        })
        style_chart_common(c1, theme, "🍯 Hoàn thành mục tiêu ngày")

        c2 = wb.add_chart({"type": "column"})
        c2.add_series({
            "name": "Từ học/ngày",
            "categories": [SH_STATS, 17, 14, 30, 14],
            "values": d14_vals,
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
            "values": m_new_v,
            "fill": {"color": ter},
            "data_labels": {"value": True, "font": {"name": FONT_BODY, "size": 9.5, "bold": True, "color": "#FFFFFF"}},
        })
        c3.add_series({
            "name": "Đang ôn",
            "categories": [SH_STATS, 16, 20, 16, 20],
            "values": m_rev_v,
            "fill": {"color": sec},
            "data_labels": {"value": True, "font": {"name": FONT_BODY, "size": 9.5, "bold": True, "color": dark}},
        })
        c3.add_series({
            "name": "Thuộc lòng",
            "categories": [SH_STATS, 16, 20, 16, 20],
            "values": m_mas_v,
            "fill": {"color": accent},
            "data_labels": {"value": True, "font": {"name": FONT_BODY, "size": 9.5, "bold": True, "color": "#FFFFFF"}},
        })
        style_chart_common(c3, theme, "🧡 100% Stacked Bar — Mức độ thuộc")
        c3.set_y_axis({"visible": False})
        c3.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}})
        return [c1, c2, c3]

    if prof == "caramel":
        c1 = wb.add_chart({"type": "doughnut"})
        c1.set_hole_size(64)
        c1.add_series({
            "name": "Mục tiêu ngày",
            "categories": donut_cats,
            "values": donut_vals,
            "points": [{"fill": {"color": accent}}, {"fill": {"color": soft}}],
        })
        style_chart_common(c1, theme, "🧸 Hoàn thành mục tiêu ngày")

        c2 = wb.add_chart({"type": "line"})
        c2.add_series({
            "name": "Tổng từ tích lũy",
            "categories": [SH_STATS, 1, 14, 30, 14],
            "values": cum30_vals,
            "line": {"color": accent, "width": 2.4},
            "marker": {"type": "circle", "size": 5, "fill": {"color": sec}, "border": {"color": accent}},
        })
        style_chart_common(c2, theme, "☕ Nhịp tích lũy 30 ngày (Markers)")
        c2.set_legend({"none": True})
        c2.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "interval_unit": 5})
        c2.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#EFE5DC"}}})

        c3 = wb.add_chart({"type": "bar", "subtype": "stacked"})
        c3.add_series({
            "name": "Thuộc lòng",
            "categories": [SH_STATS, 1, 20, 6, 20],
            "values": [SH_STATS, 1, 36, 6, 36],
            "fill": {"color": accent},
            "border": {"none": True},
        })
        c3.add_series({
            "name": "Đang ôn",
            "categories": [SH_STATS, 1, 20, 6, 20],
            "values": [SH_STATS, 1, 37, 6, 37],
            "fill": {"color": sec},
            "border": {"none": True},
        })
        c3.add_series({
            "name": "Mới học",
            "categories": [SH_STATS, 1, 20, 6, 20],
            "values": [SH_STATS, 1, 38, 6, 38],
            "fill": {"color": ter},
            "border": {"none": True},
        })
        style_chart_common(c3, theme, "🥐 Tiến độ từng chủ đề")
        c3.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#EFE5DC"}}})
        c3.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8.5, "color": dark}})
        return [c1, c2, c3]

    if prof == "aurora":
        c1 = wb.add_chart({"type": "doughnut"})
        c1.set_hole_size(62)
        c1.set_rotation(270)
        c1.add_series({
            "name": "Tiến độ hôm nay",
            "categories": gauge_cats,
            "values": aurora_g_v,
            "points": [
                {"fill": {"color": accent}},
                {"fill": {"color": soft}},
                {"fill": {"none": True}, "border": {"none": True}},
            ],
        })
        style_chart_common(c1, theme, "🌌 Radial Gauge — Tiến độ hôm nay")
        c1.set_legend({"none": True})

        c2 = wb.add_chart({"type": "column", "subtype": "clustered"})
        c2.add_series({
            "name": "Từ mới",
            "categories": [SH_STATS, 17, 14, 30, 14],
            "values": d14_vals,
            "fill": {"color": accent},
            "border": {"none": True},
        })
        c2.add_series({
            "name": "Mục tiêu/ngày",
            "categories": [SH_STATS, 17, 14, 30, 14],
            "values": [SH_STATS, 17, 19, 30, 19],
            "fill": {"color": sec},
            "border": {"none": True},
        })
        style_chart_common(c2, theme, "❄️ Từ mới vs Mục tiêu ngày (14 ngày)")
        c2.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}})
        c2.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#E2EFF2"}}})

        c3 = wb.add_chart({"type": "bar"})
        c3.add_series({
            "name": "Số từ",
            "categories": [SH_STATS, 9, 20, 13, 20],
            "values": [SH_STATS, 9, 21, 13, 21],
            "fill": {"color": ter},
            "border": {"none": True},
            "data_labels": {"value": True, "font": {"name": FONT_BODY, "size": 8.5, "bold": True, "color": dark}},
        })
        style_chart_common(c3, theme, "💎 Phân bố theo Từ loại")
        c3.set_legend({"none": True})
        c3.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#E2EFF2"}}})
        c3.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8.5, "color": dark}})
        return [c1, c2, c3]

    if prof == "bunny":
        c1 = wb.add_chart({"type": "doughnut"})
        c1.set_hole_size(64)
        c1.add_series({
            "name": "Mục tiêu ngày",
            "categories": donut_cats,
            "values": donut_vals,
            "points": [{"fill": {"color": accent}}, {"fill": {"color": soft}}],
        })
        style_chart_common(c1, theme, "🌸 Hoàn thành mục tiêu ngày")

        c2 = wb.add_chart({"type": "area", "subtype": "stacked"})
        c2.add_series({
            "name": "Đã thuộc lòng",
            "categories": [SH_STATS, 1, 14, 30, 14],
            "values": cum_m_vals,
            "fill": {"color": accent},
            "border": {"color": accent, "width": 1.6},
        })
        c2.add_series({
            "name": "Đang ôn & Mới học",
            "categories": [SH_STATS, 1, 14, 30, 14],
            "values": cum_l_vals,
            "fill": {"color": sec},
            "border": {"color": sec, "width": 1.6},
        })
        style_chart_common(c2, theme, "🍀 Tích lũy: Thuộc lòng vs Đang học")
        c2.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "interval_unit": 5})
        c2.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#F5EAE4"}}})

        c3 = wb.add_chart({"type": "column"})
        c3.add_series({
            "name": "7 ngày qua",
            "categories": [SH_STATS, 24, 14, 30, 14],
            "values": d7_vals,
            "fill": {"color": ter},
            "border": {"none": True},
            "gap": 110,
            "data_labels": {"value": True, "font": {"name": FONT_BODY, "size": 8.5, "bold": True, "color": dark}},
        })
        style_chart_common(c3, theme, "✨ Sparkline Column — 7 ngày qua")
        c3.set_legend({"none": True})
        c3.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8.5, "color": dark}})
        c3.set_y_axis({"visible": False, "major_gridlines": {"visible": False}})
        return [c1, c2, c3]

    if prof == "penguin":
        c1 = wb.add_chart({"type": "doughnut"})
        c1.set_hole_size(66)
        c1.add_series({
            "name": "Mục tiêu ngày",
            "categories": donut_cats,
            "values": donut_vals,
            "points": [{"fill": {"color": accent}}, {"fill": {"color": soft}}],
        })
        style_chart_common(c1, theme, "🌠 Tỷ lệ hoàn thành ngày")

        c2 = wb.add_chart({"type": "column"})
        c2.add_series({
            "name": "Từ mới trong tuần",
            "categories": [SH_STATS, 12, 1, 16, 1],
            "values": wk5_new,
            "fill": {"color": sec},
            "border": {"none": True},
        })
        line_p = wb.add_chart({"type": "line"})
        line_p.add_series({
            "name": "Mục tiêu tuần",
            "categories": [SH_STATS, 12, 1, 16, 1],
            "values": [SH_STATS, 12, 6, 16, 6],
            "line": {"color": accent, "width": 2.4, "dash_type": "dash"},
            "marker": {"type": "circle", "size": 5, "fill": {"color": accent}},
        })
        c2.combine(line_p)
        style_chart_common(c2, theme, "🐧 5 Tuần Thực Học vs Đường KPI")
        c2.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8.5, "color": dark}})
        c2.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#E3EEF8"}}})

        c3 = wb.add_chart({"type": "radar", "subtype": "filled"})
        c3.add_series({
            "name": "5 chủ đề học",
            "categories": [SH_STATS, 1, 20, 5, 20],
            "values": [SH_STATS, 1, 21, 5, 21],
            "fill": {"color": soft, "transparency": 25},
            "border": {"color": accent, "width": 2.2},
        })
        style_chart_common(c3, theme, "🎵 Radar 5 Chủ Đề Học")
        c3.set_legend({"none": True})
        return [c1, c2, c3]

    if prof == "seal":
        c1 = wb.add_chart({"type": "doughnut"})
        c1.set_hole_size(48)
        c1.add_series({
            "name": "Mục tiêu Ngày",
            "categories": donut_cats,
            "values": donut_vals,
            "points": [{"fill": {"color": accent}}, {"fill": {"color": soft}}],
        })
        c1.add_series({
            "name": "Mục tiêu Tháng",
            "categories": donut_cats,
            "values": month_vals,
            "points": [{"fill": {"color": sec}}, {"fill": {"color": "#E6F2F2"}}],
        })
        style_chart_common(c1, theme, "🐚 Dual Donut — Ngày & Tháng")

        c2 = wb.add_chart({"type": "column", "subtype": "percent_stacked"})
        c2.add_series({
            "name": "Mới học",
            "categories": [SH_STATS, 12, 1, 16, 1],
            "values": wk_m_new,
            "fill": {"color": ter},
            "border": {"none": True},
        })
        c2.add_series({
            "name": "Đang ôn",
            "categories": [SH_STATS, 12, 1, 16, 1],
            "values": wk_m_rev,
            "fill": {"color": sec},
            "border": {"none": True},
        })
        c2.add_series({
            "name": "Thuộc lòng",
            "categories": [SH_STATS, 12, 1, 16, 1],
            "values": wk_m_mas,
            "fill": {"color": accent},
            "border": {"none": True},
        })
        style_chart_common(c2, theme, "🫧 Mức độ nhớ theo 5 tuần (100%)")
        c2.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8.5, "color": dark}})
        c2.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#E2EFF3"}}})

        c3 = wb.add_chart({"type": "line"})
        c3.add_series({
            "name": "Tổng từ tích lũy",
            "categories": [SH_STATS, 1, 14, 30, 14],
            "values": cum30_vals,
            "line": {"color": accent, "width": 2.6},
            "marker": {"type": "circle", "size": 4, "fill": {"color": sec}, "border": {"color": accent}},
            "smooth": True,
        })
        style_chart_common(c3, theme, "🌊 Đường cong tích lũy từ 30 ngày")
        c3.set_legend({"none": True})
        c3.set_x_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "interval_unit": 5})
        c3.set_y_axis({"num_font": {"name": FONT_BODY, "size": 8, "color": dark}, "major_gridlines": {"visible": True, "line": {"color": "#E2EFF3"}}})
        return [c1, c2, c3]

    # shorthair / snow hokkaido / berry plush lotso: Dual Donut + Clustered Bar + Area Spline
    c1 = wb.add_chart({"type": "doughnut"})
    c1.set_hole_size(48)
    c1.add_series({
        "name": "Mục tiêu Ngày",
        "categories": donut_cats,
        "values": donut_vals,
        "points": [{"fill": {"color": accent}}, {"fill": {"color": soft}}],
    })
    c1.add_series({
        "name": "Mục tiêu Tháng",
        "categories": donut_cats,
        "values": month_vals,
        "points": [{"fill": {"color": sec}}, {"fill": {"color": "#E6F2F2"}}],
    })
    style_chart_common(c1, theme, "☁️ Dual Donut — Ngày & Tháng")

    c2 = wb.add_chart({"type": "bar", "subtype": "clustered"})
    c2.add_series({
        "name": "Tuần này",
        "categories": [SH_STATS, 10, 22, 16, 22],
        "values": this_wk_v,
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
        "name": "Lượt ôn tập",
        "categories": [SH_STATS, 17, 14, 30, 14],
        "values": [SH_STATS, 17, 16, 30, 16],
        "fill": {"color": soft},
        "border": {"color": accent, "width": 2.2},
    })
    style_chart_common(c3, theme, "🌈 Nhịp ôn tập 14 ngày")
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

    c1, c2, c3 = create_theme_charts(wb, theme, use_calc_buf=(edition == "pro_macro"))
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
        ws.merge_range(
            "B6:E6",
            "❄️ ✦ 🎄 PHIÊN BẢN KỈ NIỆM GIÁNG SINH 🎄 ✦ ❄️" if theme.get("christmas_mode") else f"VOCABULARY / DYU • {theme['num']:02d}",
            fmt["plaque_kicker"],
        )
        ws.set_row(6, 30)
        ws.merge_range("B7:E7", theme["en_name"], fmt["plaque_title"])
        ws.set_row(7, 28)
        ws.merge_range("B8:C8", "🗓️ Ngày học:", fmt["ctrl_label"])
        ws.merge_range("D8:E8", TODAY, fmt["ctrl_date"])
        ws.set_row(8, 28)
        ws.merge_range("B9:C9", "🎯 Mục tiêu ngày:", fmt["ctrl_label"])
        ws.merge_range("D9:E9", daily_target, fmt["ctrl_input"])
        ws.data_validation("D9", {"validate": "list", "source": ["6", "7", "8", "9", "10"], "input_title": "Mục tiêu ngày", "input_message": "Chọn gợi ý từ 6 đến 10 từ mỗi ngày nhé!"})

        # Hidden sync refs G8, J8, R11 so Stats & Vocab formulas stay 100% consistent!
        ws.set_column(6, 18, 2, None, {"hidden": True})
        ws.write_formula("G8", "=D8", fmt["ctrl_date"])
        ws.write_formula("J8", "=D9", fmt["ctrl_input"])
        ws.write_formula("R11", f"='{SH_STATS}'!$F$8", fmt["kpi_pct"])

        ws.set_row(9, 10)
        ws.set_row(10, 32)
        ws.merge_range("B11:E11", f"{icon} {theme['vn_name']}", fmt["card_title_center"])
        for r in range(11, 19):
            ws.set_row(r, 28)
        ws.merge_range("B12:E19", "", fmt["pet_frame"])
        h_buf = png_bytes_96dpi(hero_sprite, 265, 265)
        ws.insert_image("B12", "mob_hero.png", {"image_data": h_buf, "x_offset": 105, "y_offset": 10, "x_scale": 1.0, "y_scale": 1.0})

        ws.set_row(19, 30)
        xmas = bool(theme.get("christmas_mode"))
        badge_f = (
            '=IF(C21>=1,"🎄 Giáng sinh 100%!",IF(C21>=0.8,"🎀 80% Lên đồ Noel",IF(C21>=0.6,"🍪 60% Cổ vũ",IF(C21>=0.35,"🧣 35% Học bài",IF(C21>=0.1,"🔔 10% Thức giấc","❄️ 0% Ngủ đông")))))'
            if xmas else
            '=IF(C21>=1,"🎉 100% ĐẠT MỤC TIÊU! ĂN MỪNG THÔI!",IF(C21>=0.8,"👑 80% SẮP CHẠM ĐÍCH RỒI!",IF(C21>=0.6,"✨ 60% CỐ LÊN NÀO!",IF(C21>=0.35,"📖 35% ĐANG HỌC CHĂM CHỈ",IF(C21>=0.1,"🐾 10% BẮT ĐẦU TUYỆT LẮM!","💤 0% TÍCH TỪ ĐẦU TIÊN NHÉ")))))'
        )
        ws.merge_range("B20:E20", badge_f, fmt["stage_badge"])
        ws.conditional_format("B20:E20", {"type": "formula", "criteria": "=$C$21>=1", "format": fmt["cf_stage_100"]})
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
        ws.merge_range("B25:C25", "=COUNTIF(B34:B43,TRUE)", fmt["kpi_val"])
        ws.merge_range("B26:C26", '="Mục tiêu: "&D9&" từ"', fmt["kpi_sub"])

        ws.merge_range("D24:E24", "TỪ CẦN ÔN HÔM NAY", fmt["kpi_label"])
        ws.merge_range("D25:E25", f"=COUNTIFS('{SH_VOCAB}'!$L$8:$L$250,\"<=\"&D8,'{SH_VOCAB}'!$C$8:$C$250,\"<>\",'{SH_VOCAB}'!$J$8:$J$250,\"<>Thuộc lòng\")", fmt["kpi_val"])
        ws.merge_range("D26:E26", "tự nhắc từ Kho Từ Vựng", fmt["kpi_sub"])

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

        ws.set_row(30, 24)
        ws.merge_range("B31:E31", "✨ Chạm ô vuông để tích thuộc • Chọn từ sẵn hoặc tự gõ mới nha!", fmt["flat_tip"])
        ws.set_row(31, 32)
        ws.merge_range("B32:E32", "🎯 Mục Tiêu Hôm Nay (Chọn từ trong kho hoặc tự gõ)", fmt["card_title"])
        ws.set_row(32, 40)
        ws.write("B33", "Tích", fmt["tbl_hdr"])
        ws.write("C33", "Từ vựng ▼", fmt["tbl_hdr"])
        ws.write("D33", "Phiên âm", fmt["tbl_hdr"])
        ws.write("E33", "Nghĩa Tiếng Việt", fmt["tbl_hdr"])

        for i in range(10):
            r = 33 + i
            ex_r = r + 1
            ws.set_row(r, 46)
            item = vocab_rows[i]
            alt = (i % 2 == 1)
            ws.insert_checkbox(r, 1, i < daily_target, fmt["tbl_check"])
            ws.write_string(r, 2, item["word"], fmt["tbl_word_alt"] if alt else fmt["tbl_word"])
            ws.write_formula(r, 3, f'=IF(C{ex_r}="","",IFERROR(INDEX(\'{SH_VOCAB}\'!$D$8:$D$250,MATCH(C{ex_r},\'{SH_VOCAB}\'!$C$8:$C$250,0)),""))', fmt["tbl_center_alt"] if alt else fmt["tbl_center"], item["phonetic"])
            ws.write_formula(r, 4, f'=IF(C{ex_r}="","",IFERROR(INDEX(\'{SH_VOCAB}\'!$F$8:$F$250,MATCH(C{ex_r},\'{SH_VOCAB}\'!$C$8:$C$250,0)),""))', fmt["tbl_cell_alt"] if alt else fmt["tbl_cell"], item["meaning"])
        # Hybrid Dropdown (Đang ôn -> Mới học) + Free Manual Typing (show_error=False)!
        ws.data_validation("C34:C43", {
            "validate": "list",
            "source": f"='{SH_STATS}'!$AJ$2:$AJ$41",
            "error_type": "information",
            "show_error": False,
            "input_title": "Chọn từ cần ôn hoặc gõ tay",
            "input_message": "Chọn từ 'Đang ôn'/'Mới học' trong kho hoặc gõ trực tiếp từ mới!",
        })
        # ZERO dropdown arrows on checkbox col! Native 1-tap checkboxes with Sunflower-Garden pastel styling!
        ws.conditional_format("B34:B43", {"type": "formula", "criteria": "=B34=TRUE", "format": fmt["cf_check_on"]})
        ws.conditional_format("C34:E43", {"type": "formula", "criteria": "=$B34=TRUE", "format": fmt["cf_row_on"]})

        for r in range(43, 93):
            ws.set_row(r, 22)
        ws.set_row(44, 32)
        ws.merge_range("B45:E45", "📊 Biểu Đồ Thống Kê Chuyên Biệt", fmt["card_title_center"])
        ws.insert_chart("B46", c1, {"x_offset": 4, "y_offset": 6, "x_scale": 0.96, "y_scale": 0.90})
        ws.insert_chart("B60", c2, {"x_offset": 4, "y_offset": 6, "x_scale": 0.96, "y_scale": 0.90})
        ws.insert_chart("B74", c3, {"x_offset": 4, "y_offset": 6, "x_scale": 0.96, "y_scale": 0.90})
        return

    # ------------------------------------------------------------------
    # DESKTOP MASTER LAYOUT (Unified for ALL 10 Templates: 01-05 Cats & 06-10 Dogs!)
    # ------------------------------------------------------------------
    col_w = [
        2.5,               # A margin
        15.5, 15.5, 15.5,  # B..D: Title Plaque (wide enough for 26pt Dancing Script!) / Pet Card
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
    for r, rh in enumerate([22, 22, 38, 38, 22, 22]):
        ws.set_row(r, rh)
    ws.merge_range(
        "B1:D2",
        "❄️ ✦ 🎄 PHIÊN BẢN KỈ NIỆM GIÁNG SINH 🎄 ✦ ❄️" if theme.get("christmas_mode") else f"VOCABULARY / DYU  •  {theme['num']:02d}",
        fmt["plaque_kicker"],
    )
    ws.merge_range("B3:D4", theme["en_name"], fmt["plaque_title"])
    ws.merge_range("B5:D6", theme["scene_vn"], fmt["plaque_sub"])
    ws.merge_range("F1:S6", "", fmt["banner_frame"])
    if edition not in ("pro_macro", "excel_universal_offline"):
        b_buf = cropped_banner_bytes(theme["banner_path"], 1140, 220)
        ws.insert_image("F1", "dash_banner.png", {"image_data": b_buf, "x_offset": 2, "y_offset": 2, "x_scale": 1.07, "y_scale": 1.0})

    ws.set_row(6, 10)
    # Row 8 (index 7): Date, Daily Target (6-10) & Full-Width Status Bar
    ws.set_row(7, 34)
    ws.merge_range("B8:D8", f"{icon} {theme['vn_name']}", fmt["card_title_center"])
    ws.write_string("F8", "🗓️ Ngày:", fmt["ctrl_label"])
    ws.write_datetime("G8", TODAY, fmt["ctrl_date"])
    ws.merge_range("H8:I8", "🎯 Mục tiêu ngày:", fmt["ctrl_label"])
    ws.write_number("J8", daily_target, fmt["ctrl_input"])
    ws.data_validation("J8", {"validate": "list", "source": ["6", "7", "8", "9", "10"], "input_title": "Mục tiêu ngày", "input_message": "Gợi ý chọn từ 6 đến 10 từ mỗi ngày nhé!"})
    ws.merge_range(
        "K8:S8",
        f'="📌 Đang xem ngày "&TEXT(G8,"dd/mm/yyyy")&"  •  Tích đủ "&J8&" từ hôm nay để {pet} ăn mừng 100%!"',
        fmt["tip_bar"],
    )

    # Row 9 (index 8): Real VBA pill tray ONLY on Pro Macro; non-macro editions show 1 gentle flat tip strip!
    if edition == "pro_macro":
        ws.set_row(8, 34)
        ws.merge_range("B9:S9", "", fmt["pill_tray"])
    else:
        ws.set_row(8, 25)
        ws.merge_range(
            "B9:S9",
            "✨ Mẹo nhỏ: Bấm thẳng vào ô vuông để tích thuộc từ • Chọn sẵn từ trong kho hoặc tự gõ từ mới để nuôi bé lớn dần nha!",
            fmt["flat_tip"],
        )

    # Rows 10..12: 5 Full Crisp Milk-White KPI Cards (Synchronized for ALL 10 Templates!)
    ws.set_row(9, 25)
    ws.set_row(10, 38)
    ws.set_row(11, 20)
    ws.set_row(12, 10)

    xmas = bool(theme.get("christmas_mode"))
    ws.merge_range("F10:H10", "🎁 ĐÃ TÍCH HÔM NAY" if xmas else "ĐÃ TÍCH HÔM NAY", fmt["kpi_label"])
    ws.merge_range("F11:H11", "=COUNTIF(F16:F25,TRUE)", fmt["kpi_val"])
    ws.merge_range("F12:H12", '="Mục tiêu: "&$J$8&" từ/ngày"', fmt["kpi_sub"])

    ws.merge_range("I10:K10", "🔔 TỪ CẦN ÔN HÔM NAY" if xmas else "TỪ CẦN ÔN HÔM NAY", fmt["kpi_label"])
    ws.merge_range("I11:K11", f"=COUNTIFS('{SH_VOCAB}'!$L$8:$L$250,\"<=\"&$G$8,'{SH_VOCAB}'!$C$8:$C$250,\"<>\",'{SH_VOCAB}'!$J$8:$J$250,\"<>Thuộc lòng\")", fmt["kpi_val"])
    ws.merge_range("I12:K12", "tự nhắc từ Kho Từ Vựng", fmt["kpi_sub"])

    ws.merge_range("L10:N10", "🕯️ CHUỖI STREAK" if xmas else "CHUỖI STREAK 🔥", fmt["kpi_label"])
    ws.merge_range("L11:N11", f"=MAX('{SH_STATS}'!$S$2:$S$31)", fmt["kpi_val"])
    ws.merge_range("L12:N12", "ngày học liên tiếp", fmt["kpi_sub"])

    ws.merge_range("O10:Q10", "❄️ HOÀN THÀNH TUẦN" if xmas else "HOÀN THÀNH TUẦN", fmt["kpi_label"])
    ws.merge_range("O11:Q11", f"=IFERROR(SUM('{SH_STATS}'!$P$25:$P$31)/($J$8*2),0)", fmt["kpi_pct"])
    ws.merge_range("O12:Q12", "7 ngày gần nhất", fmt["kpi_sub"])

    ws.merge_range("R10:S10", "⭐ HOÀN THÀNH THÁNG" if xmas else "HOÀN THÀNH THÁNG", fmt["kpi_label"])
    ws.merge_range("R11:S11", f"='{SH_STATS}'!$F$8", fmt["kpi_pct"])
    ws.merge_range("R12:S12", "tháng đang xem", fmt["kpi_sub"])

    # Left Column (B10:D26): Pet Companion Stage Card (Crisp white frame showing Astra's 640x640 art!)
    ws.set_row(9, 30)
    ws.merge_range("B10:D10", f"{icon} {pet.capitalize()} Đồng Hành", fmt["card_title_center"])
    for r in range(13, 26):
        ws.set_row(r, 31)
    ws.merge_range("B11:D19", "", fmt["pet_frame"])
    if edition not in ("pro_macro", "excel_universal_offline"):
        h_buf = png_bytes_96dpi(hero_sprite, 260, 260)
        ws.insert_image("B11", "hero_pet.png", {"image_data": h_buf, "x_offset": 40, "y_offset": 14, "x_scale": 1.0, "y_scale": 1.0})

    ws.set_row(19, 32)
    ws.merge_range(
        "B20:D20",
        (
            '=IF(C21>=1,"🎄 Giáng sinh 100%!",IF(C21>=0.8,"🎀 80% Lên đồ Noel",IF(C21>=0.6,"🍪 60% Cổ vũ",IF(C21>=0.35,"🧣 35% Học bài",IF(C21>=0.1,"🔔 10% Thức giấc","❄️ 0% Ngủ đông")))))'
            if xmas else
            '=IF(C21>=1,"🎉 100% ĐẠT MỤC TIÊU! ĂN MỪNG THÔI!",IF(C21>=0.8,"👑 80% SẮP CHẠM ĐÍCH RỒI!",IF(C21>=0.6,"✨ 60% CỐ LÊN NÀO!",IF(C21>=0.35,"📖 35% ĐANG HỌC CHĂM CHỈ",IF(C21>=0.1,"🐾 10% BẮT ĐẦU TUYỆT LẮM!","💤 0% TÍCH TỪ ĐẦU TIÊN NHÉ")))))'
        ),
        fmt["stage_badge"],
    )
    ws.conditional_format("B20:D20", {"type": "formula", "criteria": "=$C$21>=1", "format": fmt["cf_stage_100"]})
    ws.set_row(20, 30)
    ws.write_string("B21", "Tiến độ:", fmt["ctrl_label"])
    ws.write_formula("C21", "=IF($J$8>0,MIN(1.5,F11/$J$8),0)", fmt["stage_pct"], 1.0)
    ws.write_formula("D21", '=F11&"/"&$J$8&" từ"', fmt["card_body_center"])

    ws.set_row(21, 28)
    ws.merge_range("B22:D22", '=REPT("█",MIN(10,ROUND(C21*10,0)))&REPT("░",MAX(0,10-ROUND(C21*10,0)))', fmt["progress_bar"])

    ws.set_row(22, 30)
    ws.set_row(23, 32)
    ws.merge_range("B24:D24", "🎄 Sáu Mốc Giáng Sinh" if xmas else "🐾 Sáu Mốc Tiến Hóa Ngày", fmt["card_title_center"])
    ws.set_row(24, 34 if xmas else 30)
    ws.set_row(25, 38 if xmas else 30)
    row1_chips = ["❄️ Ngủ đông", "🔔 Thức giấc", "🧣 Học bài"] if xmas else ["0% Ngủ", "10% Tỉnh", "35% Thẻ"]
    row2_chips = ["🍪 Cổ vũ", "🎀 Lên đồ Noel", "🎄 Giáng sinh 100%!"] if xmas else ["60% Cổ vũ", "80% Mũ", "100% 🎉"]
    for col_i, txt in enumerate(row1_chips):
        ws.write_string(24, 1 + col_i, txt, fmt["tbl_center"])
    for col_i, txt in enumerate(row2_chips):
        ws.write_string(25, 1 + col_i, txt, fmt["tbl_center"])
    ws.conditional_format("B25", {"type": "formula", "criteria": "=$C$21>=0", "format": fmt["cf_stage_on"]})
    ws.conditional_format("C25", {"type": "formula", "criteria": "=$C$21>=0.1", "format": fmt["cf_stage_on"]})
    ws.conditional_format("D25", {"type": "formula", "criteria": "=$C$21>=0.35", "format": fmt["cf_stage_on"]})
    ws.conditional_format("B26", {"type": "formula", "criteria": "=$C$21>=0.60", "format": fmt["cf_stage_on"]})
    ws.conditional_format("C26", {"type": "formula", "criteria": "=$C$21>=0.80", "format": fmt["cf_stage_on"]})
    ws.conditional_format("D26", {"type": "formula", "criteria": "=$C$21>=1", "format": fmt["cf_stage_on"]})

    # Middle Panel (F14:M25): Daily 6-10 Word Checklist with 🎲 Đổ Xúc Xắc (Pro Macro ONLY) + Hybrid Dropdown/Manual!
    ws.set_row(13, 33)
    if edition == "pro_macro":
        ws.merge_range("F14:K14", "🎯 Mục Tiêu Từ Vựng Hôm Nay (Chọn từ trong kho hoặc tự gõ)", fmt["card_title"])
        ws.merge_range("L14:M14", "", fmt["pill_tray"])
    else:
        ws.merge_range("F14:M14", "🎯 Mục Tiêu Từ Vựng Hôm Nay (Chọn từ trong kho hoặc tự gõ)", fmt["card_title"])
    ws.set_row(14, 30)
    ws.write("F15", "Tích", fmt["tbl_hdr"])
    ws.merge_range("G15:H15", "Từ vựng ▼", fmt["tbl_hdr"])
    ws.merge_range("I15:J15", "Phiên âm", fmt["tbl_hdr"])
    ws.merge_range("K15:L15", "Nghĩa Tiếng Việt", fmt["tbl_hdr"])
    ws.write("M15", "Trạng thái", fmt["tbl_hdr"])

    use_form_cb = edition in ("pro_macro", "excel_universal_offline")
    for i in range(10):
        r = 15 + i
        ex_r = r + 1
        item = vocab_rows[i]
        alt = (i % 2 == 1)
        f_w = fmt["tbl_word_alt"] if alt else fmt["tbl_word"]
        f_c = fmt["tbl_center_alt"] if alt else fmt["tbl_center"]
        f_t = fmt["tbl_cell_alt"] if alt else fmt["tbl_cell"]
        if use_form_cb:
            # Pure boolean + ;;; hidden number format -> overlaid cleanly with Form Control CheckBox (Excel 2016-365)!
            ws.write_boolean(r, 5, i < daily_target, fmt["tbl_check_hidden"])
        else:
            ws.insert_checkbox(r, 5, i < daily_target, fmt["tbl_check"])
        ws.merge_range(r, 6, r, 7, item["word"], f_w)
        if edition == "pro_macro":
            ws.merge_range(r, 8, r, 9, item["phonetic"], f_c)
            ws.merge_range(r, 10, r, 11, item["meaning"], f_t)
        else:
            ws.merge_range(r, 8, r, 9, f'=IF(G{ex_r}="","",IFERROR(INDEX(\'{SH_VOCAB}\'!$D$8:$D$250,MATCH(G{ex_r},\'{SH_VOCAB}\'!$C$8:$C$250,0)),""))', f_c)
            ws.merge_range(r, 10, r, 11, f'=IF(G{ex_r}="","",IFERROR(INDEX(\'{SH_VOCAB}\'!$F$8:$F$250,MATCH(G{ex_r},\'{SH_VOCAB}\'!$C$8:$C$250,0)),""))', f_t)
        done_lbl = "🎄 Đã thuộc" if xmas else "★ Đã thuộc"
        ws.write_formula(r, 12, f'=IF(G{ex_r}="","",IF(F{ex_r}=TRUE,"{done_lbl}","✎ Chưa ôn"))', f_c)

    # Hybrid Dropdown (Đang ôn -> Mới học) + Free Manual Typing (show_error=False!) on Word Column G16:G25!
    ws.data_validation("G16:G25", {
        "validate": "list",
        "source": f"='{SH_STATS}'!$AJ$2:$AJ$41",
        "error_type": "information",
        "show_error": False,
        "input_title": "Chọn từ cần ôn hoặc gõ tay",
        "input_message": "Chọn từ 'Đang ôn'/'Mới học' trong kho (tự điền phiên âm & nghĩa) hoặc gõ tay từ mới!",
    })
    # Sunflower-Garden Pastel Checkboxes (Form Controls on 2016-365 / Native Checkboxes on Google Sheets!)
    ws.conditional_format("F16:F25", {"type": "formula", "criteria": "=F16=TRUE", "format": fmt["cf_check_on_hidden"] if use_form_cb else fmt["cf_check_on"]})
    ws.conditional_format("G16:L25", {"type": "formula", "criteria": "=$F16=TRUE", "format": fmt["cf_row_on"]})
    ws.conditional_format("M16:M25", {"type": "text", "criteria": "containing", "value": "Đã thuộc", "format": fmt["cf_status_done"]})
    ws.conditional_format("M16:M25", {"type": "text", "criteria": "containing", "value": "Chưa ôn", "format": fmt["cf_status_todo"]})

    # Right Top Panel (O14:S25): Chart 1 (Donut / Gauge / Progress Ring / Dual Donut)
    ws.insert_chart("O14", c1, {"x_offset": 4, "y_offset": 2, "x_scale": 0.96, "y_scale": 1.32})

    # Middle-Bottom Panel (B28:S35): SRS Review Queue (gentle wording!)
    ws.set_row(26, 12)
    ws.set_row(27, 32)
    ws.merge_range("B28:S28", "🔔 Từ Cần Ôn Hôm Nay (Tự nhắc ôn lại từ Kho Từ Vựng)", fmt["card_title"])
    ws.set_row(28, 30)
    ws.write("B29", "Đã ôn", fmt["tbl_hdr"])
    ws.merge_range("C29:D29", "Từ vựng", fmt["tbl_hdr"])
    ws.merge_range("E29:G29", "Phiên âm", fmt["tbl_hdr"])
    ws.merge_range("H29:K29", "Nghĩa Tiếng Việt", fmt["tbl_hdr"])
    ws.merge_range("L29:P29", "Ví dụ thực tế", fmt["tbl_hdr"])
    ws.merge_range("Q29:S29", "Mức ôn ▼", fmt["tbl_hdr"])

    for i in range(6):
        r = 29 + i
        rank_n = i + 1
        ws.set_row(r, 35)
        alt = (i % 2 == 1)
        f_c = fmt["tbl_center_alt"] if alt else fmt["tbl_center"]
        f_w = fmt["tbl_word_alt"] if alt else fmt["tbl_word"]
        f_t = fmt["tbl_cell_alt"] if alt else fmt["tbl_cell"]
        if use_form_cb:
            ws.write_boolean(r, 1, False, fmt["tbl_check_hidden"])
        else:
            ws.insert_checkbox(r, 1, False, fmt["tbl_check"])
        ws.merge_range(r, 2, r, 3, f'=IFERROR(INDEX(\'{SH_VOCAB}\'!$C$8:$C$250,MATCH({rank_n},\'{SH_VOCAB}\'!$N$8:$N$250,0)),"")', f_w)
        ws.merge_range(r, 4, r, 6, f'=IFERROR(INDEX(\'{SH_VOCAB}\'!$D$8:$D$250,MATCH({rank_n},\'{SH_VOCAB}\'!$N$8:$N$250,0)),"")', f_c)
        ws.merge_range(r, 7, r, 10, f'=IFERROR(INDEX(\'{SH_VOCAB}\'!$F$8:$F$250,MATCH({rank_n},\'{SH_VOCAB}\'!$N$8:$N$250,0)),"")', f_t)
        ws.merge_range(r, 11, r, 15, f'=IFERROR(INDEX(\'{SH_VOCAB}\'!$G$8:$G$250,MATCH({rank_n},\'{SH_VOCAB}\'!$N$8:$N$250,0)),"")', f_t)
        ws.merge_range(r, 16, r, 18, f'=IFERROR(INDEX(\'{SH_VOCAB}\'!$J$8:$J$250,MATCH({rank_n},\'{SH_VOCAB}\'!$N$8:$N$250,0)),"")', f_c)

    ws.data_validation("Q30:S35", {
        "validate": "list",
        "source": f"='{SH_STATS}'!$AE$2:$AE$4",
        "input_title": "Cập nhật nhanh Mức nhớ",
        "input_message": "Chọn Mới học / Đang ôn / Thuộc lòng (bản Pro Macro tự đồng bộ ngược về Kho Từ Vựng!)",
    })
    ws.conditional_format("B30:B35", {"type": "formula", "criteria": "=B30=TRUE", "format": fmt["cf_check_on_hidden"] if use_form_cb else fmt["cf_check_on"]})
    ws.conditional_format("C30:P35", {"type": "formula", "criteria": "=$B30=TRUE", "format": fmt["cf_row_on"]})
    ws.conditional_format("Q30:S35", {"type": "cell", "criteria": "==", "value": '"Mới học"', "format": fmt["cf_new"]})
    ws.conditional_format("Q30:S35", {"type": "cell", "criteria": "==", "value": '"Đang ôn"', "format": fmt["cf_review"]})
    ws.conditional_format("Q30:S35", {"type": "cell", "criteria": "==", "value": '"Thuộc lòng"', "format": fmt["cf_master"]})

    # Bottom Analytics Deck (B38:S55): Chart 2 (Left) & Chart 3 (Right)
    ws.set_row(36, 12)
    ws.set_row(37, 32)
    ws.merge_range("B38:S38", f"📊 Cụm Biểu Đồ Đặc Trưng — {theme['charts_vn']}", fmt["card_title"])
    for r in range(38, 56):
        ws.set_row(r, 22)
    ws.insert_chart("B39", c2, {"x_offset": 4, "y_offset": 4, "x_scale": 1.60, "y_scale": 1.22})
    ws.insert_chart("L39", c3, {"x_offset": 4, "y_offset": 4, "x_scale": 1.44, "y_scale": 1.22})


# =============================================================================
# SYSTEM SHEET 5 (ONLY IN PRO_MACRO): `_History` (xlSheetVeryHidden!)
# Completely invisible in Excel UI & Unhide dialog — stores instant daily snapshots!
# =============================================================================
def build_history_sheet(ws, theme, vocab_rows):
    headers = ["DateKey", "DailyTarget", "DoneCount", "Pct"]
    for i in range(1, 11):
        headers.extend([f"Chk_{i}", f"Word_{i}", f"Phon_{i}", f"Mean_{i}"])
    for c, h in enumerate(headers):
        ws.write_string(0, c, h)

    # Pre-seed Today (matching Dashboard initial 10 rows: 8 True + 2 False!)
    daily_target = theme["daily_target"]
    ws.write_string(1, 0, TODAY.strftime("%Y-%m-%d"))
    ws.write_number(1, 1, daily_target)
    ws.write_number(1, 2, daily_target)
    ws.write_number(1, 3, 1.0)
    for i in range(10):
        item = vocab_rows[i]
        base = 4 + i * 4
        ws.write_boolean(1, base + 0, i < daily_target)
        ws.write_string(1, base + 1, item["word"])
        ws.write_string(1, base + 2, item["phonetic"])
        ws.write_string(1, base + 3, item["meaning"])

    ws.very_hidden()


# =============================================================================
# SYSTEM SHEET 5 (ONLY IN OFFLINE .xlsx): `_PetFrames` (xlSheetVeryHidden!)
# Enables 6-stage dynamic pet growth & 100% celebration via Linked Picture!
# =============================================================================
def build_pet_frames_sheet(wb, ws_pf, theme, sh_dash):
    ws_pf.hide_gridlines(2)
    ws_pf.set_column(0, 0, 3)
    ws_pf.set_column(1, 1, 36)  # ~200pt wide uniform white square frame B2:B7
    ws_pf.set_column(2, 2, 3)
    ws_pf.set_column(3, 3, 14)

    white_cell = wb.add_format({"bg_color": "#FFFFFF", "align": "center", "valign": "vcenter"})
    hdr_cell = wb.add_format({"font_name": FONT_BODY, "font_size": 9, "bold": True, "align": "center"})
    idx_cell = wb.add_format({"font_name": FONT_BODY, "font_size": 10, "bold": True, "align": "center"})

    ws_pf.write_string("B1", "Pet_Frames_6Stages", hdr_cell)
    ws_pf.write_string("D1", "Stage_Idx_1to6", hdr_cell)

    stage_files = [
        "stage_0_sleep.png",
        "stage_1_wakeup.png",
        "stage_2_study.png",
        "stage_3_confident.png",
        "stage_4_crowned.png",
        "stage_5_celebrate.png",
    ]
    for i, fname in enumerate(stage_files):
        r = 1 + i  # Excel rows 2..7
        ws_pf.set_row(r, 190)
        ws_pf.write_blank(r, 1, None, white_cell)
        img_buf = png_bytes_96dpi(theme["sprite_dir"] / fname, 232, 232)
        ws_pf.insert_image(r, 1, f"pf_{i}.png", {"image_data": img_buf, "x_offset": 18, "y_offset": 10, "x_scale": 1.0, "y_scale": 1.0})

    # Stage Index 1..6 driven live from % Daily Completion ('🐱/🐶 Dashboard'!$C$21):
    #   0% -> 1 | 10% -> 2 | 35% -> 3 | 60% -> 4 | 80% -> 5 | 100% -> 6
    pct_ref = f"'{sh_dash}'!$C$21"
    idx_formula = f"=IF({pct_ref}>=1,6,IF({pct_ref}>=0.8,5,IF({pct_ref}>=0.6,4,IF({pct_ref}>=0.35,3,IF({pct_ref}>=0.1,2,1)))))"
    ws_pf.write_formula("D2", idx_formula, idx_cell, 6)
    wb.define_name("CurrentPetImg", "=INDEX(_PetFrames!$B$2:$B$7,_PetFrames!$D$2)")
    ws_pf.very_hidden()


# =============================================================================
# SYSTEM SHEET 6 (ONLY IN PRO_MACRO): `_Calc` (xlSheetVeryHidden!)
# Dedicated tween display buffer for silky 14-frame Ease-Out Cubic animations!
# =============================================================================
def build_calc_sheet(ws, theme, fmt, sh_dash):
    ws.write_string("A1", "Donut_Cat", fmt["calc_cell"])
    ws.write_string("B1", "Disp_TodayPct", fmt["calc_cell"])
    ws.write_string("D1", "Disp_MonthPct", fmt["calc_cell"])
    ws.write_string("F1", "Disp_DayWords30", fmt["calc_cell"])
    ws.write_string("G1", "Disp_CumWords30", fmt["calc_cell"])
    ws.write_string("H1", "Disp_Wk5New", fmt["calc_cell"])
    ws.write_string("I1", "Disp_Wk5Pct", fmt["calc_cell"])
    ws.write_string("J1", "Disp_Mastery3", fmt["calc_cell"])
    ws.write_string("K1", "Disp_CumMastered", fmt["calc_cell"])
    ws.write_string("L1", "Disp_CumLearning", fmt["calc_cell"])
    ws.write_string("M1", "Disp_WkNew", fmt["calc_cell"])
    ws.write_string("N1", "Disp_WkRev", fmt["calc_cell"])
    ws.write_string("O1", "Disp_WkMas", fmt["calc_cell"])
    ws.write_string("R1", "PetBaseL", fmt["calc_cell"])
    ws.write_string("S1", "PetBaseT", fmt["calc_cell"])
    ws.write_string("T1", "PetBaseW", fmt["calc_cell"])
    ws.write_string("U1", "PetBaseH", fmt["calc_cell"])
    ws.write_string("V1", "LiveTargets", fmt["calc_cell"])

    # Primary Donut (B2:B3) + Radial Gauge (B5:B7) + Dual Donut Month (D2:D3)
    ws.write_string("A2", "Hoàn thành", fmt["calc_cell"])
    ws.write_number("B2", 1.0, fmt["calc_pct"])
    ws.write_string("A3", "Còn lại", fmt["calc_cell"])
    ws.write_number("B3", 0.0, fmt["calc_pct"])

    ws.write_string("A5", "Đạt được", fmt["calc_cell"])
    ws.write_number("B5", 1.0, fmt["calc_pct"])
    ws.write_string("A6", "Chưa đạt", fmt["calc_cell"])
    ws.write_number("B6", 0.0, fmt["calc_pct"])
    ws.write_string("A7", "Nền", fmt["calc_cell"])
    ws.write_number("B7", 1.0, fmt["calc_pct"])

    ws.write_number("D2", 0.63, fmt["calc_pct"])
    ws.write_number("D3", 0.37, fmt["calc_pct"])

    # 30-Day Rolling series (Days 1..29 live formulas; Day 30 = Today numeric tween cell!)
    for i in range(29):
        r = 1 + i
        ex_r = r + 1
        ws.write_formula(r, 5, f"='{SH_STATS}'!P{ex_r}", fmt["calc_cell"])
        ws.write_formula(r, 6, f"='{SH_STATS}'!R{ex_r}", fmt["calc_cell"])
        ws.write_formula(r, 10, f"='{SH_STATS}'!AO{ex_r}", fmt["calc_cell"])
        ws.write_formula(r, 11, f"='{SH_STATS}'!AP{ex_r}", fmt["calc_cell"])
    ws.write_number(30, 5, theme["daily_target"], fmt["calc_cell"])  # F31 Disp_TodayWords
    ws.write_number(30, 6, 38, fmt["calc_cell"])                     # G31 Disp_TodayCum
    ws.write_number(30, 10, 24, fmt["calc_cell"])                    # K31 Disp_CumMastered
    ws.write_number(30, 11, 16, fmt["calc_cell"])                    # L31 Disp_CumLearning

    # 5-Week Display arrays (H2:H6, I2:I6, M2:O6) + Mastery 3-Level (J2:J4) — snapped accurately by COM!
    for w_idx in range(5):
        ws.write_number(1 + w_idx, 7, 0, fmt["calc_cell"])
        ws.write_number(1 + w_idx, 8, 0.0, fmt["calc_pct"])
        ws.write_number(1 + w_idx, 12, 0, fmt["calc_cell"])
        ws.write_number(1 + w_idx, 13, 0, fmt["calc_cell"])
        ws.write_number(1 + w_idx, 14, 0, fmt["calc_cell"])
    for m_idx in range(3):
        ws.write_number(1 + m_idx, 9, 0, fmt["calc_cell"])

    # Live Target Formulas evaluated ONCE before Manual-calc tween loop (V2:V10)
    ws.write_formula("V2", f"=MIN(1,'{sh_dash}'!$C$21)", fmt["calc_pct"])
    ws.write_formula("V3", f"='{sh_dash}'!$F$11", fmt["calc_cell"])
    ws.write_formula("V4", f"=MIN(1,'{sh_dash}'!$R$11)", fmt["calc_pct"])
    ws.write_formula("V5", f"='{SH_STATS}'!$R$30", fmt["calc_cell"])
    ws.write_formula("V6", f"='{SH_STATS}'!$V$17", fmt["calc_cell"])
    ws.write_formula("V7", f"='{SH_STATS}'!$V$18", fmt["calc_cell"])
    ws.write_formula("V8", f"='{SH_STATS}'!$V$19", fmt["calc_cell"])
    ws.write_formula("V9", f"='{SH_STATS}'!$AO$31", fmt["calc_cell"])
    ws.write_formula("V10", f"='{SH_STATS}'!$AP$31", fmt["calc_cell"])

    ws.very_hidden()


# =============================================================================
# MASTER BUILDER FOR ALL 40 WORKBOOKS (10 THEMES x 4 EDITIONS)
# =============================================================================
def build_single_workbook(theme, edition, out_path: Path):
    global SH_GUIDE, SH_VOCAB, SH_STATS
    orig_tabs = (SH_GUIDE, SH_VOCAB, SH_STATS)
    if theme.get("christmas_mode"):
        SH_GUIDE = "⭐ Hướng Dẫn"
        SH_VOCAB = "🎁 Kho Từ Vựng"
        SH_STATS = "❄️ Thống Kê Tuần & Tháng"
    try:
        return _build_single_workbook_inner(theme, edition, out_path)
    finally:
        SH_GUIDE, SH_VOCAB, SH_STATS = orig_tabs


def _build_single_workbook_inner(theme, edition, out_path: Path):
    is_mobile = (edition == "mobile_portrait_sheets")
    sh_dash = f"{theme['dash_icon']} Dashboard"
    out_path.parent.mkdir(parents=True, exist_ok=True)

    wb = xlsxwriter.Workbook(str(out_path))
    wb.set_properties({
        "title": f"Vocabulary Tracker for Everyone by Dyu — {theme['en_name']}",
        "author": "Dyu (Than Trong Duy)",
        "comments": f"Edition: {edition} | Theme: {theme['vn_name']} | 4 Visible Sheets + Universal 1-Click Checkboxes",
    })

    if edition == "pro_macro":
        wb.add_vba_project(str(VBA_BIN))

    fmt = make_formats(wb, theme, is_mobile=is_mobile)
    vocab_rows = build_vocab_rows(theme, TODAY)

    # STRICTLY 4 VISIBLE TABS ONLY (ZERO _Database!)
    ws_guide = wb.add_worksheet(SH_GUIDE)
    ws_dash = wb.add_worksheet(sh_dash)
    ws_vocab = wb.add_worksheet(SH_VOCAB)
    ws_stats = wb.add_worksheet(SH_STATS)
    ws_hist = None
    ws_calc = None
    ws_pf = None

    if edition == "pro_macro":
        ws_hist = wb.add_worksheet("_History")
        ws_calc = wb.add_worksheet(SH_CALC)
        wb.set_vba_name("ThisWorkbook")
        ws_guide.set_vba_name("Sheet1")
        ws_dash.set_vba_name("Sheet2")
        ws_vocab.set_vba_name("Sheet3")
        ws_stats.set_vba_name("Sheet4")
        ws_hist.set_vba_name("Sheet5")
        ws_calc.set_vba_name("Sheet6")
    elif edition == "excel_universal_offline":
        ws_pf = wb.add_worksheet("_PetFrames")

    build_vocab_sheet(wb, ws_vocab, theme, fmt, vocab_rows, edition, sh_dash, is_mobile=is_mobile)
    build_stats_sheet(wb, ws_stats, theme, fmt, sh_dash, edition, is_mobile=is_mobile)
    if ws_calc is not None:
        build_calc_sheet(ws_calc, theme, fmt, sh_dash)
    build_dashboard_sheet(wb, ws_dash, theme, fmt, vocab_rows, edition, is_mobile=is_mobile)
    build_guide_sheet(wb, ws_guide, theme, fmt, edition, sh_dash, is_mobile=is_mobile)
    if ws_hist is not None:
        build_history_sheet(ws_hist, theme, vocab_rows)
    if ws_pf is not None:
        build_pet_frames_sheet(wb, ws_pf, theme, sh_dash)

    ws_guide.activate()

    for ws in [ws_guide, ws_dash, ws_vocab, ws_stats]:
        if is_mobile:
            ws.set_portrait()
        else:
            ws.set_landscape()
        ws.fit_to_pages(1, 0)

    wb.close()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--min-num", type=int, default=1)
    parser.add_argument("--max-num", type=int, default=999)
    parser.add_argument("--edition", type=str, default="all")
    args = parser.parse_args()

    selected = [t for t in THEMES if args.min_num <= t["num"] <= args.max_num]
    if args.edition in ("all", "pro_macro") or not VBA_BIN.exists():
        print("1/2 Compiling unified 4-sheet VBA binary (vbaProject.bin)...")
        compile_vba_project(VBA_DIR, VBA_BIN)
    else:
        print("1/2 Skipping VBA compile...")

    all_editions = [
        ("pro_macro", "xlsm", "ProMacro"),
        ("excel_universal_offline", "xlsx", "UniversalOffline"),
        ("google_sheets_edition", "xlsx", "GoogleSheets"),
        ("mobile_portrait_sheets", "xlsx", "MobilePortrait"),
    ]
    editions = all_editions if args.edition == "all" else [e for e in all_editions if e[0] == args.edition]

    total_expected = len(selected) * len(editions)
    print(f"2/2 Building {total_expected} clean 4-sheet workbooks (themes {args.min_num:02d}-{max(t['num'] for t in selected):02d} x {len(editions)} edition(s), LOCKED Astra assets)...")

    count = 0
    for theme in selected:
        for folder, ext, suffix in editions:
            fname = f"{theme['file_stem']}_{suffix}.{ext}"
            out_path = ROOT / "templates" / folder / fname
            build_single_workbook(theme, folder, out_path)
            count += 1
            print(f"  [{count:02d}/{total_expected}] {out_path.relative_to(ROOT)}")

    print(f"Done! Built all {count} clean 4-sheet workbooks in {ROOT / 'templates'}")


if __name__ == "__main__":
    main()
