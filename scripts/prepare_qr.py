"""
prepare_qr.py
Creates the polished VietQR Monster support card at assets/qr_monster.png
while preserving the original scannable Techcombank VietQR code intact.
"""

from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(r"D:\Excel-tracker")
ASSETS = ROOT / "assets"
SRC_QR = Path(
    r"C:\Users\thitr\.gemini\antigravity\brain\babac49d-ccd3-4384-b120-6d6f713e3850\.user_uploaded\media_1797248750802_46f2fa2c.jpg"
)
RAW_BACKUP = ASSETS / "qr_raw_source.png"
OUT_QR = ASSETS / "qr_monster.png"


def load_font(candidates, size):
    font_dirs = [
        Path(r"C:\Windows\Fonts"),
        Path.home() / r"AppData\Local\Microsoft\Windows\Fonts",
    ]
    for name in candidates:
        for d in font_dirs:
            p = d / name
            if p.exists():
                return ImageFont.truetype(str(p), size)
    return ImageFont.load_default()


def draw_rounded_rect(draw, xy, radius, fill, outline=None, width=1):
    draw.rounded_rectangle(xy, radius=radius, fill=fill, outline=outline, width=width)


def build_qr_card():
    ASSETS.mkdir(parents=True, exist_ok=True)
    src_path = SRC_QR if SRC_QR.exists() else RAW_BACKUP
    if not src_path.exists():
        raise FileNotFoundError(f"Source QR not found at {src_path}")

    orig = Image.open(src_path).convert("RGB")
    if src_path == SRC_QR:
        # Save clean cropped raw QR box backup so script is reproducible
        qr_box = orig.crop((120, 200, 456, 628))
        qr_box.save(RAW_BACKUP)
    else:
        qr_box = orig

    # High-res 2x canvas then LANCZOS downsample to 640x880
    S = 2
    W, H = 640 * S, 880 * S
    canvas = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    draw = ImageDraw.Draw(canvas)

    # Outer pastel card with warm chocolate outline
    pad = 14 * S
    draw_rounded_rect(
        draw,
        (pad, pad, W - pad, H - pad),
        radius=42 * S,
        fill=(255, 245, 248, 255),  # #FFF5F8 soft strawberry cream
        outline=(74, 55, 49, 255),  # #4A3731 warm chocolate brown
        width=5 * S,
    )

    # Inner dashed-feel subtle accent border
    ip = 28 * S
    draw_rounded_rect(
        draw,
        (ip, ip, W - ip, H - ip),
        radius=32 * S,
        fill=(255, 253, 249, 255),  # #FFFDF9
        outline=(255, 194, 212, 255),  # #FFC2D4 pastel pink
        width=3 * S,
    )

    # Top pill header badge
    pill_w, pill_h = 460 * S, 64 * S
    px0 = (W - pill_w) // 2
    py0 = 48 * S
    draw_rounded_rect(
        draw,
        (px0, py0, px0 + pill_w, py0 + pill_h),
        radius=32 * S,
        fill=(255, 224, 234, 255),
        outline=(232, 106, 141, 255),
        width=3 * S,
    )

    f_title = load_font(
        ["Quicksand-Bold.ttf", "BeVietnamPro-Bold.ttf", "Nunito-Bold.ttf", "segoeuib.ttf"],
        27 * S,
    )
    f_name = load_font(
        ["BeVietnamPro-Bold.ttf", "Quicksand-Bold.ttf", "segoeuib.ttf"],
        31 * S,
    )
    f_stk = load_font(
        ["BeVietnamPro-SemiBold.ttf", "BeVietnamPro-Bold.ttf", "segoeuib.ttf"],
        26 * S,
    )
    f_sub = load_font(
        ["BeVietnamPro-Medium.ttf", "BeVietnamPro-Regular.ttf", "segoeui.ttf"],
        20 * S,
    )

    brown = (74, 55, 49, 255)
    accent = (212, 74, 114, 255)
    muted = (122, 98, 90, 255)

    # Pill label
    label = "Ủng hộ Dyu 1 lon Monster"
    bbox = draw.textbbox((0, 0), label, font=f_title)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    draw.text(((W - tw) // 2, py0 + (pill_h - th) // 2 - 4 * S), label, font=f_title, fill=accent)

    # Cute little sparkles around pill
    for sx, sy, r in [(px0 - 24 * S, py0 + 32 * S, 9 * S), (px0 + pill_w + 24 * S, py0 + 32 * S, 9 * S)]:
        pts = [
            (sx, sy - r),
            (sx + r * 0.35, sy - r * 0.35),
            (sx + r, sy),
            (sx + r * 0.35, sy + r * 0.35),
            (sx, sy + r),
            (sx - r * 0.35, sy + r * 0.35),
            (sx - r, sy),
            (sx - r * 0.35, sy - r * 0.35),
        ]
        draw.polygon(pts, fill=(255, 183, 197, 255))

    # White rounded QR frame
    qr_target_w = 430 * S
    scale = qr_target_w / qr_box.width
    qr_target_h = int(qr_box.height * scale)
    # Use LANCZOS for smooth logo while keeping QR crisp
    qr_resized = qr_box.resize((qr_target_w, qr_target_h), Image.Resampling.LANCZOS)

    qx = (W - qr_target_w) // 2
    qy = 132 * S
    frame_pad = 16 * S
    draw_rounded_rect(
        draw,
        (qx - frame_pad, qy - frame_pad, qx + qr_target_w + frame_pad, qy + qr_target_h + frame_pad),
        radius=26 * S,
        fill=(255, 255, 255, 255),
        outline=(235, 214, 220, 255),
        width=3 * S,
    )

    # Paste QR with rounded corner mask
    mask = Image.new("L", (qr_target_w, qr_target_h), 0)
    mdraw = ImageDraw.Draw(mask)
    mdraw.rounded_rectangle((0, 0, qr_target_w, qr_target_h), radius=18 * S, fill=255)
    canvas.paste(qr_resized.convert("RGBA"), (qx, qy), mask)

    # Account details neatly centered below QR
    info_y = qy + qr_target_h + 30 * S
    name_txt = "THAN TRONG DUY"
    nb = draw.textbbox((0, 0), name_txt, font=f_name)
    draw.text(((W - (nb[2] - nb[0])) // 2, info_y), name_txt, font=f_name, fill=brown)

    stk_txt = "1903 6969 0770 14  •  Techcombank"
    sb = draw.textbbox((0, 0), stk_txt, font=f_stk)
    draw.text(((W - (sb[2] - sb[0])) // 2, info_y + 44 * S), stk_txt, font=f_stk, fill=accent)

    foot_txt = "Cảm ơn bạn đã tiếp năng lượng cho dự án mở!"
    fb = draw.textbbox((0, 0), foot_txt, font=f_sub)
    draw.text(((W - (fb[2] - fb[0])) // 2, info_y + 92 * S), foot_txt, font=f_sub, fill=muted)

    # Downsample cleanly
    final = canvas.resize((640, 880), Image.Resampling.LANCZOS)
    final.save(OUT_QR, "PNG")
    print(f"Saved VietQR card to {OUT_QR} ({final.size})")


if __name__ == "__main__":
    build_qr_card()
