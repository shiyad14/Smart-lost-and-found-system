from PIL import Image, ImageDraw, ImageFont
import math, os

def create_nitte_seal(output_path, size=500):
    img = Image.new('RGBA', (size, size), (255, 255, 255, 0))
    draw = ImageDraw.Draw(img)

    alpha = 45          # very faint – watermark
    col   = (0, 0, 120, alpha)   # dark-blue, low opacity
    cx, cy = size // 2, size // 2
    ro = size // 2 - 12          # outer ring radius
    ri = size // 2 - 36          # inner ring radius

    # Outer & inner rings
    draw.ellipse([cx-ro, cy-ro, cx+ro, cy+ro], outline=col, width=5)
    draw.ellipse([cx-ri, cy-ri, cx+ri, cy+ri], outline=col, width=2)

    # Try to load a real font; fall back to default
    font_dirs = [
        r"C:\Windows\Fonts\arialbd.ttf",
        r"C:\Windows\Fonts\arial.ttf",
    ]
    font_n    = None
    font_text = None
    for p in font_dirs:
        if os.path.exists(p):
            font_n    = ImageFont.truetype(p, 210)
            font_text = ImageFont.truetype(p, 25)
            break
    if font_n is None:
        font_n = font_text = ImageFont.load_default()

    # Big "N" in the centre
    draw.text((cx, cy), "N", fill=col, font=font_n, anchor="mm")

    # Arc text: "NITTE (DEEMED TO BE UNIVERSITY)  •  " along outer ring
    arc_text = "NITTE  (DEEMED TO BE UNIVERSITY)  \u2022  "
    r_arc    = ro - 18
    n        = len(arc_text)
    for i, ch in enumerate(arc_text):
        angle_rad = -math.pi / 2 + i * (2 * math.pi / n)
        tx = cx + r_arc * math.cos(angle_rad)
        ty = cy + r_arc * math.sin(angle_rad)
        rot_deg = math.degrees(angle_rad) + 90

        # Draw char on small canvas, rotate, paste
        tile = Image.new('RGBA', (40, 40), (255, 255, 255, 0))
        ImageDraw.Draw(tile).text((20, 20), ch, fill=col,
                                  font=font_text, anchor="mm")
        tile = tile.rotate(-rot_deg, expand=True)
        px = int(tx - tile.width  / 2)
        py = int(ty - tile.height / 2)
        img.paste(tile, (px, py), tile)

    img.save(output_path, 'PNG')
    print(f"Watermark saved: {output_path}")

create_nitte_seal(
    r"c:\Users\Alfaz\OneDrive\Desktop\azmal_DMS\nitte_watermark.png"
)
