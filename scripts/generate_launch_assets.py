from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from reportlab.graphics.barcode.qrencoder import QRCode, QRErrorCorrectLevel


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "assets"
OUTPUTS = ROOT / "outputs"
SUBSCRIBE_URL = "https://shahriar0247.github.io/power-tv/"


def font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    candidates = [
        Path("C:/Windows/Fonts/arialbd.ttf") if bold else Path("C:/Windows/Fonts/arial.ttf"),
        Path("C:/Windows/Fonts/calibrib.ttf") if bold else Path("C:/Windows/Fonts/calibri.ttf"),
    ]
    for candidate in candidates:
        if candidate.exists():
            return ImageFont.truetype(str(candidate), size)
    return ImageFont.load_default()


def centered_text(draw: ImageDraw.ImageDraw, xy, text, face, fill, anchor="mm"):
    draw.text(xy, text, font=face, fill=fill, anchor=anchor)


def make_qr() -> None:
    code = QRCode(1, QRErrorCorrectLevel.M)
    code.addData(SUBSCRIBE_URL)
    code.version = code.calculate_version()
    code.make()

    modules = code.getModuleCount()
    quiet = 4
    scale = 24
    img_size = (modules + quiet * 2) * scale
    img = Image.new("RGB", (img_size, img_size), "white")
    draw = ImageDraw.Draw(img)
    for row in range(modules):
        for col in range(modules):
            if code.isDark(row, col):
                x0 = (col + quiet) * scale
                y0 = (row + quiet) * scale
                draw.rectangle((x0, y0, x0 + scale - 1, y0 + scale - 1), fill="black")

    img = img.resize((900, 900), Image.Resampling.NEAREST)
    img.save(ASSETS / "qr-subscribe.png")


def make_logo_png() -> None:
    size = 1200
    img = Image.new("RGB", (size, size), "#073b2d")
    draw = ImageDraw.Draw(img)
    for y in range(size):
        r = int(6 + y / size * 5)
        g = int(31 + y / size * 76)
        b = int(26 + y / size * 49)
        draw.line((0, y, size, y), fill=(r, g, b))

    gold = "#d8a82f"
    white = "#ffffff"
    red = "#e63946"
    deep = "#073b2d"

    draw.ellipse((300, 170, 900, 770), outline=gold, width=58)
    draw.ellipse((485, 140, 955, 610), fill=deep)
    draw.polygon([(600, 225), (682, 670), (518, 670)], fill=white)
    draw.rounded_rectangle((563, 652, 637, 790), radius=22, fill=white)
    draw.arc((328, 278, 570, 635), 118, 244, fill=white, width=28)
    draw.arc((630, 278, 872, 635), -64, 62, fill=white, width=28)
    draw.arc((185, 200, 605, 750), 116, 258, fill=gold, width=28)
    draw.arc((595, 200, 1015, 750), -78, 64, fill=gold, width=28)
    draw.ellipse((566, 188, 634, 256), fill=red)

    centered_text(draw, (600, 925), "POWER", font(158, True), white)
    centered_text(draw, (600, 1050), "TV", font(118, True), gold)
    img.save(ASSETS / "logo-power-tv.png")


def make_thumbnail() -> None:
    img = Image.new("RGB", (1280, 720), "#061f1a")
    draw = ImageDraw.Draw(img)
    draw.rectangle((0, 0, 1280, 720), fill="#061f1a")
    draw.polygon([(0, 0), (730, 0), (0, 720)], fill="#0d6b4b")
    draw.rectangle((0, 635, 1280, 720), fill="#e63946")
    draw.text((60, 110), "POWER TV", font=font(92, True), fill="#ffffff")
    draw.text((64, 212), "News With Purpose", font=font(44, True), fill="#d8a82f")
    draw.text((64, 302), "Daily Muslim community news", font=font(48, True), fill="#ffffff")
    draw.text((64, 370), "Canada • USA • Bangladesh • Palestine", font=font(34, True), fill="#f5f7f3")
    logo = Image.open(ASSETS / "logo-power-tv.png").resize((250, 250), Image.LANCZOS)
    img.paste(logo, (940, 132))
    draw.text((60, 658), "SUBSCRIBE • FOLLOW • SHARE", font=font(34, True), fill="#ffffff")
    img.save(ASSETS / "youtube-thumbnail-launch.png")


def make_flyer() -> None:
    img = Image.new("RGB", (1200, 1800), "#f7f8f2")
    draw = ImageDraw.Draw(img)
    deep = "#061f1a"
    green = "#0d6b4b"
    gold = "#d8a82f"
    red = "#e63946"

    draw.rectangle((0, 0, 1200, 250), fill=deep)
    logo = Image.open(ASSETS / "logo-power-tv.png").resize((170, 170), Image.LANCZOS)
    img.paste(logo, (70, 40))
    draw.text((270, 62), "POWER TV", font=font(88, True), fill="#ffffff")
    draw.text((274, 160), "News With Purpose", font=font(38, True), fill=gold)

    draw.text((90, 330), "Daily Muslim community news", font=font(62, True), fill=deep)
    draw.text((90, 410), "Canada • USA • Bangladesh • Palestine • The Ummah", font=font(34, True), fill=green)
    draw.rectangle((90, 500, 1110, 512), fill=gold)

    lines = [
        "Verified short news",
        "Community safety updates",
        "Palestine Watch",
        "Bangladesh Desk",
        "Dawah-minded reporting",
    ]
    y = 585
    for line in lines:
        draw.rounded_rectangle((90, y, 1110, y + 92), radius=12, outline="#d8ded5", width=3)
        draw.ellipse((122, y + 31, 152, y + 61), fill=red)
        draw.text((178, y + 24), line, font=font(34, True), fill=deep)
        y += 118

    qr_img = Image.open(ASSETS / "qr-subscribe.png").resize((410, 410), Image.LANCZOS)
    img.paste(qr_img, (395, 1180))
    draw.text((310, 1640), "SCAN TO SUBSCRIBE", font=font(58, True), fill=red)
    draw.text((312, 1712), "YouTube • Facebook • Verified news tips", font=font(31, True), fill=deep)
    img.save(ASSETS / "power-tv-display-flyer.png")


def main() -> None:
    ASSETS.mkdir(parents=True, exist_ok=True)
    OUTPUTS.mkdir(parents=True, exist_ok=True)
    make_qr()
    make_logo_png()
    make_thumbnail()
    make_flyer()
    (ASSETS / "qr-target.txt").write_text(SUBSCRIBE_URL + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()


