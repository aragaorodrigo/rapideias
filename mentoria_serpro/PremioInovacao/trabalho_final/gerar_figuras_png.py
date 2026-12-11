from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


OUT_DIR = Path(__file__).parent / "figuras"
OUT_DIR.mkdir(exist_ok=True)


def load_font(size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        "arial.ttf",
        "segoeui.ttf",
        "calibri.ttf",
    ]
    for name in candidates:
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    return ImageFont.load_default()


def draw_node(draw: ImageDraw.ImageDraw, box, text: str, font, fill="#F8FAFC", outline="#64748B"):
    x1, y1, x2, y2 = box
    draw.rounded_rectangle(box, radius=14, fill=fill, outline=outline, width=2)

    # Center text in the box (supports line breaks).
    bbox = draw.multiline_textbbox((0, 0), text, font=font, align="center", spacing=4)
    tw = bbox[2] - bbox[0]
    th = bbox[3] - bbox[1]
    tx = x1 + (x2 - x1 - tw) / 2
    ty = y1 + (y2 - y1 - th) / 2
    draw.multiline_text((tx, ty), text, font=font, fill="#0F172A", align="center", spacing=4)


def arrow_right(draw: ImageDraw.ImageDraw, x1, y1, x2, y2, color="#334155", width=4):
    draw.line((x1, y1, x2, y2), fill=color, width=width)
    arrow = 12
    draw.polygon(
        [
            (x2, y2),
            (x2 - arrow, y2 - 7),
            (x2 - arrow, y2 + 7),
        ],
        fill=color,
    )


def draw_pdca(path: Path):
    width, height = 1800, 300
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    font = load_font(28)

    labels = ["Planejar", "Executar", "Avaliar", "Aprender", "Nova\nturma"]
    node_w, node_h = 260, 110
    gap = 70
    start_x = 70
    y = 95

    boxes = []
    x = start_x
    for label in labels:
        box = (x, y, x + node_w, y + node_h)
        draw_node(draw, box, label, font)
        boxes.append(box)
        x += node_w + gap

    for i in range(len(boxes) - 1):
        a = boxes[i]
        b = boxes[i + 1]
        arrow_right(draw, a[2], (a[1] + a[3]) // 2, b[0], (b[1] + b[3]) // 2)

    # Close the cycle: return arrow from last to first above the line.
    top_y = y - 40
    last = boxes[-1]
    first = boxes[0]
    color = "#334155"
    draw.line((last[2] - 20, y + node_h // 2, last[2] + 35, y + node_h // 2), fill=color, width=4)
    draw.line((last[2] + 35, y + node_h // 2, last[2] + 35, top_y), fill=color, width=4)
    draw.line((last[2] + 35, top_y, first[0] - 35, top_y), fill=color, width=4)
    draw.line((first[0] - 35, top_y, first[0] - 35, y + node_h // 2), fill=color, width=4)
    arrow_right(draw, first[0] - 35, y + node_h // 2, first[0], y + node_h // 2, color=color, width=4)

    img.save(path, "PNG")


def draw_jornada(path: Path):
    width, height = 2500, 320
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    font = load_font(26)

    labels = [
        "Diagnostico",
        "Trilha",
        "Mentoria",
        "Aplicacao\npratica",
        "Certificacao",
        "Comunidade\nSerpro",
        "Mentor do\nfuturo",
    ]

    node_w, node_h = 270, 120
    gap = 55
    start_x = 45
    y = 100

    boxes = []
    x = start_x
    for label in labels:
        box = (x, y, x + node_w, y + node_h)
        draw_node(draw, box, label, font)
        boxes.append(box)
        x += node_w + gap

    for i in range(len(boxes) - 1):
        a = boxes[i]
        b = boxes[i + 1]
        arrow_right(draw, a[2], (a[1] + a[3]) // 2, b[0], (b[1] + b[3]) // 2)

    img.save(path, "PNG")


def main():
    pdca_path = OUT_DIR / "figura-pdca-horizontal.png"
    jornada_path = OUT_DIR / "figura-jornada-horizontal.png"

    draw_pdca(pdca_path)
    draw_jornada(jornada_path)

    print(f"Gerado: {pdca_path}")
    print(f"Gerado: {jornada_path}")


if __name__ == "__main__":
    main()
