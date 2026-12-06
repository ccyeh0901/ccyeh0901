#!/usr/bin/env python3
"""產生《箴言牌》A4 列印檔。

五十二張，二十六則基督信仰箴言各兩張。
每張左右各一個色塊，可玩記憶配對，也可玩色塊接龍。

    python3 cards/build_proverb_cards.py

輸出：cards/箴言牌.docx（A4，每頁 3×3）。
"""

from __future__ import annotations

import os
import random
import urllib.request
from collections import defaultdict
from itertools import combinations

from PIL import Image, ImageDraw, ImageFilter, ImageFont
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

ROOT = os.path.dirname(os.path.abspath(__file__))
FONT_DIR = os.environ.get("PROVERB_FONT_DIR", "/tmp/fonts")
PREVIEW_DIR = os.environ.get("PROVERB_PREVIEW_DIR", "/tmp/proverb-cards/preview")
DOCX_PATH = os.path.join(ROOT, "箴言牌.docx")

PAGE_W, PAGE_H = 2480, 3508  # A4 @ 300 dpi
CARD_W, CARD_H = 736, 1032
GUTTER = 24
GRID_X = (PAGE_W - (CARD_W * 3 + GUTTER * 2)) // 2
GRID_Y = 120

CREAM = (251, 246, 238)
CREAM_DEEP = (245, 236, 222)
INK = (48, 34, 28)
WINE = (112, 42, 52)
WINE_DEEP = (86, 30, 40)
GOLD = (168, 124, 58)
GOLD_SOFT = (212, 180, 122)
CITATION = (128, 104, 82)
WHITE = (255, 252, 247)
PAGE_WHITE = (255, 255, 255)
RULE = (196, 186, 176)

# 紅、藍、綠、咖啡、紫，加上可接任何顏色的彩色。
COLORS = {
    "R": {"name": "紅", "mark": "紅", "rgb": (196, 64, 60)},
    "B": {"name": "藍", "mark": "藍", "rgb": (36, 112, 196)},
    "G": {"name": "綠", "mark": "綠", "rgb": (32, 140, 84)},
    "C": {"name": "咖啡", "mark": "咖", "rgb": (138, 86, 48)},
    "P": {"name": "紫", "mark": "紫", "rgb": (126, 62, 168)},
    "W": {"name": "彩色", "mark": "彩", "rgb": None},
}
RAINBOW = (
    (196, 64, 60),
    (214, 122, 42),
    (214, 176, 54),
    (32, 140, 84),
    (36, 112, 196),
    (126, 62, 168),
)
ORDER = ("R", "B", "G", "C", "P", "W")

PROVERBS = [
    {
        "id": 1,
        "lines": ["聖子的愛", "是永恆的愛"],
        "full": "聖子的愛是永恆的愛",
        "ref": None,
        "note": "題句",
    },
    {
        "id": 2,
        "lines": ["神愛世人", "甚至賜下獨生子"],
        "full": "神愛世人，甚至賜下獨生子",
        "ref": "約翰福音 3:16",
    },
    {
        "id": 3,
        "lines": ["你們要彼此相愛"],
        "full": "你們要彼此相愛",
        "ref": "約翰福音 15:12",
    },
    {
        "id": 4,
        "lines": ["耶和華是", "我的牧者"],
        "full": "耶和華是我的牧者",
        "ref": "詩篇 23:1",
    },
    {
        "id": 5,
        "lines": ["應當一無掛慮"],
        "full": "應當一無掛慮",
        "ref": "腓立比書 4:6",
    },
    {
        "id": 6,
        "lines": ["我靠著那", "加給我力量的", "凡事都能做"],
        "full": "我靠著那加給我力量的，凡事都能做",
        "ref": "腓立比書 4:13",
    },
    {
        "id": 7,
        "lines": ["愛是恆久忍耐", "又有恩慈"],
        "full": "愛是恆久忍耐，又有恩慈",
        "ref": "哥林多前書 13:4",
    },
    {
        "id": 8,
        "lines": ["先求祂的國", "和祂的義"],
        "full": "先求祂的國和祂的義",
        "ref": "馬太福音 6:33",
    },
    {
        "id": 9,
        "lines": ["耶和華是", "我的亮光", "是我的拯救"],
        "full": "耶和華是我的亮光，是我的拯救",
        "ref": "詩篇 27:1",
    },
    {
        "id": 10,
        "lines": ["到我這裡來", "我就使你們", "得安息"],
        "full": "到我這裡來，我就使你們得安息",
        "ref": "馬太福音 11:28",
    },
    {
        "id": 11,
        "lines": ["信就是", "所望之事的實底", "是未見之事的確據"],
        "full": "信就是所望之事的實底，是未見之事的確據",
        "ref": "希伯來書 11:1",
    },
    {
        "id": 12,
        "lines": ["你們要靠主", "常常喜樂"],
        "full": "你們要靠主常常喜樂",
        "ref": "腓立比書 4:4",
    },
    {
        "id": 13,
        "lines": ["神就是愛"],
        "full": "神就是愛",
        "ref": "約翰一書 4:8",
    },
    {
        "id": 14,
        "lines": ["你們的光", "也當這樣照在人前"],
        "full": "你們的光也當這樣照在人前",
        "ref": "馬太福音 5:16",
    },
    {
        "id": 15,
        "lines": ["我將我的平安", "賜給你們"],
        "full": "我將我的平安賜給你們",
        "ref": "約翰福音 14:27",
    },
    {
        "id": 16,
        "lines": ["尋找，就尋見", "叩門就給你們開門"],
        "full": "尋找，就尋見；叩門，就給你們開門",
        "ref": "馬太福音 7:7",
    },
    {
        "id": 17,
        "lines": ["敬畏耶和華", "是智慧的開端"],
        "full": "敬畏耶和華是智慧的開端",
        "ref": "箴言 9:10",
    },
    {
        "id": 18,
        "lines": ["你的話是", "我腳前的燈", "是我路上的光"],
        "full": "你的話是我腳前的燈，是我路上的光",
        "ref": "詩篇 119:105",
    },
    {
        "id": 19,
        "lines": ["凡事都有定期", "天下萬務都有定時"],
        "full": "凡事都有定期，天下萬務都有定時",
        "ref": "傳道書 3:1",
    },
    {
        "id": 20,
        "lines": ["你們饒恕人的過犯", "天父也必饒恕你們"],
        "full": "你們饒恕人的過犯，天父也必饒恕你們",
        "ref": "馬太福音 6:14",
    },
    {
        "id": 21,
        "lines": ["兩個人", "總比一個人好"],
        "full": "兩個人總比一個人好",
        "ref": "傳道書 4:9",
    },
    {
        "id": 22,
        "lines": ["在指望中要喜樂", "在患難中要忍耐"],
        "full": "在指望中要喜樂，在患難中要忍耐",
        "ref": "羅馬書 12:12",
    },
    {
        "id": 23,
        "lines": ["我就是", "道路、真理、生命"],
        "full": "我就是道路、真理、生命",
        "ref": "約翰福音 14:6",
    },
    {
        "id": 24,
        "lines": ["你們要常在我裡面", "我也常在你們裡面"],
        "full": "你們要常在我裡面，我也常在你們裡面",
        "ref": "約翰福音 15:4",
    },
    {
        "id": 25,
        "lines": ["凡事謝恩"],
        "full": "凡事謝恩",
        "ref": "帖撒羅尼迦前書 5:18",
    },
    {
        "id": 26,
        "lines": ["溫柔的人有福了"],
        "full": "溫柔的人有福了",
        "ref": "馬太福音 5:5",
    },
]


def ensure_fonts():
    os.makedirs(FONT_DIR, exist_ok=True)
    files = {
        "NotoSerifTC.ttf": "https://github.com/google/fonts/raw/main/ofl/notoseriftc/NotoSerifTC%5Bwght%5D.ttf",
        "NotoSansTC.ttf": "https://github.com/google/fonts/raw/main/ofl/notosanstc/NotoSansTC%5Bwght%5D.ttf",
    }
    paths = {}
    for name, url in files.items():
        path = os.path.join(FONT_DIR, name)
        if not os.path.exists(path) or os.path.getsize(path) < 100_000:
            urllib.request.urlretrieve(url, path)
        paths[name] = path
    return paths["NotoSerifTC.ttf"], paths["NotoSansTC.ttf"]


SERIF_PATH, SANS_PATH = ensure_fonts()


def font_serif(size, weight=640):
    font = ImageFont.truetype(SERIF_PATH, size)
    font.set_variation_by_axes([weight])
    return font


def font_sans(size, weight=500):
    font = ImageFont.truetype(SANS_PATH, size)
    font.set_variation_by_axes([weight])
    return font


def text_width(font, text, tracking=0):
    if not text:
        return 0
    width = sum(font.getlength(ch) for ch in text)
    if len(text) > 1 and tracking:
        width += tracking * (len(text) - 1)
    return width


def draw_tracked(draw, xy, text, font, fill, tracking=0, anchor="mt"):
    if anchor != "mt":
        raise ValueError(anchor)
    widths = [font.getlength(ch) for ch in text]
    total = sum(widths) + tracking * max(0, len(text) - 1)
    x = xy[0] - total / 2
    y = xy[1]
    for ch, w in zip(text, widths):
        draw.text((x, y), ch, font=font, fill=fill, anchor="lt")
        x += w + tracking


def draw_diamond(draw, cx, cy, r, fill):
    draw.polygon([(cx, cy - r), (cx + r, cy), (cx, cy + r), (cx - r, cy)], fill=fill)


def draw_cross(draw, cx, cy, color, scale=1.0):
    """Latin cross. cy is the visual center. The upright is clearly longer than the arms."""
    height = int(78 * scale)
    thick = max(5, int(9 * scale))
    arm = int(17 * scale)
    top = cy - int(height * 0.50)
    draw.rectangle(
        [cx - thick / 2, top, cx + thick / 2, top + height],
        fill=color,
    )
    bar_y = top + height * 0.30
    draw.rectangle(
        [cx - arm, bar_y - thick / 2, cx + arm, bar_y + thick / 2],
        fill=color,
    )


def draw_ornament(draw, cx, y, color, half=78):
    draw.line([(cx - half, y), (cx - 16, y)], fill=color, width=2)
    draw.line([(cx + 16, y), (cx + half, y)], fill=color, width=2)
    draw_diamond(draw, cx, y, 5, color)


def make_pill(w, h, key):
    radius = w // 2
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    if key == "W":
        bands = len(RAINBOW)
        for i, col in enumerate(RAINBOW):
            y0 = int(round(i * h / bands))
            y1 = int(round((i + 1) * h / bands)) + 1
            draw.rectangle([0, y0, w, y1], fill=col + (255,))
    else:
        draw.rectangle([0, 0, w, h], fill=COLORS[key]["rgb"] + (255,))
    mask = Image.new("L", (w, h), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, w - 1, h - 1], radius=radius, fill=255)
    img.putalpha(mask)
    return img


def fit_proverb(lines, max_w):
    """Pick a size that fits every line, leaving a little air beside the color bars."""
    safe = max_w - 20
    for size in range(74, 52, -1):
        font = font_serif(size, 650)
        tracking = 2 if size >= 66 else 0
        if all(text_width(font, line, tracking) <= safe for line in lines):
            return font, tracking
    font = font_serif(52, 650)
    return font, 0


def draw_card_front(card):
    img = Image.new("RGBA", (CARD_W, CARD_H), CREAM + (255,))
    draw = ImageDraw.Draw(img)

    draw.rounded_rectangle(
        [14, 14, CARD_W - 15, CARD_H - 15],
        radius=28,
        outline=WINE + (255,),
        width=4,
    )
    draw.rounded_rectangle(
        [26, 26, CARD_W - 27, CARD_H - 27],
        radius=20,
        outline=GOLD + (255,),
        width=2,
    )

    pill_w = 78
    pill_top = 168
    pill_h = CARD_H - 168 - 150
    radius = pill_w // 2
    left_x = 30
    right_x = CARD_W - 30 - pill_w

    def place_pill(x, key):
        shadow = Image.new("RGBA", (pill_w + 16, pill_h + 16), (0, 0, 0, 0))
        ImageDraw.Draw(shadow).rounded_rectangle(
            [4, 4, pill_w + 8, pill_h + 10],
            radius=radius,
            fill=(70, 42, 28, 55),
        )
        shadow = shadow.filter(ImageFilter.GaussianBlur(5))
        img.alpha_composite(shadow, (x - 6, pill_top + 2))
        img.alpha_composite(make_pill(pill_w, pill_h, key), (x, pill_top))
        mark = COLORS[key]["mark"]
        label_font = font_sans(38, 700)
        cx = x + pill_w / 2
        cy = pill_top + pill_h - radius - 28
        for dx, dy in ((0, 1), (1, 0), (0, -1), (-1, 0)):
            draw.text((cx + dx, cy + dy), mark, font=label_font, fill=(40, 18, 16, 110), anchor="mm")
        draw.text((cx, cy), mark, font=label_font, fill=WHITE + (255,), anchor="mm")

    place_pill(left_x, card["left"])
    place_pill(right_x, card["right"])

    text_left = left_x + pill_w + 22
    text_right = right_x - 22
    max_w = text_right - text_left
    lines = card["proverb"]["lines"]
    font, tracking = fit_proverb(lines, max_w)
    ref = card["proverb"]["ref"]
    ref_font = font_sans(30, 500)
    line_h = int(font.size * 1.22)
    text_h = line_h * len(lines)
    cross_h = 86
    block_h = cross_h + 18 + 18 + 26 + text_h + (40 if ref else 18)
    y = (CARD_H - block_h) / 2 - 8
    cx = CARD_W / 2

    draw_cross(draw, cx, y + 30, WINE + (255,), scale=1.05)
    y += cross_h + 8
    draw_ornament(draw, cx, y, GOLD + (255,), half=min(86, max_w / 2 - 10))
    y += 28
    for line in lines:
        draw_tracked(draw, (cx, y), line, font, INK + (255,), tracking=tracking)
        y += line_h
    y += 8
    if ref:
        draw.text((cx, y), ref, font=ref_font, fill=CITATION + (255,), anchor="mt")
    else:
        draw_diamond(draw, cx, y + 10, 5, GOLD + (255,))

    return img.convert("RGB")


def draw_card_back():
    img = Image.new("RGBA", (CARD_W, CARD_H), WINE_DEEP + (255,))
    pattern = Image.new("RGBA", (CARD_W, CARD_H), (0, 0, 0, 0))
    pd = ImageDraw.Draw(pattern)
    step = 56
    for y in range(step // 2, CARD_H, step):
        for x in range(step // 2, CARD_W, step):
            draw_diamond(pd, x, y, 3, (255, 236, 214, 28))
    img.alpha_composite(pattern)

    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle(
        [22, 22, CARD_W - 23, CARD_H - 23],
        radius=30,
        outline=GOLD + (255,),
        width=4,
    )
    draw.rounded_rectangle(
        [38, 38, CARD_W - 39, CARD_H - 39],
        radius=22,
        outline=GOLD_SOFT + (255,),
        width=2,
    )
    for cx, cy in ((78, 78), (CARD_W - 78, 78), (78, CARD_H - 78), (CARD_W - 78, CARD_H - 78)):
        draw_diamond(draw, cx, cy, 8, GOLD + (255,))

    cx = CARD_W / 2
    cy = CARD_H / 2 - 70
    draw.ellipse([cx - 148, cy - 148, cx + 148, cy + 148], outline=GOLD + (255,), width=4)
    draw.ellipse([cx - 126, cy - 126, cx + 126, cy + 126], fill=CREAM + (255,))
    draw_cross(draw, cx, cy + 8, WINE + (255,), scale=2.15)

    title_y = cy + 176
    draw.text((cx, title_y), "箴言牌", font=font_serif(78, 700), fill=CREAM + (255,), anchor="mt")
    draw_ornament(draw, cx, title_y + 108, GOLD + (255,), half=100)
    draw.text(
        (cx, title_y + 128),
        "記憶配對   ·   色塊接龍",
        font=font_sans(28, 500),
        fill=GOLD_SOFT + (255,),
        anchor="mt",
    )
    return img.convert("RGB")


def empty_cell():
    img = Image.new("RGB", (CARD_W, CARD_H), PAGE_WHITE)
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle(
        [18, 18, CARD_W - 19, CARD_H - 19],
        radius=28,
        outline=RULE,
        width=2,
    )
    draw.text(
        (CARD_W / 2, CARD_H / 2 - 24),
        "本格無牌",
        font=font_sans(48, 600),
        fill=(186, 176, 166),
        anchor="mm",
    )
    draw.text(
        (CARD_W / 2, CARD_H / 2 + 40),
        "裁下後可丟棄",
        font=font_sans(32, 500),
        fill=(196, 188, 180),
        anchor="mm",
    )
    return img


def cell_origin(col, row):
    return GRID_X + col * (CARD_W + GUTTER), GRID_Y + row * (CARD_H + GUTTER)


def draw_crop_marks(draw):
    """Ticks at every card edge, sitting in the outer margin."""
    length = 34
    gap = 10
    color = (176, 166, 156)
    xs = []
    ys = []
    for i in range(3):
        x, y = cell_origin(i, 0)
        xs.extend((x, x + CARD_W))
        _, yy = cell_origin(0, i)
        ys.extend((yy, yy + CARD_H))
    ys_unique = []
    for y in ys:
        if not ys_unique or abs(y - ys_unique[-1]) > 2:
            ys_unique.append(y)
    xs_unique = []
    for x in xs:
        if not xs_unique or abs(x - xs_unique[-1]) > 2:
            xs_unique.append(x)

    top = GRID_Y
    bottom = GRID_Y + 3 * CARD_H + 2 * GUTTER
    left = GRID_X
    right = GRID_X + 3 * CARD_W + 2 * GUTTER
    for x in xs_unique:
        draw.line([(x, top - gap - length), (x, top - gap)], fill=color, width=2)
        draw.line([(x, bottom + gap), (x, bottom + gap + length)], fill=color, width=2)
    for y in ys_unique:
        draw.line([(left - gap - length, y), (left - gap, y)], fill=color, width=2)
        draw.line([(right + gap, y), (right + gap + length, y)], fill=color, width=2)


def draw_gutters(draw):
    """A cut guide down the middle of each white channel."""
    color = (210, 202, 194)
    for col in range(2):
        x = GRID_X + (col + 1) * CARD_W + col * GUTTER + GUTTER / 2
        y0 = GRID_Y
        y1 = GRID_Y + 3 * CARD_H + 2 * GUTTER
        y = y0 + 8
        while y < y1 - 8:
            draw.line([(x, y), (x, min(y + 14, y1 - 8))], fill=color, width=2)
            y += 24
    for row in range(2):
        y = GRID_Y + (row + 1) * CARD_H + row * GUTTER + GUTTER / 2
        x0 = GRID_X
        x1 = GRID_X + 3 * CARD_W + 2 * GUTTER
        x = x0 + 8
        while x < x1 - 8:
            draw.line([(x, y), (min(x + 14, x1 - 8), y)], fill=color, width=2)
            x += 24


def compose_sheet(cells, footer):
    page = Image.new("RGB", (PAGE_W, PAGE_H), PAGE_WHITE)
    for i, cell in enumerate(cells):
        col, row = i % 3, i // 3
        x, y = cell_origin(col, row)
        page.paste(cell, (x, y))
    draw = ImageDraw.Draw(page)
    draw_gutters(draw)
    draw_crop_marks(draw)
    draw.text(
        (PAGE_W / 2, PAGE_H - 118),
        footer,
        font=font_sans(32, 500),
        fill=(132, 118, 106),
        anchor="mm",
    )
    return page


def build_deck(seed=26):
    rng = random.Random(seed)
    colors = ["R", "B", "G", "C", "P"]
    dominoes = []
    for color in colors:
        dominoes += [(color, color)] * 3
    for a, b in combinations(colors, 2):
        dominoes += [(a, b)] * 3
    for color in colors:
        dominoes.append(("W", color))
    dominoes += [("W", "W")] * 2
    if len(dominoes) != 52:
        raise RuntimeError(len(dominoes))

    groups = defaultdict(list)
    for domino in dominoes:
        groups[tuple(sorted(domino))].append(domino)
    remaining = {sig: len(items) for sig, items in groups.items()}
    signatures = list(groups)
    pairs = []

    def search(index):
        if index == 26:
            return True
        options = [sig for sig in signatures if remaining[sig] > 0]
        options.sort(key=lambda sig: remaining[sig], reverse=True)
        for i, left in enumerate(options):
            for right in options[i + 1 :]:
                remaining[left] -= 1
                remaining[right] -= 1
                pairs.append((left, right))
                if search(index + 1):
                    return True
                pairs.pop()
                remaining[left] += 1
                remaining[right] += 1
        return False

    if not search(0):
        raise RuntimeError("無法為二十六則箴言配到彼此不同的色塊")

    order = PROVERBS[:]
    rng.shuffle(order)
    cards = []
    for proverb, (sig_a, sig_b) in zip(order, pairs):
        for sig in (sig_a, sig_b):
            domino = list(groups[sig].pop())
            if rng.random() < 0.5:
                domino.reverse()
            cards.append({"proverb": proverb, "left": domino[0], "right": domino[1]})
    cards.sort(key=lambda card: (card["proverb"]["id"], card["left"], card["right"]))
    validate_deck(cards)
    return cards


def validate_deck(cards):
    if len(cards) != 52:
        raise RuntimeError("牌數不是 52")
    counts = defaultdict(int)
    seen = defaultdict(list)
    for card in cards:
        counts[card["proverb"]["id"]] += 1
        seen[card["proverb"]["id"]].append(tuple(sorted((card["left"], card["right"]))))
    for proverb in PROVERBS:
        if counts[proverb["id"]] != 2:
            raise RuntimeError(f"箴言 {proverb['id']} 不是兩張")
        if seen[proverb["id"]][0] == seen[proverb["id"]][1]:
            raise RuntimeError(f"箴言 {proverb['id']} 的兩張色塊相同")
    tally = defaultdict(int)
    for card in cards:
        tally[tuple(sorted((card["left"], card["right"])))] += 1
    colors = ["R", "B", "G", "C", "P"]
    for color in colors:
        if tally[(color, color)] != 3:
            raise RuntimeError(f"同色 {color} 應為 3 張")
        if tally[tuple(sorted(("W", color)))] != 1:
            raise RuntimeError(f"彩色＋{color} 應為 1 張")
    for a, b in combinations(colors, 2):
        if tally[tuple(sorted((a, b)))] != 3:
            raise RuntimeError(f"{a}/{b} 應為 3 張，實際 {tally[tuple(sorted((a, b)))]}")
    if tally[("W", "W")] != 2:
        raise RuntimeError("雙彩色應為 2 張")


def wrap_text(text, font, max_w):
    lines = []
    for para in text.split("\n"):
        if para == "":
            lines.append("")
            continue
        current = ""
        for ch in para:
            trial = current + ch
            if font.getlength(trial) <= max_w:
                current = trial
            else:
                if current:
                    lines.append(current)
                current = ch
        if current:
            lines.append(current)
    return lines


class Sheet:
    def __init__(self):
        self.image = Image.new("RGB", (PAGE_W, PAGE_H), PAGE_WHITE)
        self.draw = ImageDraw.Draw(self.image)
        self.x = 280
        self.w = PAGE_W - 560
        self.y = 0

    def footer(self, text):
        self.draw.text(
            (PAGE_W / 2, PAGE_H - 90),
            text,
            font=font_sans(30, 500),
            fill=(132, 118, 106),
            anchor="mm",
        )

    def ensure(self):
        if self.y > PAGE_H - 150:
            raise RuntimeError(f"說明頁超出紙張：y={self.y}")


def draw_rules_pages():
    page1 = Sheet()
    d = page1.draw
    d.rectangle([0, 0, PAGE_W, 430], fill=WINE)
    d.rectangle([0, 430, PAGE_W, 442], fill=GOLD)
    d.text(
        (PAGE_W / 2, 78),
        "基督信仰    ·    五十二張",
        font=font_sans(34, 500),
        fill=GOLD_SOFT,
        anchor="mt",
    )
    d.text((PAGE_W / 2, 130), "箴言牌", font=font_serif(132, 700), fill=CREAM, anchor="mt")
    d.text(
        (PAGE_W / 2, 310),
        "記憶配對　　與　　色塊接龍",
        font=font_sans(40, 500),
        fill=WHITE,
        anchor="mt",
    )
    page1.y = 500

    def paragraph(text, size=42, color=INK, weight=500, gap=16, indent=0, width=None):
        font = font_sans(size, weight)
        lines = wrap_text(text, font, (width or page1.w) - indent)
        lh = int(size * 1.55)
        for line in lines:
            page1.draw.text((page1.x + indent, page1.y), line, font=font, fill=color, anchor="lt")
            page1.y += lh
        page1.y += gap
        return len(lines)

    def heading(text):
        page1.y += 18
        page1.draw.text((page1.x, page1.y), text, font=font_serif(58, 700), fill=WINE, anchor="lt")
        page1.y += 74
        page1.draw.line([(page1.x, page1.y), (page1.x + 240, page1.y)], fill=GOLD, width=3)
        page1.y += 26

    def step(number, text):
        font = font_sans(40, 500)
        lines = wrap_text(text, font, page1.w - 84)
        lh = 62
        block = max(64, lh * len(lines))
        cy = page1.y + 26
        page1.draw.ellipse([page1.x, cy - 26, page1.x + 52, cy + 26], fill=WINE)
        page1.draw.text((page1.x + 26, cy), str(number), font=font_sans(30, 700), fill=CREAM, anchor="mm")
        for i, line in enumerate(lines):
            page1.draw.text((page1.x + 74, page1.y + i * lh), line, font=font, fill=INK, anchor="lt")
        page1.y += block + 16

    def callout(text):
        font = font_sans(36, 600)
        lines = wrap_text(text, font, page1.w - 64)
        lh = 54
        height = 36 + lh * len(lines)
        box = [page1.x, page1.y, page1.x + page1.w, page1.y + height]
        page1.draw.rounded_rectangle(box, radius=16, fill=CREAM_DEEP)
        page1.draw.rectangle([page1.x, page1.y, page1.x + 10, page1.y + height], fill=WINE)
        for i, line in enumerate(lines):
            page1.draw.text((page1.x + 36, page1.y + 18 + i * lh), line, font=font, fill=WINE_DEEP, anchor="lt")
        page1.y += height + 20

    paragraph("同一副牌，可以玩兩種遊戲。中間是箴言，左右是色塊。", size=44, weight=600, gap=8)
    paragraph("全副五十二張，二十六則箴言，每一則剛好兩張。兩張寫著同一句，就是一對。")

    heading("六種色塊")
    swatch_top = page1.y
    swatch_h = 250
    swatch_w = 86
    gap = (page1.w - swatch_w * 6) // 5
    for i, key in enumerate(ORDER):
        x = page1.x + i * (swatch_w + gap)
        pill = make_pill(swatch_w, swatch_h, key)
        page1.image.paste(pill, (x, swatch_top), pill)
        mark_font = font_sans(36, 700)
        page1.draw.text(
            (x + swatch_w / 2, swatch_top + swatch_h - 62),
            COLORS[key]["mark"],
            font=mark_font,
            fill=WHITE,
            anchor="mm",
        )
        page1.draw.text(
            (x + swatch_w / 2, swatch_top + swatch_h + 18),
            COLORS[key]["name"],
            font=font_sans(32, 600),
            fill=INK,
            anchor="mt",
        )
    page1.y = swatch_top + swatch_h + 78
    callout("彩色可以跟任何色塊相連。色塊上的白字是顏色名稱，認字或認顏色都可以。")

    heading("玩法一　記憶配對")
    paragraph("翻到同一句箴言，就收成自己的。")
    for n, text in enumerate(
        [
            "把五十二張洗勻，全部背面朝上排好。",
            "輪流翻開任意兩張。",
            "兩句箴言一樣，就收起來，歸自己，並可以再翻一次。",
            "兩句不一樣，就蓋回原來的位置，換下一個人。",
            "全部配完以後，收走比較多對的人獲勝。",
        ],
        start=1,
    ):
        step(n, text)
    callout("配對只看中間的箴言。左右色塊不一樣，也一樣可以收成一對。同一句的兩張牌，色塊故意做成不同。")

    heading("玩法二　色塊接龍")
    paragraph("誰先把手上的牌全部打完，誰就贏。適合二到六人。")
    for n, text in enumerate(
        [
            "洗牌。每人發五張，剩下的蓋著，疊在中間當牌庫。",
            "猜拳決定順序。第一個人翻開牌庫最上面一張，放在桌上當起點。這張牌的左邊和右邊，都是開放端。",
            "下一個人如果手中有接得上的牌，就打出一張，讓相同的色塊靠在一起。牌可以左右調轉。",
            "如果手中沒有能接的牌，就翻牌庫一張。翻到接得上的，立刻接上去；接不上的，收進自己的手牌。",
            "換下一個人，用同樣的方式繼續。",
            "彩色可以接任何顏色，任何顏色也可以接彩色。",
            "只能接在整條龍的左右兩個開放端。中間已經靠在一起的地方，不能再接。",
            "誰先把自己的手牌全部打完，就是第一名。",
        ],
        start=1,
    ):
        step(n, text)
    paragraph("還想比出第二名、第三名，其他人就繼續。牌庫用完以後，輪到的人如果接不上，就跳過。", size=38, color=CITATION)
    page1.ensure()
    page1.footer("箴言牌　·　說明 1 / 2　·　檔案第 1 頁")

    page2 = Sheet()
    d2 = page2.draw
    d2.rectangle([0, 0, PAGE_W, 210], fill=WINE)
    d2.rectangle([0, 210, PAGE_W, 220], fill=GOLD)
    d2.text((PAGE_W / 2, 48), "箴言牌", font=font_serif(72, 700), fill=CREAM, anchor="mt")
    d2.text(
        (PAGE_W / 2, 138),
        "怎麼相接　·　怎麼列印　·　二十六則",
        font=font_sans(34, 500),
        fill=GOLD_SOFT,
        anchor="mt",
    )
    page2.y = 270
    page2.draw.text((page2.x, page2.y), "色塊怎麼接", font=font_serif(52, 700), fill=WINE, anchor="lt")
    page2.y += 74

    demo = [
        ("B", "C", ["神就是愛"]),
        ("C", "G", ["凡事謝恩"]),
        ("W", "P", ["彼此相愛"]),
    ]
    mini_w, mini_h = 280, 400
    chain_w = mini_w * 3
    chain_x = page2.x + (page2.w - chain_w) // 2
    chain_y = page2.y
    for i, (left, right, lines) in enumerate(demo):
        mini = draw_mini(lines, left, right, mini_w, mini_h)
        page2.image.paste(mini, (chain_x + i * mini_w, chain_y))
    for seam, label in ((1, "咖接咖"), (2, "彩接綠")):
        sx = chain_x + seam * mini_w
        page2.draw.rounded_rectangle(
            [sx - 58, chain_y + mini_h - 18, sx + 58, chain_y + mini_h + 24],
            radius=16,
            fill=WINE,
        )
        page2.draw.text(
            (sx, chain_y + mini_h + 3),
            label,
            font=font_sans(26, 700),
            fill=CREAM,
            anchor="mm",
        )
    page2.y = chain_y + mini_h + 52
    page2.draw.text(
        (page2.x, page2.y),
        "左邊兩張，咖啡靠咖啡，就可以接上。右邊的彩色，也可以靠著綠色接上去。",
        font=font_sans(36, 500),
        fill=INK,
        anchor="lt",
    )
    page2.y += 56
    page2.draw.text(
        (page2.x, page2.y),
        "牌可以左右調轉。接上去以後，新露出來的那一端，就是下一個開放端。",
        font=font_sans(36, 500),
        fill=INK,
        anchor="lt",
    )
    page2.y += 72

    page2.draw.text((page2.x, page2.y), "列印與裁切", font=font_serif(52, 700), fill=WINE, anchor="lt")
    page2.y += 74
    notes = [
        "這份檔案是 A4，一共十四頁。列印請選「實際大小」，不要縮放到紙張，正反面才對得齊。",
        "第 1–2 頁是說明。第 3–8 頁是牌的正面，每頁三行三列。第 8 頁只有七張，寫著「本格無牌」的兩格不要留。",
        "第 9–14 頁是牌背，每一張都相同。最後一頁多出來、沒有正面可對的牌背，剪下後丟掉。",
        "雙面列印：先印第 3–8 頁，紙張順序不要打亂，沿長邊翻面，再印第 9–14 頁。",
        "也可以單面印完，再把牌背剪下貼到正面背後。沿著白色縫隙剪開，外框要留在牌上。",
        "建議用大約 200 到 250 磅的卡紙。普通紙可以印完再裱厚。玩記憶配對時，讓牌背上的字朝同一個方向。",
    ]
    for note in notes:
        font = font_sans(36, 500)
        lines = wrap_text(note, font, page2.w - 48)
        page2.draw.ellipse([page2.x + 6, page2.y + 12, page2.x + 20, page2.y + 26], fill=GOLD)
        lh = 54
        for i, line in enumerate(lines):
            page2.draw.text((page2.x + 40, page2.y + i * lh), line, font=font, fill=INK, anchor="lt")
        page2.y += lh * len(lines) + 14

    page2.y += 10
    page2.draw.text((page2.x, page2.y), "二十六則箴言", font=font_serif(52, 700), fill=WINE, anchor="lt")
    page2.y += 70
    index_top = page2.y
    col_w = (page2.w - 48) // 2
    row_h = 92
    for i, proverb in enumerate(PROVERBS):
        col = i // 13
        row = i % 13
        x = page2.x + col * (col_w + 48)
        y = index_top + row * row_h
        num = f"{proverb['id']:02d}"
        page2.draw.text((x, y), num, font=font_serif(32, 700), fill=GOLD, anchor="lt")
        page2.draw.text((x + 64, y), proverb["full"], font=font_sans(32, 600), fill=INK, anchor="lt")
        ref = proverb["ref"] or proverb.get("note") or ""
        page2.draw.text((x + 64, y + 40), ref, font=font_sans(26, 500), fill=CITATION, anchor="lt")
    page2.y = index_top + 13 * row_h + 28
    note_font = font_sans(34, 500)
    notes = [
        "記憶配對只認中間的箴言，不認顏色。色塊接龍只認顏色，不認箴言。",
        "同一句箴言有兩張，左右色塊故意不同，避免用顏色來記牌。",
    ]
    line_h = 52
    box_h = 36 + line_h * len(notes)
    page2.draw.rounded_rectangle(
        [page2.x, page2.y, page2.x + page2.w, page2.y + box_h],
        radius=16,
        fill=CREAM_DEEP,
    )
    page2.draw.rectangle([page2.x, page2.y, page2.x + 10, page2.y + box_h], fill=WINE)
    for i, note in enumerate(notes):
        page2.draw.text(
            (page2.x + 36, page2.y + 18 + i * line_h),
            note,
            font=note_font,
            fill=WINE_DEEP,
            anchor="lt",
        )
    page2.y += box_h + 16
    page2.ensure()
    page2.footer("箴言牌　·　說明 2 / 2　·　檔案第 2 頁　·　沿裁切線剪開，列印請用實際大小")
    return [page1.image, page2.image]


def draw_mini(lines, left, right, w, h):
    img = Image.new("RGBA", (w, h), CREAM + (255,))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle([6, 6, w - 7, h - 7], radius=16, outline=WINE + (255,), width=3)
    pill_w = 46
    pill_h = h - 150
    pill_top = 70
    for x, key in ((16, left), (w - 16 - pill_w, right)):
        img.alpha_composite(make_pill(pill_w, pill_h, key), (x, pill_top))
        draw.text(
            (x + pill_w / 2, pill_top + pill_h - 40),
            COLORS[key]["mark"],
            font=font_sans(26, 700),
            fill=WHITE + (255,),
            anchor="mm",
        )
    font = font_serif(40 if max(len(line) for line in lines) <= 4 else 32, 650)
    y = h / 2 - (len(lines) * 48) / 2
    for line in lines:
        draw.text((w / 2, y), line, font=font, fill=INK + (255,), anchor="mt")
        y += 48
    return img.convert("RGB")


def save_page(page, path):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    page.save(path, "PNG", optimize=True)


def _local_name(tag):
    return tag.rsplit("}", 1)[-1]


def add_floating_page(doc, image_path, page_break, picture_id):
    """One full-page picture. Child order matches the WordprocessingML schema.

    Word refuses to open a file when wp:anchor puts docPr before wrapNone,
    or when several paragraphs each contain two w:spacing elements.
    """
    paragraph = doc.add_paragraph()
    p_pr = paragraph._p.get_or_add_pPr()
    for child in list(p_pr):
        p_pr.remove(child)
    if page_break:
        p_pr.append(OxmlElement("w:pageBreakBefore"))
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), "20")
    spacing.set(qn("w:lineRule"), "exact")
    p_pr.append(spacing)

    run = paragraph.add_run()
    run.font.size = Pt(1)
    run.add_picture(image_path, width=Mm(210), height=Mm(297))

    drawing = run._r.find(qn("w:drawing"))
    inline = drawing.find(qn("wp:inline"))
    parts = {_local_name(child.tag): child for child in list(inline)}
    for child in list(inline):
        inline.remove(child)

    anchor = OxmlElement("wp:anchor")
    for key, value in {
        "distT": "0",
        "distB": "0",
        "distL": "0",
        "distR": "0",
        "simplePos": "0",
        "relativeHeight": str(251658240 + picture_id),
        "behindDoc": "0",
        "locked": "0",
        "layoutInCell": "1",
        "allowOverlap": "1",
    }.items():
        anchor.set(key, value)

    simple = OxmlElement("wp:simplePos")
    simple.set("x", "0")
    simple.set("y", "0")
    anchor.append(simple)

    pos_h = OxmlElement("wp:positionH")
    pos_h.set("relativeFrom", "page")
    off_h = OxmlElement("wp:posOffset")
    off_h.text = "0"
    pos_h.append(off_h)
    anchor.append(pos_h)

    pos_v = OxmlElement("wp:positionV")
    pos_v.set("relativeFrom", "page")
    off_v = OxmlElement("wp:posOffset")
    off_v.text = "0"
    pos_v.append(off_v)
    anchor.append(pos_v)

    anchor.append(parts["extent"])
    effect = parts.get("effectExtent")
    if effect is None:
        effect = OxmlElement("wp:effectExtent")
        for edge in ("l", "t", "r", "b"):
            effect.set(edge, "0")
    anchor.append(effect)
    anchor.append(OxmlElement("wp:wrapNone"))

    doc_pr = parts["docPr"]
    doc_pr.set("id", str(picture_id))
    doc_pr.set("name", f"頁{picture_id}")
    anchor.append(doc_pr)
    if "cNvGraphicFramePr" in parts:
        anchor.append(parts["cNvGraphicFramePr"])
    graphic = parts["graphic"]
    anchor.append(graphic)
    for node in graphic.iter():
        if _local_name(node.tag) == "cNvPr":
            node.set("id", str(picture_id))
            node.set("name", f"page-{picture_id:02d}.png")
    drawing.replace(inline, anchor)


def build_docx(page_paths):
    doc = Document()
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.left_margin = Mm(0)
    section.right_margin = Mm(0)
    section.top_margin = Mm(0)
    section.bottom_margin = Mm(0)
    section.header_distance = Mm(0)
    section.footer_distance = Mm(0)
    for index, path in enumerate(page_paths):
        add_floating_page(doc, path, page_break=index > 0, picture_id=index + 1)
    core = doc.core_properties
    core.title = "箴言牌"
    core.subject = "五十二張基督信仰箴言卡，記憶配對與色塊接龍"
    core.category = "卡牌"
    os.makedirs(os.path.dirname(DOCX_PATH), exist_ok=True)
    doc.save(DOCX_PATH)
    validate_docx(DOCX_PATH)


def validate_docx(path):
    """Reject the package if Word would treat the drawing markup as corrupt."""
    import zipfile
    from lxml import etree

    with zipfile.ZipFile(path) as package:
        broken = package.testzip()
        if broken:
            raise RuntimeError(f"壓縮損毀：{broken}")
        xml = package.read("word/document.xml")
    root = etree.fromstring(xml)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
          "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"}
    anchors = root.findall(".//wp:anchor", ns)
    if len(anchors) != 14:
        raise RuntimeError(f"應有 14 張整頁圖，實際 {len(anchors)}")
    expected = [
        "simplePos",
        "positionH",
        "positionV",
        "extent",
        "effectExtent",
        "wrapNone",
        "docPr",
        "cNvGraphicFramePr",
        "graphic",
    ]
    ids = []
    for anchor in anchors:
        names = [_local_name(child.tag) for child in anchor]
        if names != expected:
            raise RuntimeError(f"圖片標記順序不對：{names}")
        ids.append(anchor.find("wp:docPr", ns).get("id"))
    if ids != [str(i) for i in range(1, 15)]:
        raise RuntimeError(f"圖片編號不連續：{ids}")
    for paragraph in root.findall(".//w:p", ns):
        spacings = paragraph.findall("./w:pPr/w:spacing", ns)
        if len(spacings) > 1:
            raise RuntimeError("段落有重複的 spacing，Word 會判定檔案損毀")


def main():
    os.makedirs(PREVIEW_DIR, exist_ok=True)
    cards = build_deck()
    print(f"牌數 {len(cards)}　箴言 {len(PROVERBS)}　每則 2 張")
    for card in cards:
        proverb = card["proverb"]
        print(
            f"{proverb['id']:02d}  {COLORS[card['left']]['name']:2} | {COLORS[card['right']]['name']:2}  {proverb['full']}"
        )

    fronts = [draw_card_front(card) for card in cards]
    back = draw_card_back()
    blank = empty_cell()
    rules = draw_rules_pages()

    pages = []
    pages.extend(rules)

    front_cells = fronts + [blank, blank]
    for sheet_index in range(6):
        cells = front_cells[sheet_index * 9 : (sheet_index + 1) * 9]
        footer = f"箴言牌　·　正面 {sheet_index + 1} / 6　·　檔案第 {3 + sheet_index} 頁　·　沿白縫剪開，外框留在牌上"
        if sheet_index == 5:
            footer = "箴言牌　·　正面 6 / 6　·　檔案第 8 頁　·　寫著「本格無牌」的兩格，連同背後一起丟棄"
        pages.append(compose_sheet(cells, footer))

    for sheet_index in range(6):
        footer = f"箴言牌　·　牌背 {sheet_index + 1} / 6　·　檔案第 {9 + sheet_index} 頁　·　每一張牌背都相同"
        if sheet_index == 5:
            footer = "箴言牌　·　牌背 6 / 6　·　檔案第 14 頁　·　沒有正面可對的牌背，剪下後丟掉"
        pages.append(compose_sheet([back] * 9, footer))

    if len(pages) != 14:
        raise RuntimeError(len(pages))

    paths = []
    for index, page in enumerate(pages, start=1):
        path = os.path.join(PREVIEW_DIR, f"page-{index:02d}.png")
        save_page(page, path)
        paths.append(path)
    fronts[0].save(os.path.join(PREVIEW_DIR, "sample-front.png"), "PNG")
    back.save(os.path.join(PREVIEW_DIR, "sample-back.png"), "PNG")

    build_docx(paths)
    print(f"已寫入 {DOCX_PATH}")


if __name__ == "__main__":
    main()
