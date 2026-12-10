"""Generate local SVG posters (no external images, works fully offline).

Usage:
    python scripts/generate_posters.py

Posters are fictional artwork created for this project. Re-running the script
regenerates ``cineexcel/static/posters/movie-01.svg`` ... ``movie-12.svg``
plus ``default.svg`` (the fallback poster).
"""

from __future__ import annotations

import html
from pathlib import Path

POSTER_DIR = (
    Path(__file__).resolve().parent.parent / "cineexcel" / "static" / "posters"
)

# (title lines, genre, gradient start, gradient end, accent, pattern)
POSTERS = [
    (["THÀNH PHỐ", "KHÔNG NGỦ"], "HÀNH ĐỘNG", "#0f2027", "#e50914", "#ffb020", "city"),
    (["MÙA HẠ", "CUỐI CÙNG"], "TÌNH CẢM", "#ff9a8b", "#ff6a88", "#fff3b0", "sun"),
    (["TÍN HIỆU", "TỪ SAO HỎA"], "KHOA HỌC VIỄN TƯỞNG", "#12082e", "#b03a2e", "#ffd166", "planet"),
    (["CĂN NHÀ", "CUỐI HẺM"], "KINH DỊ", "#050505", "#23301f", "#b8e986", "house"),
    (["ÔNG NỘI HỌC", "LẬP TRÌNH"], "HÀI", "#0f4c81", "#19b5a6", "#ffe45e", "code"),
    (["CHÚ MÈO ĐI TÌM", "MÙA XUÂN"], "HOẠT HÌNH", "#2d6a4f", "#95d5b2", "#ff8fab", "cat"),
    (["NGƯỜI GIỮ", "KÝ ỨC"], "TÂM LÝ", "#3a2e5c", "#8e6cc8", "#f2d492", "box"),
    (["ĐẢO", "MÂY"], "PHIÊU LƯU", "#1d4e89", "#7fc8f8", "#ffffff", "cloud"),
    (["ĐƯỜNG ĐUA", "NỬA ĐÊM"], "HÀNH ĐỘNG", "#0b0b1e", "#5b2ee5", "#00e5ff", "road"),
    (["THƯ GỬI", "NGÀY MAI"], "TÌNH CẢM", "#5c374c", "#e88ca0", "#ffe8d6", "letter"),
    (["VƯƠNG QUỐC", "DƯỚI BIỂN"], "HOẠT HÌNH", "#023e8a", "#00b4d8", "#caf0f8", "wave"),
    (["BÓNG MA TRONG", "MÁY CHỦ"], "KINH DỊ", "#020617", "#14532d", "#4ade80", "server"),
]


def _pattern(kind: str, accent: str) -> str:
    """Return simple geometric artwork for the middle of the poster."""
    if kind == "city":
        bars = "".join(
            f'<rect x="{40 + i * 52}" y="{430 - (i % 4) * 55}" width="38" height="{300 + (i % 4) * 55}" fill="rgba(0,0,0,.45)"/>'
            for i in range(10)
        )
        windows = "".join(
            f'<rect x="{52 + (i % 10) * 52}" y="{470 + (i // 10) * 42}" width="9" height="12" fill="{accent}" opacity=".9"/>'
            for i in range(50)
        )
        return bars + windows + f'<circle cx="470" cy="250" r="58" fill="{accent}" opacity=".92"/>'
    if kind == "sun":
        return (
            f'<circle cx="300" cy="470" r="150" fill="{accent}"/>'
            '<path d="M0 620 Q150 560 300 620 T600 620 V900 H0 Z" fill="rgba(0,0,0,.28)"/>'
            '<path d="M0 680 Q150 625 300 680 T600 680 V900 H0 Z" fill="rgba(0,0,0,.38)"/>'
        )
    if kind == "planet":
        stars = "".join(
            f'<circle cx="{(i * 83) % 580 + 10}" cy="{(i * 57) % 420 + 40}" r="{2 + i % 3}" fill="#fff" opacity=".85"/>'
            for i in range(45)
        )
        return (
            stars
            + f'<circle cx="300" cy="520" r="165" fill="{accent}"/>'
            + '<ellipse cx="300" cy="535" rx="255" ry="48" fill="none" stroke="#fff" stroke-width="10" opacity=".75" transform="rotate(-12 300 535)"/>'
        )
    if kind == "house":
        return (
            f'<circle cx="455" cy="235" r="62" fill="{accent}"/>'
            '<path d="M150 620 V430 L300 320 L450 430 V620 Z" fill="rgba(0,0,0,.72)"/>'
            '<path d="M120 445 L300 300 L480 445 L445 445 L300 335 L155 445 Z" fill="#000"/>'
            f'<rect x="265" y="505" width="70" height="115" fill="{accent}"/>'
            '<rect x="190" y="465" width="48" height="48" fill="#f7e8a0"/><rect x="362" y="465" width="48" height="48" fill="#f7e8a0"/>'
        )
    if kind == "code":
        lines = "".join(
            f'<rect x="120" y="{360 + i * 48}" width="{360 - (i % 3) * 85}" height="20" rx="10" fill="{accent}" opacity="{0.95 - i * 0.11}"/>'
            for i in range(6)
        )
        return '<rect x="80" y="305" width="440" height="360" rx="28" fill="rgba(0,0,0,.42)"/>' + lines
    if kind == "cat":
        flowers = "".join(
            f'<circle cx="{60 + (i * 67) % 500}" cy="{650 + (i * 37) % 150}" r="13" fill="{accent}"/>'
            for i in range(16)
        )
        return (
            '<path d="M0 690 Q160 610 320 690 T600 675 V900 H0 Z" fill="rgba(0,0,0,.25)"/>'
            '<circle cx="300" cy="500" r="105" fill="#1b1b1b"/>'
            '<path d="M225 455 L245 355 L300 430 Z M375 455 L355 355 L300 430 Z" fill="#1b1b1b"/>'
            '<circle cx="262" cy="492" r="13" fill="#fff"/><circle cx="338" cy="492" r="13" fill="#fff"/>'
            '<path d="M282 535 Q300 550 318 535" stroke="#fff" stroke-width="7" fill="none" stroke-linecap="round"/>'
            + flowers
        )
    if kind == "box":
        boxes = "".join(
            f'<rect x="{105 + (i % 3) * 140}" y="{390 + (i // 3) * 145}" width="112" height="112" rx="14" fill="rgba(0,0,0,.38)" stroke="{accent}" stroke-width="5"/>'
            for i in range(6)
        )
        return boxes + f'<circle cx="300" cy="505" r="42" fill="{accent}"/>'
    if kind == "cloud":
        return (
            '<ellipse cx="215" cy="520" rx="155" ry="78" fill="rgba(255,255,255,.92)"/>'
            '<ellipse cx="360" cy="480" rx="175" ry="95" fill="#fff"/>'
            '<ellipse cx="300" cy="565" rx="215" ry="82" fill="rgba(255,255,255,.88)"/>'
            f'<circle cx="455" cy="275" r="58" fill="{accent}"/>'
            '<path d="M250 420 L300 300 L350 420 Z" fill="rgba(0,0,0,.5)"/>'
        )
    if kind == "road":
        return (
            '<path d="M255 900 L292 430 H308 L345 900 Z" fill="rgba(0,0,0,.75)"/>'
            f'<path d="M300 880 V455" stroke="{accent}" stroke-width="10" stroke-dasharray="42 34"/>'
            f'<circle cx="140" cy="300" r="46" fill="{accent}" opacity=".8"/><circle cx="465" cy="255" r="34" fill="{accent}" opacity=".65"/>'
            '<path d="M0 620 L600 520 V900 H0 Z" fill="rgba(0,0,0,.28)"/>'
        )
    if kind == "letter":
        return (
            '<rect x="105" y="380" width="390" height="260" rx="22" fill="#fff8ee"/>'
            '<path d="M105 405 L300 545 L495 405" fill="none" stroke="#c97b84" stroke-width="12"/>'
            f'<circle cx="300" cy="548" r="42" fill="{accent}" stroke="#c97b84" stroke-width="6"/>'
            '<path d="M285 548 h30 M300 533 v30" stroke="#c97b84" stroke-width="7" stroke-linecap="round"/>'
        )
    if kind == "wave":
        waves = "".join(
            f'<path d="M0 {500 + i * 72} Q110 {455 + i * 72} 220 {500 + i * 72} T440 {500 + i * 72} T660 {500 + i * 72}" fill="none" stroke="{accent}" stroke-width="17" opacity="{0.95 - i * 0.16}" stroke-linecap="round"/>'
            for i in range(5)
        )
        return f'<circle cx="300" cy="355" r="82" fill="{accent}"/>' + waves
    # server
    rows = "".join(
        f'<rect x="125" y="{330 + i * 92}" width="350" height="66" rx="14" fill="rgba(0,0,0,.62)" stroke="{accent}" stroke-width="4"/>'
        f'<circle cx="170" cy="{363 + i * 92}" r="11" fill="{accent}"/>'
        f'<rect x="205" y="{352 + i * 92}" width="{190 - i * 28}" height="16" rx="8" fill="{accent}" opacity=".75"/>'
        for i in range(4)
    )
    return rows


def build_poster(title_lines: list[str], genre: str, start: str, end: str, accent: str, pattern: str) -> str:
    title_svg = "".join(
        f'<text x="300" y="{128 + i * 62}" text-anchor="middle" font-family="Arial, Helvetica, sans-serif" '
        f'font-size="52" font-weight="900" fill="#ffffff" letter-spacing="1">{html.escape(line)}</text>'
        for i, line in enumerate(title_lines)
    )
    return f'''<svg xmlns="http://www.w3.org/2000/svg" width="600" height="900" viewBox="0 0 600 900" role="img" aria-label="{html.escape(" ".join(title_lines))}">
  <defs>
    <linearGradient id="bg" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0" stop-color="{start}"/>
      <stop offset="1" stop-color="{end}"/>
    </linearGradient>
    <linearGradient id="shade" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0.45" stop-color="#000" stop-opacity="0"/>
      <stop offset="1" stop-color="#000" stop-opacity="0.72"/>
    </linearGradient>
  </defs>
  <rect width="600" height="900" fill="url(#bg)"/>
  {_pattern(pattern, accent)}
  <rect width="600" height="900" fill="url(#shade)"/>
  {title_svg}
  <text x="300" y="812" text-anchor="middle" font-family="Arial, Helvetica, sans-serif" font-size="25" font-weight="700" fill="{accent}" letter-spacing="5">{html.escape(genre)}</text>
  <text x="300" y="852" text-anchor="middle" font-family="Arial, Helvetica, sans-serif" font-size="20" fill="#ffffff" opacity="0.85">CINEEXCEL ORIGINAL</text>
</svg>
'''


def main() -> None:
    POSTER_DIR.mkdir(parents=True, exist_ok=True)
    for index, poster in enumerate(POSTERS, start=1):
        path = POSTER_DIR / f"movie-{index:02d}.svg"
        path.write_text(build_poster(*poster), encoding="utf-8")
        print(f"Wrote {path.name}")
    default = build_poster(
        ["CINE", "EXCEL"], "XEM PHIM MỖI NGÀY", "#141b2d", "#e50914", "#ffb020", "sun"
    )
    (POSTER_DIR / "default.svg").write_text(default, encoding="utf-8")
    print("Wrote default.svg")


if __name__ == "__main__":
    main()
