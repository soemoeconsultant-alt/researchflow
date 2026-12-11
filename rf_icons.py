"""
rf_icons.py — free line-icon set for the report design system (2026-12-11).

Owner asked for "free icons" (line icons in rounded-square chips, like his
sample pack). Icons are from Lucide (lucide.dev), lucide-static v1.90.0,
ISC licence — free to use, copy and modify; keep this notice:

    ISC License — Copyright (c) Lucide Contributors.
    Permission to use, copy, modify, and/or distribute this software for
    any purpose with or without fee is hereby granted, provided that the
    above copyright notice and this permission notice appear in all
    copies. THE SOFTWARE IS PROVIDED "AS IS" WITHOUT WARRANTY OF ANY KIND.

Only the SVG path data is embedded below (24x24 viewBox, stroke style), so
every icon recolours to the client theme. Rendering: cairosvg if installed,
otherwise a built-in Pillow stroke renderer (no extra dependency beyond
Pillow, which python-pptx already needs). PNGs are cached per
(name, colour, size, stroke width).

Usage:
    from rf_icons import add_icon_chip, icon_png, ICON_NAMES
    add_icon_chip(slide, theme, "users", x=0.62, y=1.8, size=0.72)
    add_icon_chip(slide, theme, "trending-up", x, y, 0.72,
                  style="circle", filled=True)

Coordinates/sizes are inches, matching rf_report_design.py. Each icon is
independent — delete entries from ICONS to drop unwanted icons.
"""

import io
import math
import re
from functools import lru_cache

from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

from rf_report_design import _rect, _rgb

# name -> inner SVG markup (Lucide, 24x24, stroke=currentColor)
ICONS = {
    'user': '<path d="M19 21v-2a4 4 0 0 0-4-4H9a4 4 0 0 0-4 4v2" /> <circle cx="12" cy="7" r="4" />',
    'users': '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2" /> <path d="M16 3.128a4 4 0 0 1 0 7.744" /> <path d="M22 21v-2a4 4 0 0 0-3-3.87" /> <circle cx="9" cy="7" r="4" />',
    'chart-bar': '<path d="M3 3v16a2 2 0 0 0 2 2h16" /> <path d="M18 17V9" /> <path d="M13 17V5" /> <path d="M8 17v-3" />',
    'trending-up': '<path d="M16 7h6v6" /> <path d="m22 7-8.5 8.5-5-5L2 17" />',
    'store': '<path d="M15 21v-5a1 1 0 0 0-1-1h-4a1 1 0 0 0-1 1v5" /> <path d="M17.774 10.31a1.12 1.12 0 0 0-1.549 0 2.5 2.5 0 0 1-3.451 0 1.12 1.12 0 0 0-1.548 0 2.5 2.5 0 0 1-3.452 0 1.12 1.12 0 0 0-1.549 0 2.5 2.5 0 0 1-3.77-3.248l2.889-4.184A2 2 0 0 1 7 2h10a2 2 0 0 1 1.653.873l2.895 4.192a2.5 2.5 0 0 1-3.774 3.244" /> <path d="M4 10.95V19a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-8.05" />',
    'shopping-cart': '<path d="m2.05 2.05 1.099-.028a1 1 0 0 1 1.008.815l2.69 14.347A1 1 0 0 0 7.83 18H18" /> <path d="M4.563 5h16.435a1 1 0 0 1 .981 1.204l-1.026 6.226A2 2 0 0 1 18.962 14H6.25" /> <circle cx="18" cy="20" r="2" /> <circle cx="8" cy="20" r="2" />',
    'shopping-bag': '<path d="M16 10a4 4 0 0 1-8 0" /> <path d="M3.103 6.034h17.794" /> <path d="M3.4 5.467a2 2 0 0 0-.4 1.2V20a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V6.667a2 2 0 0 0-.4-1.2l-2-2.667A2 2 0 0 0 17 2H7a2 2 0 0 0-1.6.8z" />',
    'coins': '<path d="M13.744 17.736a6 6 0 1 1-7.48-7.48" /> <path d="M15 6h1v4" /> <path d="m6.134 14.768.866-.5 2 3.464" /> <circle cx="16" cy="8" r="6" />',
    'phone': '<path d="M13.832 16.568a1 1 0 0 0 1.213-.303l.355-.465A2 2 0 0 1 17 15h3a2 2 0 0 1 2 2v3a2 2 0 0 1-2 2A18 18 0 0 1 2 4a2 2 0 0 1 2-2h3a2 2 0 0 1 2 2v3a2 2 0 0 1-.8 1.6l-.468.351a1 1 0 0 0-.292 1.233 14 14 0 0 0 6.392 6.384" />',
    'smartphone': '<rect x="6" y="2" width="12" height="20" rx="2" ry="2" /> <path d="M12 18h.01" />',
    'map-pin': '<path d="M20 10c0 4.993-5.539 10.193-7.399 11.799a1 1 0 0 1-1.202 0C9.539 20.193 4 14.993 4 10a8 8 0 0 1 16 0" /> <circle cx="12" cy="10" r="3" />',
    'map': '<path d="M14.106 5.553a2 2 0 0 0 1.788 0l3.659-1.83A1 1 0 0 1 21 4.619v12.764a1 1 0 0 1-.553.894l-4.553 2.277a2 2 0 0 1-1.788 0l-4.212-2.106a2 2 0 0 0-1.788 0l-3.659 1.83A1 1 0 0 1 3 19.381V6.618a1 1 0 0 1 .553-.894l4.553-2.277a2 2 0 0 1 1.788 0z" /> <path d="M15 5.764v15" /> <path d="M9 3.236v15" />',
    'star': '<path d="M11.525 2.295a.53.53 0 0 1 .95 0l2.31 4.679a2.12 2.12 0 0 0 1.595 1.16l5.166.756a.53.53 0 0 1 .294.904l-3.736 3.638a2.12 2.12 0 0 0-.611 1.878l.882 5.14a.53.53 0 0 1-.771.56l-4.618-2.428a2.12 2.12 0 0 0-1.973 0L6.396 21.01a.53.53 0 0 1-.77-.56l.881-5.139a2.12 2.12 0 0 0-.611-1.879L2.16 9.795a.53.53 0 0 1 .294-.906l5.165-.755a2.12 2.12 0 0 0 1.597-1.16z" />',
    'check': '<path d="M20 6 9 17l-5-5" />',
    'alert-triangle': '<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3" /> <path d="M12 9v4" /> <path d="M12 17h.01" />',
    'quote': '<path d="M16 3a2 2 0 0 0-2 2v6a2 2 0 0 0 2 2 1 1 0 0 1 1 1v1a2 2 0 0 1-2 2 1 1 0 0 0-1 1v2a1 1 0 0 0 1 1 6 6 0 0 0 6-6V5a2 2 0 0 0-2-2z" /> <path d="M5 3a2 2 0 0 0-2 2v6a2 2 0 0 0 2 2 1 1 0 0 1 1 1v1a2 2 0 0 1-2 2 1 1 0 0 0-1 1v2a1 1 0 0 0 1 1 6 6 0 0 0 6-6V5a2 2 0 0 0-2-2z" />',
    'search': '<path d="m21 21-4.34-4.34" /> <circle cx="11" cy="11" r="8" />',
    'target': '<circle cx="12" cy="12" r="10" /> <circle cx="12" cy="12" r="6" /> <circle cx="12" cy="12" r="2" />',
    'calendar': '<path d="M8 2v3" /> <path d="M16 2v3" /> <rect x="3" y="3" width="18" height="18" rx="2" /> <path d="M3 9h18" />',
    'clock': '<circle cx="12" cy="12" r="10" /> <path d="M12 6v6l4 2" />',
    'home': '<path d="M15 21v-8a1 1 0 0 0-1-1h-4a1 1 0 0 0-1 1v8" /> <path d="M3 10a2 2 0 0 1 .709-1.528l7-6a2 2 0 0 1 2.582 0l7 6A2 2 0 0 1 21 10v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z" />',
    'car': '<path d="M19 17h2c.6 0 1-.4 1-1v-3c0-.9-.7-1.7-1.5-1.9C18.7 10.6 16 10 16 10s-1.3-1.4-2.2-2.3c-.5-.4-1.1-.7-1.8-.7H5c-.6 0-1.1.4-1.4.9l-1.4 2.9A3.7 3.7 0 0 0 2 12v4c0 .6.4 1 1 1h2" /> <circle cx="7" cy="17" r="2" /> <path d="M9 17h6" /> <circle cx="17" cy="17" r="2" />',
    'plane': '<path d="M17.8 19.2 16 11l3.5-3.5C21 6 21.5 4 21 3c-1-.5-3 0-4.5 1.5L13 8 4.8 6.2c-.5-.1-.9.1-1.1.5l-.3.5c-.2.5-.1 1 .3 1.3L9 12l-2 3H4l-1 1 3 2 2 3 1-1v-3l3-2 3.5 5.3c.3.4.8.5 1.3.3l.5-.2c.4-.3.6-.7.5-1.2" />',
    'coffee': '<path d="M10 2v2" /> <path d="M14 2v2" /> <path d="M16 8a1 1 0 0 1 1 1v8a4 4 0 0 1-4 4H7a4 4 0 0 1-4-4V9a1 1 0 0 1 1-1h14a4 4 0 1 1 0 8h-1" /> <path d="M6 2v2" />',
    'camera': '<path d="M13.997 4a2 2 0 0 1 1.76 1.05l.486.9A2 2 0 0 0 18.003 7H20a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V9a2 2 0 0 1 2-2h1.997a2 2 0 0 0 1.759-1.048l.489-.904A2 2 0 0 1 10.004 4z" /> <circle cx="12" cy="13" r="3" />',
    'compass': '<circle cx="12" cy="12" r="10" /> <path d="m16.24 7.76-1.804 5.411a2 2 0 0 1-1.265 1.265L7.76 16.24l1.804-5.411a2 2 0 0 1 1.265-1.265z" />',
    'heart': '<path d="M2 9.5a5.5 5.5 0 0 1 9.591-3.676.56.56 0 0 0 .818 0A5.49 5.49 0 0 1 22 9.5c0 2.29-1.5 4-3 5.5l-5.492 5.313a2 2 0 0 1-3 .019L5 15c-1.5-1.5-3-3.2-3-5.5" />',
    'thumbs-up': '<path d="M15 5.88 14 10h5.83a2 2 0 0 1 1.92 2.56l-2.33 8A2 2 0 0 1 17.5 22H4a2 2 0 0 1-2-2v-8a2 2 0 0 1 2-2h2.76a2 2 0 0 0 1.79-1.11L12 2a3.13 3.13 0 0 1 3 3.88" /> <path d="M7 10v12" />',
    'thumbs-down': '<path d="M9 18.12 10 14H4.17a2 2 0 0 1-1.92-2.56l2.33-8A2 2 0 0 1 6.5 2H20a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2h-2.76a2 2 0 0 0-1.79 1.11L12 22a3.13 3.13 0 0 1-3-3.88" /> <path d="M17 14V2" />',
    'file-text': '<path d="M6 22a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h8a2.4 2.4 0 0 1 1.704.706l3.588 3.588A2.4 2.4 0 0 1 20 8v12a2 2 0 0 1-2 2z" /> <path d="M14 2v5a1 1 0 0 0 1 1h5" /> <path d="M10 9H8" /> <path d="M16 13H8" /> <path d="M16 17H8" />',
    'presentation': '<path d="M2 3h20" /> <path d="M21 3v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V3" /> <path d="m7 21 5-5 5 5" />',
    'filter': '<path d="M10 20a1 1 0 0 0 .553.895l2 1A1 1 0 0 0 14 21v-7a2 2 0 0 1 .517-1.341L21.74 4.67A1 1 0 0 0 21 3H3a1 1 0 0 0-.742 1.67l7.225 7.989A2 2 0 0 1 10 14z" />',
    'layers': '<path d="M12.83 2.18a2 2 0 0 0-1.66 0L2.6 6.08a1 1 0 0 0 0 1.83l8.58 3.91a2 2 0 0 0 1.66 0l8.58-3.9a1 1 0 0 0 0-1.83z" /> <path d="M2 12a1 1 0 0 0 .58.91l8.6 3.91a2 2 0 0 0 1.65 0l8.58-3.9A1 1 0 0 0 22 12" /> <path d="M2 17a1 1 0 0 0 .58.91l8.6 3.91a2 2 0 0 0 1.65 0l8.58-3.9A1 1 0 0 0 22 17" />',
    'award': '<path d="m15.477 12.89 1.515 8.526a.5.5 0 0 1-.81.47l-3.58-2.687a1 1 0 0 0-1.197 0l-3.586 2.686a.5.5 0 0 1-.81-.469l1.514-8.526" /> <circle cx="12" cy="8" r="6" />',
    'briefcase': '<path d="M16 20V4a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v16" /> <rect width="20" height="14" x="2" y="6" rx="2" />',
    'graduation-cap': '<path d="M21.42 10.922a1 1 0 0 0-.019-1.838L12.83 5.18a2 2 0 0 0-1.66 0L2.6 9.08a1 1 0 0 0 0 1.832l8.57 3.908a2 2 0 0 0 1.66 0z" /> <path d="M22 10v6" /> <path d="M6 12.5V16a6 3 0 0 0 12 0v-3.5" />',
    'baby': '<path d="M10 16c.5.3 1.2.5 2 .5s1.5-.2 2-.5" /> <path d="M15 12h.01" /> <path d="M19.38 6.813A9 9 0 0 1 20.8 10.2a2 2 0 0 1 0 3.6 9 9 0 0 1-17.6 0 2 2 0 0 1 0-3.6A9 9 0 0 1 12 3c2 0 3.5 1.1 3.5 2.5s-.9 2.5-2 2.5c-.8 0-1.5-.4-1.5-1" /> <path d="M9 12h.01" />',
    'accessibility': '<path d="M13.76 17.5a5 5 0 0 0-6.88-6" /> <path d="M18 19v-5.78a1 1 0 0 0-1.196-.98L13 13" /> <path d="M4.24 14.5a5 5 0 0 0 6.88 6" /> <path d="m5 8 2.527-2.527a1 1 0 0 1 1.091-.215l4.802 2a.5.5 0 0 1 .215.753L11.14 11.5" /> <circle cx="16" cy="4" r="1" fill="currentColor" />',
    'building': '<path d="M12 10h.01" /> <path d="M12 14h.01" /> <path d="M12 6h.01" /> <path d="M16 10h.01" /> <path d="M16 14h.01" /> <path d="M16 6h.01" /> <path d="M8 10h.01" /> <path d="M8 14h.01" /> <path d="M8 6h.01" /> <path d="M9 22v-3a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v3" /> <rect x="4" y="2" width="16" height="20" rx="2" />',
    'truck': '<path d="M14 18V6a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2v11a1 1 0 0 0 1 1h2" /> <path d="M15 18H9" /> <path d="M19 18h2a1 1 0 0 0 1-1v-3.65a1 1 0 0 0-.22-.624l-3.48-4.35A1 1 0 0 0 17.52 8H14" /> <circle cx="17" cy="18" r="2" /> <circle cx="7" cy="18" r="2" />',
    'package': '<path d="M11 21.73a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16V8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73z" /> <path d="M12 22V12" /> <polyline points="3.29 7 12 12 20.71 7" /> <path d="m7.5 4.27 9 5.15" />',
    'percent': '<line x1="19" x2="5" y1="5" y2="19" /> <circle cx="6.5" cy="6.5" r="2.5" /> <circle cx="17.5" cy="17.5" r="2.5" />',
    'pie-chart': '<path d="M21 12c.552 0 1.005-.449.95-.998a10 10 0 0 0-8.953-8.951c-.55-.055-.998.398-.998.95v8a1 1 0 0 0 1 1z" /> <path d="M21.21 15.89A10 10 0 1 1 8 2.83" />',
    'list': '<path d="M3 5h.01" /> <path d="M3 12h.01" /> <path d="M3 19h.01" /> <path d="M8 5h13" /> <path d="M8 12h13" /> <path d="M8 19h13" />',
    'settings': '<path d="M9.671 4.136a2.34 2.34 0 0 1 4.659 0 2.34 2.34 0 0 0 3.319 1.915 2.34 2.34 0 0 1 2.33 4.033 2.34 2.34 0 0 0 0 3.831 2.34 2.34 0 0 1-2.33 4.033 2.34 2.34 0 0 0-3.319 1.915 2.34 2.34 0 0 1-4.659 0 2.34 2.34 0 0 0-3.32-1.915 2.34 2.34 0 0 1-2.33-4.033 2.34 2.34 0 0 0 0-3.831A2.34 2.34 0 0 1 6.35 6.051a2.34 2.34 0 0 0 3.319-1.915" /> <circle cx="12" cy="12" r="3" />',
    'globe': '<circle cx="12" cy="12" r="10" /> <path d="M12 2a14.5 14.5 0 0 0 0 20 14.5 14.5 0 0 0 0-20" /> <path d="M2 12h20" />',
    'wifi': '<path d="M12 20h.01" /> <path d="M2 8.82a15 15 0 0 1 20 0" /> <path d="M5 12.859a10 10 0 0 1 14 0" /> <path d="M8.5 16.429a5 5 0 0 1 7 0" />',
    'credit-card': '<rect width="20" height="14" x="2" y="5" rx="2" /> <line x1="2" x2="22" y1="10" y2="10" /> <path d="M6 14h2" />'
}

# friendly aliases -> canonical name
ALIASES = {
    "money": "coins", "shop": "store", "message": "quote",
    "child": "baby", "elderly": "accessibility",
    "bar-chart": "chart-bar", "warning": "alert-triangle",
}

ICON_NAMES = tuple(ICONS)


def _resolve(name):
    key = ALIASES.get(name, name)
    if key not in ICONS:
        raise KeyError(f"unknown icon {name!r}; have: {', '.join(ICON_NAMES)}")
    return key


def _hex(colour):
    v = str(colour).replace("#", "").strip()
    if len(v) != 6:
        raise ValueError(f"colour must be 6-digit hex, got {colour!r}")
    return v.upper()


def icon_svg(name, colour="06562C", stroke_width=2.0):
    """Full standalone SVG string for the icon in the given colour."""
    key = _resolve(name)
    return (
        '<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" '
        'viewBox="0 0 24 24" fill="none" stroke="#%s" stroke-width="%s" '
        'stroke-linecap="round" stroke-linejoin="round">%s</svg>'
        % (_hex(colour), stroke_width, ICONS[key])
    )


# ------------------------------------------------------------ PNG render
@lru_cache(maxsize=512)
def icon_png(name, colour="06562C", size=256, stroke_width=2.0):
    """PNG bytes of the icon (transparent background), cached.

    size = output width/height in px (square). Render at >=4x the placed
    inch size for crisp slides (256px suits chips up to ~1 inch).
    """
    key, col = _resolve(name), _hex(colour)
    try:
        import cairosvg
        return cairosvg.svg2png(
            bytestring=icon_svg(key, col, stroke_width).encode(),
            output_width=size, output_height=size)
    except Exception:
        return _pil_render(key, col, size, stroke_width)


def _pil_render(name, colour, size, stroke_width):
    """Fallback stroke renderer (Pillow only, supersampled 4x)."""
    from PIL import Image, ImageDraw

    ss = 4
    scale = size * ss / 24.0
    img = Image.new("RGBA", (size * ss, size * ss), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    rgb = tuple(int(colour[i:i + 2], 16) for i in (0, 2, 4)) + (255,)
    width = max(1, round(stroke_width * scale))
    for pts, closed in _icon_polylines(name):
        px = [(x * scale, y * scale) for x, y in pts]
        if closed and len(px) > 2:
            px = px + [px[0]]
        if len(px) == 1:
            px = px * 2
        draw.line(px, fill=rgb, width=width, joint="curve")
        r = width / 2.0  # round caps/joins
        for x, y in px:
            draw.ellipse([x - r, y - r, x + r, y + r], fill=rgb)
    img = img.resize((size, size), Image.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def _icon_polylines(name):
    """Flatten the icon's SVG elements to [(points, closed), ...]."""
    out = []
    for tag, attrs in re.findall(r"<(\w+)([^>]*)/>", ICONS[name]):
        a = dict(re.findall(r'([\w-]+)="([^"]*)"', attrs))
        f = lambda k, d=0.0: float(a.get(k, d))
        if tag == "path":
            out += _path_polylines(a["d"])
        elif tag == "circle":
            cx, cy, r = f("cx"), f("cy"), f("r")
            out.append(([(cx + r * math.cos(t), cy + r * math.sin(t))
                         for t in [i * math.pi / 24 for i in range(49)]],
                        True))
        elif tag == "rect":
            x, y, w, h, rx = f("x"), f("y"), f("width"), f("height"), f("rx")
            if rx:
                pts = []
                for cx, cy, a0 in ((x + w - rx, y + rx, -90),
                                   (x + w - rx, y + h - rx, 0),
                                   (x + rx, y + h - rx, 90),
                                   (x + rx, y + rx, 180)):
                    pts += [(cx + rx * math.cos(math.radians(a0 + i * 15)),
                             cy + rx * math.sin(math.radians(a0 + i * 15)))
                            for i in range(7)]
                out.append((pts, True))
            else:
                out.append(([(x, y), (x + w, y), (x + w, y + h),
                             (x, y + h)], True))
        elif tag == "line":
            out.append(([(f("x1"), f("y1")), (f("x2"), f("y2"))], False))
        elif tag in ("polyline", "polygon"):
            nums = [float(v) for v in re.findall(
                r"-?\d*\.?\d+(?:e-?\d+)?", a["points"])]
            out.append((list(zip(nums[::2], nums[1::2])),
                        tag == "polygon"))
    return out


_TOKEN = re.compile(r"([MmLlHhVvCcSsQqTtAaZz])|(-?\d*\.?\d+(?:e-?\d+)?)")


def _path_polylines(d):
    """SVG path -> polylines (curves/arcs flattened)."""
    toks = [(m.group(1), m.group(2)) for m in _TOKEN.finditer(d)]
    i, cmd = 0, None
    x = y = sx = sy = 0.0
    prev_c = prev_q = None
    lines, pts = [], []

    def nums(n):
        nonlocal i
        vals = []
        while len(vals) < n and i < len(toks) and toks[i][1] is not None:
            vals.append(float(toks[i][1])); i += 1
        return vals

    def flush(closed=False):
        nonlocal pts
        if len(pts) > 1:
            lines.append((pts, closed))
        pts = []

    while i < len(toks):
        if toks[i][0]:
            cmd = toks[i][0]; i += 1
            if cmd in "Zz":
                flush(closed=True); x, y = sx, sy; continue
        if cmd is None:
            break
        rel = cmd.islower()
        c = cmd.upper()
        if c == "M":
            v = nums(2)
            if len(v) < 2: break
            flush()
            x, y = (x + v[0], y + v[1]) if rel else v
            sx, sy = x, y
            pts = [(x, y)]
            cmd = "l" if rel else "L"  # implicit lineto after moveto
            prev_c = prev_q = None
        elif c == "L":
            v = nums(2)
            if len(v) < 2: break
            x, y = (x + v[0], y + v[1]) if rel else v
            pts.append((x, y)); prev_c = prev_q = None
        elif c == "H":
            v = nums(1)
            if not v: break
            x = x + v[0] if rel else v[0]
            pts.append((x, y)); prev_c = prev_q = None
        elif c == "V":
            v = nums(1)
            if not v: break
            y = y + v[0] if rel else v[0]
            pts.append((x, y)); prev_c = prev_q = None
        elif c in "CS":
            v = nums(6 if c == "C" else 4)
            if len(v) < (6 if c == "C" else 4): break
            if c == "C":
                x1, y1, x2, y2, x3, y3 = v
                if rel:
                    x1, y1, x2, y2, x3, y3 = (x + x1, y + y1, x + x2,
                                              y + y2, x + x3, y + y3)
            else:
                x2, y2, x3, y3 = v
                if rel:
                    x2, y2, x3, y3 = x + x2, y + y2, x + x3, y + y3
                x1, y1 = (2 * x - prev_c[0], 2 * y - prev_c[1]) \
                    if prev_c else (x, y)
            for k in range(1, 25):
                t = k / 24; u = 1 - t
                pts.append((u**3 * x + 3 * u * u * t * x1 +
                            3 * u * t * t * x2 + t**3 * x3,
                            u**3 * y + 3 * u * u * t * y1 +
                            3 * u * t * t * y2 + t**3 * y3))
            prev_c, prev_q = (x2, y2), None
            x, y = x3, y3
        elif c in "QT":
            v = nums(4 if c == "Q" else 2)
            if len(v) < (4 if c == "Q" else 2): break
            if c == "Q":
                x1, y1, x2, y2 = v
                if rel:
                    x1, y1, x2, y2 = x + x1, y + y1, x + x2, y + y2
            else:
                x2, y2 = v
                if rel:
                    x2, y2 = x + x2, y + y2
                x1, y1 = (2 * x - prev_q[0], 2 * y - prev_q[1]) \
                    if prev_q else (x, y)
            for k in range(1, 17):
                t = k / 16; u = 1 - t
                pts.append((u * u * x + 2 * u * t * x1 + t * t * x2,
                            u * u * y + 2 * u * t * y1 + t * t * y2))
            prev_q, prev_c = (x1, y1), None
            x, y = x2, y2
        elif c == "A":
            v = nums(7)
            if len(v) < 7: break
            rx, ry, rot, large, sweep, x2, y2 = v
            if rel:
                x2, y2 = x + x2, y + y2
            pts += _arc_points(x, y, rx, ry, rot, large, sweep, x2, y2)
            prev_c = prev_q = None
            x, y = x2, y2
        else:
            break
    flush()
    return lines


def _arc_points(x1, y1, rx, ry, rot, large, sweep, x2, y2):
    """SVG endpoint arc -> sampled points (excluding start)."""
    if rx == 0 or ry == 0 or (x1 == x2 and y1 == y2):
        return [(x2, y2)]
    phi = math.radians(rot % 360)
    cp, sp = math.cos(phi), math.sin(phi)
    dx, dy = (x1 - x2) / 2, (y1 - y2) / 2
    x1p, y1p = cp * dx + sp * dy, -sp * dx + cp * dy
    lam = x1p**2 / rx**2 + y1p**2 / ry**2
    if lam > 1:
        rx, ry = rx * math.sqrt(lam), ry * math.sqrt(lam)
    num = rx**2 * ry**2 - rx**2 * y1p**2 - ry**2 * x1p**2
    den = rx**2 * y1p**2 + ry**2 * x1p**2
    co = math.sqrt(max(0.0, num / den))
    if bool(large) == bool(sweep):
        co = -co
    cxp, cyp = co * rx * y1p / ry, -co * ry * x1p / rx
    cx = cp * cxp - sp * cyp + (x1 + x2) / 2
    cy = sp * cxp + cp * cyp + (y1 + y2) / 2

    def ang(ux, uy, vx, vy):
        a = math.acos(max(-1, min(1, (ux * vx + uy * vy) /
                                  (math.hypot(ux, uy) * math.hypot(vx, vy)))))
        return -a if ux * vy - uy * vx < 0 else a

    ux, uy = (x1p - cxp) / rx, (y1p - cyp) / ry
    vx, vy = (-x1p - cxp) / rx, (-y1p - cyp) / ry
    start = ang(1, 0, ux, uy)
    delta = ang(ux, uy, vx, vy)
    if sweep and delta < 0:
        delta += 2 * math.pi
    if not sweep and delta > 0:
        delta -= 2 * math.pi
    steps = max(8, int(abs(delta) / (math.pi / 24)))
    out = []
    for k in range(1, steps + 1):
        t = start + delta * k / steps
        ex, ey = rx * math.cos(t), ry * math.sin(t)
        out.append((cp * ex - sp * ey + cx, sp * ex + cp * ey + cy))
    return out


# ------------------------------------------------------------ slide use
def add_icon(slide, icon_name, colour, x, y, size):
    """Place a bare icon picture at (x, y), size x size inches."""
    px = max(128, int(size * 300))
    pic = slide.shapes.add_picture(
        io.BytesIO(icon_png(icon_name, colour, px)),
        Inches(x), Inches(y), Inches(size), Inches(size))
    pic.shadow.inherit = False
    return pic


def add_icon_chip(slide, theme, icon_name, x, y, size,
                  style="rounded", filled=False,
                  icon_colour=None, chip_fill=None):
    """Icon in a rounded-square (default) or circle chip, theme colours.

    filled=False: light surface chip, primary icon (owner's sample look).
    filled=True:  primary chip, white icon.
    Returns the chip shape.
    """
    if style not in ("rounded", "circle"):
        raise ValueError("style must be 'rounded' or 'circle'")
    fill = chip_fill or (theme.primary if filled else theme.surface)
    colour = icon_colour or (theme.white if filled else theme.primary)
    if style == "circle":
        chip = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(size),
            Inches(size))
        chip.fill.solid(); chip.fill.fore_color.rgb = _rgb(fill)
        chip.line.color.rgb = _rgb(theme.border)
        chip.shadow.inherit = False
    else:
        chip = _rect(slide, x, y, size, size, fill,
                     line=theme.border, rounded=True)
        try:
            chip.adjustments[0] = 0.28  # squarer chip, like the sample
        except Exception:
            pass
    inset = size * 0.21
    add_icon(slide, icon_name, colour, x + inset, y + inset,
             size - 2 * inset)
    return chip
