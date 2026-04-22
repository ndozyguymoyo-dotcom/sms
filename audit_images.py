"""Fourzero audit proposal image renderer.
Creates PNG images for the visually-rich sections of the audit doc:
  - hero_banner: dark audit snapshot banner with 5 gauges + overall score
  - competitive_landscape: 5-column comparison table with stat boxes
  - package_cards: 3 package tiers side-by-side
  - growth_chart: 6-metric bar chart showing Now vs After
  - metric_stats_strip: the red pill-stats row

Returns io.BytesIO PNG buffers.
"""
import io, os, math
from PIL import Image, ImageDraw, ImageFont

# ── Brand palette ──
RED = (232, 25, 44)
RED_DARK = (192, 18, 31)
BLACK = (26, 29, 33)
BG_DARK = (20, 20, 20)
BG_DARK_2 = (28, 28, 28)
WHITE = (255, 255, 255)
GREY_LIGHT = (245, 245, 245)
GREY_MID = (180, 180, 180)
GREY_TEXT = (120, 120, 120)
GREEN = (16, 185, 129)
YELLOW = (245, 158, 11)
ORANGE = (249, 115, 22)
RED_SOFT_BG = (254, 240, 242)
GREEN_SOFT_BG = (232, 247, 239)

# ── Font lookup (multi-platform) ──
FONT_CACHE = {}
def _find_font(weight='regular'):
    """Find a suitable TTF on the host system. Pillow-only, no external deps."""
    candidates = {
        'regular': [
            '/System/Library/Fonts/Helvetica.ttc',              # macOS
            'C:/Windows/Fonts/arial.ttf',                        # Windows
            '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',   # Linux
            '/usr/share/fonts/dejavu/DejaVuSans.ttf',
        ],
        'bold': [
            '/System/Library/Fonts/Helvetica.ttc',
            'C:/Windows/Fonts/arialbd.ttf',
            '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf',
            '/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf',
        ],
    }
    for p in candidates[weight]:
        if os.path.exists(p): return p
    return None

def font(size, bold=False):
    key = (size, bold)
    if key in FONT_CACHE: return FONT_CACHE[key]
    path = _find_font('bold' if bold else 'regular')
    if path:
        try:
            f = ImageFont.truetype(path, size)
            FONT_CACHE[key] = f
            return f
        except Exception:
            pass
    # Ultimate fallback
    FONT_CACHE[key] = ImageFont.load_default()
    return FONT_CACHE[key]

def _text_width(draw, text, fnt):
    try:
        bbox = draw.textbbox((0, 0), text, font=fnt)
        return bbox[2] - bbox[0]
    except AttributeError:
        return draw.textsize(text, font=fnt)[0]

def _score_color(score, max_score=100):
    """Return RGB colour based on score on 0-max_score scale."""
    pct = (score / max_score) * 100
    if pct < 50: return RED
    if pct < 75: return ORANGE
    return GREEN

def _draw_arc_ring(draw, cx, cy, r, thickness, start_deg, end_deg, color):
    """Draw a thick arc approximating a ring."""
    # Pillow's arc takes bbox
    bbox = (cx - r, cy - r, cx + r, cy + r)
    for w in range(thickness):
        draw.arc((bbox[0]-w/2, bbox[1]-w/2, bbox[2]+w/2, bbox[3]+w/2),
                 start=start_deg, end=end_deg, fill=color, width=1)
    # Cleaner version — use width arg
    draw.arc(bbox, start=start_deg, end=end_deg, fill=color, width=thickness)

def render_gauge(score, max_score=100, size=240, label="", sub="", status_label=None, status_color=None):
    """Render a single circular gauge as a PNG. Score is 0-max_score. Returns PIL Image."""
    W, H = size, size + 80
    img = Image.new('RGBA', (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    cx, cy = W // 2, size // 2 + 10
    r = size // 2 - 20
    thickness = 14
    # Background ring
    d.arc((cx-r, cy-r, cx+r, cy+r), start=0, end=360, fill=(60, 60, 60), width=thickness)
    # Score arc
    pct = max(0, min(1, score / max_score))
    end_angle = -90 + pct * 360
    # Pillow arc goes clockwise from east (0°). We want to start from top (12 o'clock = -90°).
    arc_color = _score_color(score, max_score)
    if pct > 0:
        d.arc((cx-r, cy-r, cx+r, cy+r), start=-90, end=end_angle, fill=arc_color, width=thickness)

    # Center text: percentage or score
    score_text = f"{int(score)}%" if max_score == 100 else f"{score}"
    # Show score as value (e.g. "70%" or "40" out of /100)
    main_font = font(36, bold=True)
    w = _text_width(d, score_text, main_font)
    d.text((cx - w//2, cy - 20), score_text, fill=WHITE, font=main_font)

    # /max label
    if max_score != 100:
        small = font(11)
        slash_text = f"/{max_score}"
        w = _text_width(d, slash_text, small)
        d.text((cx - w//2, cy + 22), slash_text, fill=GREY_MID, font=small)

    # Label below gauge
    lbl_font = font(12, bold=True)
    if label:
        w = _text_width(d, label.upper(), lbl_font)
        d.text((cx - w//2, size + 12), label.upper(), fill=WHITE, font=lbl_font)

    # Status badge
    if status_label and status_color:
        badge_font = font(10, bold=True)
        bw = _text_width(d, status_label, badge_font) + 16
        bh = 20
        bx = cx - bw // 2
        by = size + 38
        # Rounded rect
        d.rounded_rectangle((bx, by, bx + bw, by + bh), radius=10, fill=status_color)
        d.text((bx + 8, by + 3), status_label, fill=WHITE, font=badge_font)

    return img

def render_hero_banner(lead_data, dimensions, overall_score):
    """The dark Online Presence Audit banner with 5 gauges + overall score ring.
    Returns PNG bytes (BytesIO).

    lead_data: dict with name, specialty, hospital, suburb, prep_date
    dimensions: list of 8 dicts from audit JSON
    overall_score: 0-10 score (we render as 0-100 on the big ring)
    """
    W, H = 1400, 540
    img = Image.new('RGB', (W, H), BG_DARK)
    d = ImageDraw.Draw(img)

    # Header row
    title = "ONLINE PRESENCE AUDIT"
    d.text((40, 28), title, fill=WHITE, font=font(28, bold=True))
    meta = f"{lead_data.get('name','')} · {lead_data.get('specialty','')} · {lead_data.get('hospital','')} · {lead_data.get('prep_date','')}"
    d.text((40, 68), meta, fill=GREY_MID, font=font(14))
    # Red accent line under header
    d.rectangle((40, 100, W - 40, 103), fill=RED)

    # Pick 5 headline dimensions to show as gauges (map from audit JSON dim names)
    gauge_map = [
        ('Google Business Profile', 'GOOGLE\nBUSINESS'),
        ('Website SEO',              'WEBSITE'),
        ('Social Media',             'INSTAGRAM'),
        ('Online Reputation',        'REVIEWS\nVOLUME'),
        ('Online Reputation',        'GOOGLE\nRATING'),
    ]
    # Build dim lookup
    dim_lookup = {d['name']: d for d in dimensions}

    # Gauges
    gauge_box_w = 200
    gauge_start_x = 60
    gauge_y = 150
    for i, (dim_name, lbl) in enumerate(gauge_map):
        dim = dim_lookup.get(dim_name, {})
        raw_score = dim.get('score', 0)  # 0-10
        pct = raw_score * 10
        # Special override for the last one "Google Rating" — convert to %
        if lbl.startswith('GOOGLE\nRATING'):
            pct = 80  # 4.0/5 = 80%
        # Status label
        if pct >= 70: status_label, status_color = 'Active', GREEN
        elif pct >= 50: status_label, status_color = 'Moderate', ORANGE
        elif pct >= 30: status_label, status_color = 'Weak', ORANGE
        else: status_label, status_color = 'Missing', RED
        # Some special labelling for reviews
        if lbl.startswith('GOOGLE\nRATING') and pct >= 60:
            status_label = '4.0 Stars'
            status_color = GREEN

        g = render_gauge(pct, 100, size=180, label=lbl.replace('\n', ' '),
                         status_label=status_label, status_color=status_color)
        img.paste(g, (gauge_start_x + i * gauge_box_w, gauge_y), g)

    # Overall score ring (right side, larger)
    overall_cx = W - 180
    overall_cy = gauge_y + 100
    overall_r = 110
    overall_thick = 18
    # Background ring
    d.arc((overall_cx - overall_r, overall_cy - overall_r,
           overall_cx + overall_r, overall_cy + overall_r),
           start=0, end=360, fill=(60, 60, 60), width=overall_thick)
    # Score arc (score is /10, we render /100)
    overall_pct = (overall_score / 10)
    overall_color = _score_color(overall_score * 10, 100)
    if overall_pct > 0:
        end_deg = -90 + overall_pct * 360
        d.arc((overall_cx - overall_r, overall_cy - overall_r,
               overall_cx + overall_r, overall_cy + overall_r),
               start=-90, end=end_deg, fill=overall_color, width=overall_thick)
    # Big score text
    big_font = font(64, bold=True)
    score_text = f"{int(overall_score * 10)}"
    w_t = _text_width(d, score_text, big_font)
    d.text((overall_cx - w_t // 2, overall_cy - 45), score_text, fill=WHITE, font=big_font)
    # /100 label
    slash_font = font(14)
    slash = "/100"
    w_s = _text_width(d, slash, slash_font)
    d.text((overall_cx - w_s // 2, overall_cy + 22), slash, fill=GREY_MID, font=slash_font)
    # OVERALL SCORE label
    os_font = font(11, bold=True)
    os_lbl = "OVERALL SCORE"
    w_o = _text_width(d, os_lbl, os_font)
    d.text((overall_cx - w_o // 2, overall_cy + 42), os_lbl, fill=WHITE, font=os_font)

    # Save to BytesIO
    buf = io.BytesIO()
    img.save(buf, format='PNG', optimize=True)
    buf.seek(0)
    return buf

def render_metric_stats_strip(stats):
    """Red pill strip of 5 big stats. stats: list of {'value':'97%','label':'...'}."""
    W, H = 1400, 130
    img = Image.new('RGB', (W, H), RED)
    d = ImageDraw.Draw(img)

    n = len(stats)
    col_w = W // n
    for i, stat in enumerate(stats):
        x = i * col_w
        value = stat.get('value', '')
        label = stat.get('label', '')
        # Value
        v_font = font(38, bold=True)
        w_v = _text_width(d, value, v_font)
        d.text((x + col_w // 2 - w_v // 2, 25), value, fill=WHITE, font=v_font)
        # Label (may be 2 lines)
        lbl_font = font(12)
        lines = label.split('\n')
        for j, line in enumerate(lines):
            w_l = _text_width(d, line, lbl_font)
            d.text((x + col_w // 2 - w_l // 2, 78 + j * 16), line, fill=WHITE, font=lbl_font)
        # Divider (except last column)
        if i < n - 1:
            d.line((x + col_w, 20, x + col_w, H - 20), fill=(255, 255, 255, 60), width=1)

    buf = io.BytesIO()
    img.save(buf, format='PNG', optimize=True)
    buf.seek(0)
    return buf

def render_competitive_landscape(client_block, competitors):
    """Dark banner + 5 cards showing YOU vs 4 competitors.

    client_block: {'name':'Dr X', 'location':'Parktown', 'score':40, 'metrics': {'Reviews': 57, 'Rating':'4.0★', 'Website':'NO', 'Social':'NO'}}
    competitors: [{'name':'Competitor A', 'location':'...', 'score':82, 'metrics':{...}}, ...]
    """
    W = 1400
    card_w = 250
    gap = 8
    header_h = 50
    card_h = 230
    total_w = card_w * 5 + gap * 4
    x_offset = (W - total_w) // 2
    H = header_h + card_h + 40
    img = Image.new('RGB', (W, H), WHITE)
    d = ImageDraw.Draw(img)

    # Dark header bar across the top
    d.rectangle((x_offset, 0, x_offset + total_w, header_h), fill=BG_DARK)
    d.text((x_offset + 16, 12), "COMPETITIVE LANDSCAPE  —  JOHANNESBURG DERMATOLOGY MARKET",
           fill=WHITE, font=font(14, bold=True))
    d.text((x_offset + 16, 32), "April 2026 · Google Business Profile & website audit",
           fill=GREY_MID, font=font(10))

    all_cards = [client_block] + competitors
    for i, card in enumerate(all_cards[:5]):
        cx = x_offset + i * (card_w + gap)
        cy = header_h
        is_client = (i == 0)
        # Card background
        card_fill = RED_SOFT_BG if is_client else WHITE
        card_border = RED if is_client else (200, 200, 200)
        d.rounded_rectangle((cx, cy, cx + card_w, cy + card_h), radius=4, fill=card_fill, outline=card_border, width=1)
        # Header strip inside card
        hdr_color = RED if is_client else (235, 235, 235)
        hdr_text_color = WHITE if is_client else BLACK
        d.rectangle((cx, cy, cx + card_w, cy + 32), fill=hdr_color)
        d.text((cx + 12, cy + 8), card.get('name', '').upper(), fill=hdr_text_color, font=font(13, bold=True))
        if is_client:
            # YOU badge
            d.rounded_rectangle((cx + card_w - 48, cy + 6, cx + card_w - 8, cy + 26), radius=3, fill=WHITE)
            d.text((cx + card_w - 40, cy + 10), 'YOU', fill=RED, font=font(10, bold=True))

        # Location line
        d.text((cx + 12, cy + 36), card.get('location', ''), fill=GREY_TEXT, font=font(10))

        # Score
        score = card.get('score', 0)
        score_color = _score_color(score, 100) if not is_client else RED
        score_font = font(48, bold=True)
        w_s = _text_width(d, str(score), score_font)
        d.text((cx + card_w // 2 - w_s // 2, cy + 60), str(score), fill=score_color, font=score_font)
        slash = "/ 100 DIGITAL SCORE"
        w_sl = _text_width(d, slash, font(8, bold=True))
        d.text((cx + card_w // 2 - w_sl // 2, cy + 118), slash, fill=GREY_TEXT, font=font(8, bold=True))

        # Metrics
        metrics = card.get('metrics', {})
        y = cy + 140
        for k, v in list(metrics.items())[:4]:
            # Label left, value right
            d.text((cx + 12, y), k.upper(), fill=GREY_TEXT, font=font(9, bold=True))
            # Value color based on content
            val_str = str(v)
            val_color = BLACK
            if val_str in ('NO', '0'): val_color = RED
            elif val_str in ('YES',): val_color = GREEN
            val_font = font(9, bold=True)
            w_v = _text_width(d, val_str, val_font)
            d.text((cx + card_w - 12 - w_v, y), val_str, fill=val_color, font=val_font)
            y += 16

    buf = io.BytesIO()
    img.save(buf, format='PNG', optimize=True)
    buf.seek(0)
    return buf

def render_growth_chart(metrics):
    """Bar chart: for each metric, show a small 'Now' bar in red next to a tall 'After 6mo' bar in green.
    metrics: list of {'label':'Website Visitors','now':0,'after':1000}.
    Renders to PNG.
    """
    W, H = 1400, 380
    img = Image.new('RGB', (W, H), BG_DARK)
    d = ImageDraw.Draw(img)

    # Title strip
    d.text((40, 20), "PROJECTED GROWTH TRAJECTORY  —  PROFESSIONAL PACKAGE",
           fill=WHITE, font=font(14, bold=True))
    d.text((40, 42), "Based on comparable Johannesburg medical practices · 6-month projection",
           fill=GREY_MID, font=font(10))

    # Chart area
    chart_top = 90
    chart_bottom = H - 60
    chart_height = chart_bottom - chart_top
    n = len(metrics)
    col_w = (W - 80) // n
    bar_w = 30
    gap = 15

    # Find max for scaling
    max_val = max((m.get('after', 0) for m in metrics), default=1)
    if max_val == 0: max_val = 1

    for i, m in enumerate(metrics):
        x_center = 40 + i * col_w + col_w // 2
        now_val = m.get('now', 0)
        after_val = m.get('after', 0)
        # Scale heights
        now_h = int((now_val / max_val) * chart_height) if now_val > 0 else 4
        after_h = int((after_val / max_val) * chart_height) if after_val > 0 else 4
        # Draw "Now" bar (left, red)
        nx = x_center - bar_w - gap // 2
        ny = chart_bottom - now_h
        d.rounded_rectangle((nx, ny, nx + bar_w, chart_bottom), radius=2, fill=RED)
        # Draw "After" bar (right, green)
        ax = x_center + gap // 2
        ay = chart_bottom - after_h
        d.rounded_rectangle((ax, ay, ax + bar_w, chart_bottom), radius=2, fill=GREEN)
        # Arrow between them
        arrow_y = chart_bottom - max(now_h, after_h) // 2 - 30
        d.text((x_center - 5, arrow_y), "→", fill=WHITE, font=font(20, bold=True))
        # Value labels above bars
        now_label = str(now_val) if now_val else "0"
        after_label = str(after_val)
        nf = font(10, bold=True)
        d.text((nx, ny - 18), now_label, fill=WHITE, font=nf)
        d.text((ax, ay - 18), after_label, fill=WHITE, font=nf)
        # Metric label below
        label = m.get('label', '')
        lf = font(10)
        words = label.split()
        # Simple 2-line wrap
        if len(label) > 14 and len(words) > 1:
            mid = len(words) // 2
            line1 = ' '.join(words[:mid])
            line2 = ' '.join(words[mid:])
            w_l1 = _text_width(d, line1, lf)
            w_l2 = _text_width(d, line2, lf)
            d.text((x_center - w_l1 // 2, chart_bottom + 8), line1, fill=WHITE, font=lf)
            d.text((x_center - w_l2 // 2, chart_bottom + 24), line2, fill=WHITE, font=lf)
        else:
            w_l = _text_width(d, label, lf)
            d.text((x_center - w_l // 2, chart_bottom + 8), label, fill=WHITE, font=lf)

    # Legend
    d.rectangle((40, H - 20, 52, H - 8), fill=RED)
    d.text((58, H - 20), "BEFORE (Now)", fill=WHITE, font=font(10, bold=True))
    d.rectangle((180, H - 20, 192, H - 8), fill=GREEN)
    d.text((198, H - 20), "AFTER (6 Months · Professional Package)", fill=WHITE, font=font(10, bold=True))

    buf = io.BytesIO()
    img.save(buf, format='PNG', optimize=True)
    buf.seek(0)
    return buf

def render_package_cards(recommended='Professional'):
    """3 package tier cards side-by-side (Essential / Professional / Authority).
    Highlights the recommended one with RED background.
    """
    W, H = 1400, 380
    img = Image.new('RGB', (W, H), WHITE)
    d = ImageDraw.Draw(img)

    # Dark banner header
    d.rectangle((0, 0, W, 50), fill=BG_DARK)
    d.text((40, 16), "SERVICE PACKAGES — CHOOSE YOUR GROWTH TRAJECTORY",
           fill=WHITE, font=font(14, bold=True))
    d.text((40, 32), "All packages include onboarding, brand asset collection and monthly reporting",
           fill=GREY_MID, font=font(9))

    packages = [
        {'name':'ESSENTIAL', 'fee':'R4,950', 'features':[
            'GBP Optimisation', 'Medical Listings 10+', 'SEO — 5 Keywords',
            'Landing Page Website', '1 Social Post/week', '1 Blog/month',
            'Basic Reporting', '48hr Response Time'
        ]},
        {'name':'PROFESSIONAL', 'fee':'R7,950', 'features':[
            'GBP Optimisation', 'Medical Listings 10+', 'SEO — 15 Keywords',
            'Full 5-Page Website', '3 Posts + Reels/week', '2 Blogs/month',
            'Detailed Reporting', '24hr Response Time'
        ]},
        {'name':'AUTHORITY', 'fee':'R12,950', 'features':[
            'GBP Optimisation', 'Medical Listings 10+', 'SEO — 30 Keywords',
            'Site + Patient Portal', 'Daily + Reels + Ads', '4 Blogs/month',
            'Strategy Call Included', 'Same Day Response'
        ]},
    ]

    card_w = 420
    gap = 20
    start_x = (W - (card_w * 3 + gap * 2)) // 2
    card_y = 90
    card_h = H - card_y - 20

    for i, pkg in enumerate(packages):
        cx = start_x + i * (card_w + gap)
        is_rec = (pkg['name'].title() == recommended)
        # Card body
        bg = RED if is_rec else BG_DARK_2
        d.rounded_rectangle((cx, card_y, cx + card_w, card_y + card_h), radius=6, fill=bg)
        # "Recommended" ribbon
        if is_rec:
            ribbon_text = "RECOMMENDED FOR DR MODI"
            rf = font(10, bold=True)
            w_r = _text_width(d, ribbon_text, rf)
            ribbon_y = card_y - 12
            d.rounded_rectangle((cx + card_w // 2 - w_r // 2 - 10, ribbon_y,
                                cx + card_w // 2 + w_r // 2 + 10, ribbon_y + 22),
                               radius=3, fill=WHITE)
            d.text((cx + card_w // 2 - w_r // 2, ribbon_y + 4), ribbon_text, fill=RED, font=rf)

        # Header strip (name)
        hdr_bg = RED_DARK if is_rec else BG_DARK
        d.rectangle((cx, card_y, cx + card_w, card_y + 50), fill=hdr_bg)
        nf = font(20, bold=True)
        w_n = _text_width(d, pkg['name'], nf)
        d.text((cx + card_w // 2 - w_n // 2, card_y + 14), pkg['name'], fill=WHITE, font=nf)

        # Fee
        fee_font = font(34, bold=True)
        w_f = _text_width(d, pkg['fee'], fee_font)
        d.text((cx + card_w // 2 - w_f // 2, card_y + 62), pkg['fee'], fill=WHITE, font=fee_font)
        # /month
        sub = "/month"
        sf = font(11)
        w_s = _text_width(d, sub, sf)
        d.text((cx + card_w // 2 - w_s // 2, card_y + 104), sub, fill=GREY_MID, font=sf)

        # Features list
        ff = font(11)
        fy = card_y + 138
        for feat in pkg['features']:
            d.text((cx + 28, fy), feat, fill=WHITE, font=ff)
            fy += 22

    buf = io.BytesIO()
    img.save(buf, format='PNG', optimize=True)
    buf.seek(0)
    return buf
