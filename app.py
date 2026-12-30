import io, json, os, re, threading, time, uuid, zipfile
from functools import lru_cache
from pathlib import Path
import pandas as pd
from flask import Flask, request, send_file, jsonify
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor

app = Flask(__name__)
FONT = Path(__file__).parent / "fonts"

FONTS = {  # name: (regular, bold, PowerPoint family, italic)
    "Sans": ("DejaVuSans.ttf", "DejaVuSans-Bold.ttf", "DejaVu Sans", False),
    "Serif": ("DejaVuSerif.ttf", "DejaVuSerif-Bold.ttf", "DejaVu Serif", False),
    "Poppins": ("Poppins-Regular.ttf", "Poppins-Bold.ttf", "Poppins", False),
    "Mono": ("DejaVuSansMono.ttf", "DejaVuSansMono-Bold.ttf", "DejaVu Sans Mono", False),
    "Italic": ("LiberationSerif-Italic.ttf", "LiberationSerif-BoldItalic.ttf", "Liberation Serif", True),
}
HEX = re.compile(r"#[0-9a-fA-F]{6}")

BUILTIN_TEMPLATES = {
    "royal_navy": "Royal Navy",
    "emerald_classic": "Emerald Classic",
    "violet_modern": "Modern Violet",
    "amber_minimal": "Warm Gold",
}

ADMIN_LOGS = []
JOBS = {}
ADMIN_USER = "admin@kmunitech"
ADMIN_PASS = "Admin@100625"


@lru_cache(maxsize=64)
def _cached_font(font_name, bold, size):
    return ImageFont.truetype(str(FONT / FONTS[font_name][1 if bold else 0]), size)


def font(style, size):
    return _cached_font(style[0], bool(style[1]), size)


def _draw_royal_navy(W, H):
    img = Image.new("RGB", (W, H), (253, 252, 248))
    d = ImageDraw.Draw(img)
    navy, gold, pale = (15, 36, 74), (194, 155, 62), (235, 224, 194)
    # Top-right geometric navy ribbon + gold accent
    d.polygon([(int(W * 0.62), 0), (W, 0), (W, int(H * 0.24)), (int(W * 0.80), int(H * 0.13))], fill=navy)
    d.polygon([(int(W * 0.59), 0), (int(W * 0.62), 0), (int(W * 0.80), int(H * 0.13)), (W, int(H * 0.24)), (W, int(H * 0.258)), (int(W * 0.788), int(H * 0.145))], fill=gold)
    # Bottom-left geometric navy ribbon + gold accent
    d.polygon([(0, int(H * 0.78)), (int(W * 0.22), int(H * 0.89)), (int(W * 0.36), H), (0, H)], fill=navy)
    d.polygon([(0, int(H * 0.764)), (int(W * 0.23), int(H * 0.876)), (int(W * 0.382), H), (int(W * 0.36), H), (int(W * 0.22), int(H * 0.89)), (0, int(H * 0.78))], fill=gold)
    # Subtle inner border
    d.rectangle((38, 38, W - 38, H - 38), outline=gold, width=3)
    d.rectangle((50, 50, W - 50, H - 50), outline=pale, width=2)
    return img


def _draw_emerald_classic(W, H):
    img = Image.new("RGB", (W, H), (250, 252, 249))
    d = ImageDraw.Draw(img)
    emerald, sage, gold = (16, 78, 62), (186, 214, 202), (188, 152, 66)
    # Outer solid frame
    d.rectangle((0, 0, W - 1, H - 1), outline=emerald, width=28)
    d.rectangle((38, 38, W - 39, H - 39), outline=gold, width=4)
    d.rectangle((52, 52, W - 53, H - 53), outline=sage, width=2)
    # Minimal corner triangles
    c = 84
    for pts in [
        [(28, 28), (28 + c, 28), (28, 28 + c)],
        [(W - 28, 28), (W - 28 - c, 28), (W - 28, 28 + c)],
        [(28, H - 28), (28 + c, H - 28), (28, H - 28 - c)],
        [(W - 28, H - 28), (W - 28 - c, H - 28), (W - 28, H - 28 - c)],
    ]:
        d.polygon(pts, fill=emerald)
    # Subtle bottom bar
    d.rectangle((int(W * 0.25), H - 62, int(W * 0.75), H - 56), fill=gold)
    return img


def _draw_violet_modern(W, H):
    img = Image.new("RGB", (W, H), (252, 251, 255))
    d = ImageDraw.Draw(img)
    deep, mid, soft = (72, 33, 168), (124, 77, 235), (226, 218, 250)
    # Clean diagonal corner ribbons
    d.polygon([(0, 0), (int(W * 0.28), 0), (0, int(H * 0.24))], fill=deep)
    d.polygon([(int(W * 0.28), 0), (int(W * 0.34), 0), (0, int(H * 0.30)), (0, int(H * 0.24))], fill=mid)
    d.polygon([(W, H), (int(W * 0.72), H), (W, int(H * 0.76))], fill=deep)
    d.polygon([(int(W * 0.72), H), (int(W * 0.66), H), (W, int(H * 0.70)), (W, int(H * 0.76))], fill=mid)
    # Hairline rounded frame effect
    d.rounded_rectangle((42, 42, W - 42, H - 42), radius=18, outline=soft, width=4)
    d.rounded_rectangle((56, 56, W - 56, H - 56), radius=12, outline=mid, width=2)
    return img


def _draw_amber_minimal(W, H):
    img = Image.new("RGB", (W, H), (255, 252, 244))
    d = ImageDraw.Draw(img)
    bronze, gold, cream = (120, 82, 34), (212, 168, 72), (242, 232, 206)
    d.rectangle((32, 32, W - 32, H - 32), outline=bronze, width=5)
    d.rectangle((48, 48, W - 48, H - 48), outline=gold, width=2)
    d.rectangle((60, 60, W - 60, H - 60), outline=cream, width=2)
    # Clean top & bottom accent bars
    d.rectangle((int(W * 0.35), 26, int(W * 0.65), 38), fill=gold)
    d.rectangle((int(W * 0.35), H - 38, int(W * 0.65), H - 26), fill=gold)
    # Corner square ornaments
    for cx, cy in [(48, 48), (W - 48, 48), (48, H - 48), (W - 48, H - 48)]:
        d.rectangle((cx - 10, cy - 10, cx + 10, cy + 10), fill=bronze)
        d.rectangle((cx - 5, cy - 5, cx + 5, cy + 5), fill=gold)
    return img


@lru_cache(maxsize=8)
def builtin_template_image(name, W=1600, H=1131):
    makers = {
        "royal_navy": _draw_royal_navy,
        "emerald_classic": _draw_emerald_classic,
        "violet_modern": _draw_violet_modern,
        "amber_minimal": _draw_amber_minimal,
    }
    if name not in makers:
        raise ValueError(f"Unknown template '{name}'.")
    return makers[name](W, H)


@lru_cache(maxsize=8)
def builtin_template_png(name):
    buf = io.BytesIO()
    builtin_template_image(name).save(buf, "PNG")
    return buf.getvalue()


def parse_runs(form):
    """Editor text as [(char, style)], style = (font, bold, colour, highlight)."""
    chars = []
    for r in json.loads(form.get("runs", "[]")):
        name = r.get("f") if r.get("f") in FONTS else "Sans"
        colour = r.get("c") if HEX.fullmatch(r.get("c") or "") else form["color"]
        hl = r.get("h") if HEX.fullmatch(r.get("h") or "") else None
        chars += [(ch, (name, bool(r.get("b")), colour, hl)) for ch in str(r.get("t", ""))]
    return chars


def read_data(f):
    if f.filename.lower().endswith(".csv"):
        df = pd.read_csv(f, dtype=str, encoding="utf-8-sig")
    else:
        df = pd.read_excel(f, dtype=str)
    df = df.dropna(how="all").fillna("")
    if df.empty:
        raise ValueError("The data file has no rows.")
    return df.to_dict("records")


COLUMN_ALIASES = {
    "Domain": ("Course",),
    "Course": ("Domain",),
    "Company Name": ("Organisation", "Company"),
    "Organisation": ("Company Name", "Company"),
    "Completion Date": ("End", "Date"),
    "End": ("Completion Date", "Date"),
    "Certificate ID": ("ID",),
    "ID": ("Certificate ID",),
}


def fill(chars, row, allow_missing=False):
    """Replace {Column}; the value takes the style of the opening brace."""
    text = "".join(ch for ch, _ in chars)
    out, last = [], 0
    for m in re.finditer(r"\{([^{}|]+)(\|upper)?\}", text):
        key = m.group(1)
        resolved = key if key in row else next((a for a in COLUMN_ALIASES.get(key, ()) if a in row), None)
        if resolved is None:
            if allow_missing:
                out += chars[last:m.start()]
                last = m.end()
                continue
            raise ValueError(f"No column called '{key}' in your data.")
        value = str(row[resolved]).strip()
        value = value.upper() if m.group(2) else value
        out += chars[last:m.start()] + [(ch, chars[m.start()][1]) for ch in value]
        last = m.end()
    return out + chars[last:]


def segments(chars):
    """Join neighbouring characters that share a style."""
    out = []
    for ch, style in chars:
        if out and out[-1][1] == style:
            out[-1][0] += ch
        else:
            out.append([ch, style])
    return out


def line_width(chars, size):
    return sum(font(st, size).getlength(t) for t, st in segments(chars))


def wrap(chars, size, max_w):
    lines = []
    # Split on explicit newlines first so multi-part sentences break cleanly
    segments_by_nl = [[]]
    for ch, st in chars:
        if ch == "\n":
            segments_by_nl.append([])
        else:
            segments_by_nl[-1].append((ch, st))

    for seg_chars in segments_by_nl:
        words, line, spaces = [[]], [], []
        for ch, st in seg_chars:
            if ch.isspace():
                if words[-1]:
                    words.append([])
                    spaces.append((" ", st))
            else:
                words[-1].append((ch, st))
        for i, word in enumerate(words):
            if not word:
                continue
            joined = line + [spaces[i - 1]] + word if line else word
            if line and line_width(joined, size) > max_w:
                lines.append(line)
                line = word
            else:
                line = joined
        if line:
            lines.append(line)
    return lines


def blocks(row, form, W, H):
    ident = [(ch, ("Sans", False, form["color"], None)) for ch in form.get("id", "")]
    try:
        part_sizes = json.loads(form.get("part_sizes") or "[]")
    except Exception:
        part_sizes = []

    for key, chars in (("body", parse_runs(form)), ("id", ident)):
        default_pct = float(form[key + "_size"])
        x = W * float(form[key + "_x"]) / 100
        y = H * float(form[key + "_y"]) / 100
        max_w = W * float(form["width"]) / 100 if key == "body" else W

        if key == "body" and part_sizes:
            filled = fill(chars, row)
            parts = [[]]
            for ch, st in filled:
                if ch == "\n":
                    parts.append([])
                else:
                    parts[-1].append((ch, st))
            cy = y
            for pidx, pchars in enumerate(parts):
                pct = float(part_sizes[pidx]) if pidx < len(part_sizes) and part_sizes[pidx] else default_pct
                size = max(8, int(H * pct / 100))
                for line in wrap(pchars, size, max_w):
                    yield segments(line), line_width(line, size), size, x, cy
                    cy += size * 1.8
        else:
            size = max(8, int(H * default_pct / 100))
            for n, line in enumerate(wrap(fill(chars, row, allow_missing=(key == "id")), size, max_w)):
                yield segments(line), line_width(line, size), size, x, y + n * size * 1.8


def _fit_overlay(img_obj, max_w, max_h):
    ow, oh = img_obj.size
    if ow <= 0 or oh <= 0:
        return img_obj
    scale = min(max_w / ow, max_h / oh)
    nw, nh = max(1, int(ow * scale)), max(1, int(oh * scale))
    return img_obj.resize((nw, nh), Image.Resampling.LANCZOS)


def _read_optional_image(field_name):
    f = request.files.get(field_name)
    if f and f.filename:
        return Image.open(f).convert("RGBA")
    return None


def _signatory_value(row, form):
    manual = (form.get("signatory_name") or "").strip()
    if manual:
        return manual
    for key in ("Signatory Name", "Signatory", "Authorised Signatory"):
        if key in row and str(row[key]).strip():
            return str(row[key]).strip()
    return ""


def _read_extra_signatures():
    files = request.files.getlist("extra_sigs")
    pos_raw = request.form.get("extra_sigs_pos", "[]")
    try:
        positions = json.loads(pos_raw)
    except Exception:
        positions = []
    out = []
    for idx, f in enumerate(files):
        if f and f.filename:
            im = Image.open(f).convert("RGBA")
            pos = positions[idx] if idx < len(positions) and isinstance(positions[idx], dict) else {}
            x = float(pos.get("x", 24 + (idx * 26) % 60))
            y = float(pos.get("y", 78))
            out.append((im, x, y))
    return out


def render(tpl, row, form, logo_img=None, sig_img=None, extra_sigs=None):
    img = tpl.copy()
    W, H = img.size
    d = ImageDraw.Draw(img)

    # Optional organisation logo (top center)
    if logo_img is not None:
        logo = _fit_overlay(logo_img, W * 0.18, H * 0.10)
        lx = int(W * 0.50 - logo.width / 2)
        ly = int(H * 0.115 - logo.height / 2)
        img.paste(logo, (lx, max(0, ly)), logo)

    # Optional authorised signature & signatory name (bottom right)
    sig_name = _signatory_value(row, form)
    if sig_img is not None or sig_name:
        line_cx = W * 0.76
        line_y = int(H * 0.815)
        line_hw = int(W * 0.11)
        if sig_img is not None:
            sig = _fit_overlay(sig_img, W * 0.20, H * 0.085)
            sx = int(line_cx - sig.width / 2)
            sy = line_y - sig.height - 6
            img.paste(sig, (sx, max(0, sy)), sig)
        d.line([(int(line_cx - line_hw), line_y), (int(line_cx + line_hw), line_y)],
               fill=form.get("color", "#0b2447"), width=max(1, int(H * 0.0022)))
        if sig_name:
            ssz = max(10, int(H * 0.022))
            sft = font(("Sans", True, form.get("color", "#0b2447"), None), ssz)
            sw = sft.getlength(sig_name)
            d.text((line_cx - sw / 2, line_y + int(ssz * 1.15)), sig_name,
                   font=sft, fill=form.get("color", "#0b2447"), anchor="ls")

    # Extra drag-and-drop e-signatures
    if extra_sigs:
        for esig_im, ex_pct, ey_pct in extra_sigs:
            esig = _fit_overlay(esig_im, W * 0.18, H * 0.085)
            ex = int(W * ex_pct / 100 - esig.width / 2)
            ey = int(H * ey_pct / 100 - esig.height / 2)
            img.paste(esig, (max(0, ex), max(0, ey)), esig)

    for segs, width, size, x, y in blocks(row, form, W, H):
        for highlights in (True, False):
            cx = x - width / 2
            for text, st in segs:
                ft = font(st, size)
                w = ft.getlength(text)
                if highlights and st[3]:
                    d.rectangle((cx, y - size * .65, cx + w, y + size * .65), fill=st[3])
                elif not highlights:
                    d.text((cx, y + size * .35), text, font=ft, fill=st[2], anchor="ls")
                cx += w
    return img


def pptx_file(tpl, rows, form, logo_img=None, sig_img=None):
    W, H = tpl.size
    k = 9144000 / W
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(9144000), Emu(int(H * k))
    bg = io.BytesIO()
    tpl.save(bg, "PNG")

    logo_bytes, logo_size = None, (0, 0)
    if logo_img is not None:
        logo = _fit_overlay(logo_img, W * 0.18, H * 0.10)
        b = io.BytesIO()
        logo.save(b, "PNG")
        logo_bytes, logo_size = b.getvalue(), logo.size

    sig_bytes, sig_size = None, (0, 0)
    if sig_img is not None:
        sig = _fit_overlay(sig_img, W * 0.20, H * 0.085)
        b = io.BytesIO()
        sig.save(b, "PNG")
        sig_bytes, sig_size = b.getvalue(), sig.size

    for row in rows:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        bg.seek(0)
        slide.shapes.add_picture(bg, 0, 0, prs.slide_width, prs.slide_height)

        if logo_bytes is not None:
            lw, lh = logo_size
            lx = W * 0.50 - lw / 2
            ly = max(0, H * 0.115 - lh / 2)
            slide.shapes.add_picture(io.BytesIO(logo_bytes), int(lx * k), int(ly * k),
                                     int(lw * k), int(lh * k))

        sig_name = _signatory_value(row, form)
        if sig_bytes is not None or sig_name:
            line_cx = W * 0.76
            line_y = H * 0.815
            line_hw = W * 0.11
            if sig_bytes is not None:
                sw, sh = sig_size
                sx = line_cx - sw / 2
                sy = max(0, line_y - sh - 6)
                slide.shapes.add_picture(io.BytesIO(sig_bytes), int(sx * k), int(sy * k),
                                         int(sw * k), int(sh * k))
            rule = slide.shapes.add_shape(1, int((line_cx - line_hw) * k), int(line_y * k),
                                          int(line_hw * 2 * k), max(1, int(H * 0.0022 * k)))
            rule.fill.solid()
            rule.fill.fore_color.rgb = RGBColor.from_string(form.get("color", "#0b2447")[1:].upper())
            rule.line.fill.background()
            if sig_name:
                ssz = max(10, int(H * 0.022))
                sbw = W * 0.30
                sbox = slide.shapes.add_textbox(int((line_cx - sbw / 2) * k), int((line_y + ssz * 0.15) * k),
                                                int(sbw * k), int(ssz * 1.5 * k))
                tf = sbox.text_frame
                tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
                p = tf.paragraphs[0]
                p.alignment = 2
                r = p.add_run()
                r.text = sig_name
                r.font.name = "DejaVu Sans"
                r.font.bold = True
                r.font.size = Pt(ssz * k / 12700)
                r.font.color.rgb = RGBColor.from_string(form.get("color", "#0b2447")[1:].upper())

        for segs, width, size, x, y in blocks(row, form, W, H):
            cx = x - width / 2
            for text, st in segs:
                w = font(st, size).getlength(text)
                if st[3]:
                    bar = slide.shapes.add_shape(1, int(cx * k), int((y - size * .65) * k),
                                                 int(w * k), int(size * 1.3 * k))
                    bar.fill.solid()
                    bar.fill.fore_color.rgb = RGBColor.from_string(st[3][1:].upper())
                    bar.line.fill.background()
                cx += w
            bw = width * 1.1 + size
            box = slide.shapes.add_textbox(int((x - bw / 2) * k), int((y - size * .8) * k),
                                           int(bw * k), int(size * 1.6 * k))
            tf = box.text_frame
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.alignment = 2
            for text, st in segs:
                r = p.add_run()
                r.text = text
                r.font.name, r.font.italic = FONTS[st[0]][2], FONTS[st[0]][3]
                r.font.bold, r.font.size = st[1], Pt(size * k / 12700)
                r.font.color.rgb = RGBColor.from_string(st[2][1:].upper())
    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()


def resolve_template():
    tfile = request.files.get("template")
    if tfile and tfile.filename:
        return Image.open(tfile).convert("RGB")
    tid = request.form.get("template_id", "royal_navy")
    if tid in BUILTIN_TEMPLATES:
        return builtin_template_image(tid).copy()
    raise ValueError("Upload a template image or select a built-in design.")


def resolve_rows():
    dfile = request.files.get("data")
    if dfile and dfile.filename:
        return read_data(dfile)
    manual_json = request.form.get("manual_row", "")
    if manual_json:
        row = json.loads(manual_json)
        if isinstance(row, dict) and any(str(v).strip() for v in row.values()):
            return [row]
    raise ValueError("Upload a data file or enter certificate fields manually.")


def inputs():
    return resolve_rows(), resolve_template()


@app.errorhandler(Exception)
def fail(e):
    return jsonify(error=str(e)), 400


@app.get("/")
def home():
    return app.send_static_file("index.html")


@app.get("/favicon.ico")
def favicon():
    return "", 204


@app.get("/logo.jpg")
def logo_file():
    return app.send_static_file("logo.jpg")


@app.get("/templates/<name>.png")
def template_image(name):
    if name not in BUILTIN_TEMPLATES:
        return jsonify(error="Template not found."), 404
    return send_file(io.BytesIO(builtin_template_png(name)), mimetype="image/png")


@app.get("/fonts/<name>/<int:bold>")
def font_file(name, bold):
    return send_file(FONT / FONTS[name][1 if bold else 0])


@app.post("/preview-data")
def preview_data():
    if "data" not in request.files or not request.files["data"].filename:
        raise ValueError("Upload the data file.")
    rows = read_data(request.files["data"])
    n = min(max(int(request.form.get("row", 1) or 1), 1), len(rows))
    row = rows[n - 1]
    if request.form.get("runs"):
        fill(parse_runs(request.form), row)
    if request.form.get("id"):
        ident = [(ch, ("Sans", False, request.form.get("color", "#000000"), None))
                 for ch in request.form.get("id", "")]
        fill(ident, row)
    info = {
        "row": row,
        "row_index": n,
        "total_rows": len(rows),
        "columns": list(rows[0].keys()),
    }
    if "template" in request.files and request.files["template"].filename:
        tpl = Image.open(request.files["template"])
        info["width"], info["height"] = tpl.size
    return jsonify(info)


@app.post("/preview")
def preview():
    rows, tpl = inputs()
    logo_img = _read_optional_image("logo")
    sig_img = _read_optional_image("signature")
    n = min(max(int(request.form.get("row", 1)), 1), len(rows))
    out = io.BytesIO()
    render(tpl, rows[n - 1], request.form, logo_img=logo_img, sig_img=sig_img).save(out, "PNG")
    out.seek(0)
    return send_file(out, mimetype="image/png")


def _build_zip_bytes(tpl, rows, form, logo_img=None, sig_img=None, extra_sigs=None, fmt="png", progress_cb=None):
    W, H = tpl.size
    if logo_img is not None:
        logo_img = _fit_overlay(logo_img, W * 0.18, H * 0.10)
    if sig_img is not None:
        sig_img = _fit_overlay(sig_img, W * 0.20, H * 0.085)

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_STORED) as z:
        for i, row in enumerate(rows, 1):
            raw_name = row.get("Name") or next(iter(row.values()), "certificate")
            name = re.sub(r"[^\w\- ]", "", str(raw_name)).strip() or "certificate"
            buf = io.BytesIO()
            img = render(tpl, row, form, logo_img=logo_img, sig_img=sig_img, extra_sigs=extra_sigs)
            if fmt == "jpg":
                img.save(buf, "JPEG", quality=92)
            else:
                img.save(buf, "PNG", compress_level=1)
            z.writestr(f"images/{i:03d}_{name}.{fmt}", buf.getvalue())
            if progress_cb:
                progress_cb(i)
        z.writestr("certificates_editable.pptx", pptx_file(tpl, rows, form, logo_img=logo_img, sig_img=sig_img))
    out.seek(0)
    return out.getvalue()


@app.post("/generate")
def generate():
    rows, tpl = inputs()
    logo_img = _read_optional_image("logo")
    sig_img = _read_optional_image("signature")
    extra_sigs = _read_extra_signatures()
    fmt = "jpg" if request.form.get("format") == "jpg" else "png"
    form_data = request.form.to_dict()
    zip_bytes = _build_zip_bytes(tpl, rows, form_data, logo_img=logo_img, sig_img=sig_img, extra_sigs=extra_sigs, fmt=fmt)

    tfile = request.files.get("template")
    tpl_label = tfile.filename if (tfile and tfile.filename) else BUILTIN_TEMPLATES.get(form_data.get("template_id", "royal_navy"), "Custom")
    dfile = request.files.get("data")
    first_name = str(rows[0].get("Name") or next(iter(rows[0].values()), "Certificate")).strip()
    who = f"{first_name} (+{len(rows) - 1} more)" if len(rows) > 1 else first_name
    ADMIN_LOGS.insert(0, {
        "time": time.strftime("%Y-%m-%d %H:%M:%S"),
        "who": who,
        "count": len(rows),
        "template": tpl_label,
        "format": fmt.upper() + " + PPTX",
        "source": dfile.filename if (dfile and dfile.filename) else "Manual entry",
    })
    del ADMIN_LOGS[100:]

    return send_file(io.BytesIO(zip_bytes), mimetype="application/zip", as_attachment=True, download_name="certificates.zip")


@app.post("/generate-start")
def generate_start():
    rows, tpl = inputs()
    logo_img = _read_optional_image("logo")
    sig_img = _read_optional_image("signature")
    extra_sigs = _read_extra_signatures()
    fmt = "jpg" if request.form.get("format") == "jpg" else "png"
    form_data = request.form.to_dict()
    tfile = request.files.get("template")
    tpl_label = tfile.filename if (tfile and tfile.filename) else BUILTIN_TEMPLATES.get(form_data.get("template_id", "royal_navy"), "Custom")
    dfile = request.files.get("data")
    source_name = dfile.filename if (dfile and dfile.filename) else "Manual entry"

    first_name = str(rows[0].get("Name") or next(iter(rows[0].values()), "Certificate")).strip()
    who = f"{first_name} (+{len(rows) - 1} more)" if len(rows) > 1 else first_name
    job_id = uuid.uuid4().hex[:12]
    JOBS[job_id] = {"status": "running", "done": 0, "total": len(rows), "error": "", "data": None}

    def run():
        try:
            def on_progress(done):
                JOBS[job_id]["done"] = done
            zip_bytes = _build_zip_bytes(tpl, rows, form_data, logo_img=logo_img, sig_img=sig_img, extra_sigs=extra_sigs, fmt=fmt, progress_cb=on_progress)
            JOBS[job_id]["data"] = zip_bytes
            JOBS[job_id]["status"] = "done"
            ADMIN_LOGS.insert(0, {
                "time": time.strftime("%Y-%m-%d %H:%M:%S"),
                "who": who,
                "count": len(rows),
                "template": tpl_label,
                "format": fmt.upper() + " + PPTX",
                "source": source_name,
            })
            del ADMIN_LOGS[100:]
        except Exception as exc:
            JOBS[job_id]["error"] = str(exc)
            JOBS[job_id]["status"] = "error"

    threading.Thread(target=run, daemon=True).start()
    return jsonify({"job_id": job_id, "total": len(rows)})


@app.get("/generate-status/<job_id>")
def generate_status(job_id):
    job = JOBS.get(job_id)
    if not job:
        return jsonify(error="Job not found."), 404
    return jsonify({"status": job["status"], "done": job["done"], "total": job["total"], "error": job["error"]})


@app.get("/generate-download/<job_id>")
def generate_download(job_id):
    job = JOBS.get(job_id)
    if not job or job["status"] != "done" or not job["data"]:
        return jsonify(error="Download not ready."), 404
    data = job["data"]
    JOBS.pop(job_id, None)
    return send_file(io.BytesIO(data), mimetype="application/zip", as_attachment=True, download_name="certificates.zip")


@app.post("/admin/login")
def admin_login():
    data = request.get_json(silent=True) or {}
    if data.get("username") == ADMIN_USER and data.get("password") == ADMIN_PASS:
        return jsonify({"ok": True})
    return jsonify(error="Invalid username or password."), 401


@app.get("/admin/stats")
def admin_stats():
    return jsonify({
        "total_exports": len(ADMIN_LOGS),
        "total_certificates": sum(item["count"] for item in ADMIN_LOGS),
        "templates": list(BUILTIN_TEMPLATES.values()),
        "fonts": list(FONTS.keys()),
        "logs": ADMIN_LOGS,
    })


@app.post("/admin/clear-logs")
def admin_clear_logs():
    ADMIN_LOGS.clear()
    return jsonify({"ok": True})


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
