import os
import io
import gc
import json
import uuid
import copy
import shutil
import subprocess
from flask import Flask, request, jsonify, send_file, render_template
import numpy as np
import cv2
import fitz  # PyMuPDF
from PIL import Image, ImageDraw, ImageFont, ImageOps, ImageEnhance
from pptx import Presentation
from pptx.util import Emu, Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE, PP_PLACEHOLDER

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
TPL_DIR = os.path.join(BASE_DIR, "templates")
if not os.path.exists(os.path.join(TPL_DIR, "index.html")):
    alt_dir = os.path.join(BASE_DIR, "templates", "templates")
    if os.path.exists(os.path.join(alt_dir, "index.html")):
        TPL_DIR = alt_dir

app = Flask(__name__, template_folder=TPL_DIR)
app.config["MAX_CONTENT_LENGTH"] = 500 * 1024 * 1024  # 500 MB
UPLOAD_ROOT = os.path.join(BASE_DIR, "workspace")
os.makedirs(UPLOAD_ROOT, exist_ok=True)


def get_session_dir(sid):
    path = os.path.join(UPLOAD_ROOT, sid)
    os.makedirs(path, exist_ok=True)
    return path


def cleanup_old_sessions(keep_sid=None):
    for d in os.listdir(UPLOAD_ROOT):
        if keep_sid and d == keep_sid:
            continue
        shutil.rmtree(os.path.join(UPLOAD_ROOT, d), ignore_errors=True)


def get_font(size=24, bold=False):
    candidates = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "arialbd.ttf" if bold else "arial.ttf",
    ]
    for p in candidates:
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size)
            except Exception:
                pass
    return ImageFont.load_default()


# =========================
# IMAGE CROP, ROTATE, FILTER
# =========================
def order_points(pts):
    rect = np.zeros((4, 2), dtype="float32")
    s = pts.sum(axis=1)
    rect[0] = pts[np.argmin(s)]
    rect[2] = pts[np.argmax(s)]
    diff = np.diff(pts, axis=1)
    rect[1] = pts[np.argmin(diff)]
    rect[3] = pts[np.argmax(diff)]
    return rect


def valid_quad_angles(pts):
    for i in range(4):
        p0, p1, p2 = pts[i], pts[(i - 1) % 4], pts[(i + 1) % 4]
        v1, v2 = p1 - p0, p2 - p0
        n1, n2 = np.linalg.norm(v1), np.linalg.norm(v2)
        if n1 < 10 or n2 < 10:
            return False
        cos_a = float(np.dot(v1, v2) / (n1 * n2))
        if abs(cos_a) > 0.72:
            return False
    return True


def detect_tile_corners(img_bgr):
    h, w = img_bgr.shape[:2]
    scale = 600.0 / max(h, w)
    small = cv2.resize(img_bgr, (int(w * scale), int(h * scale))) if scale < 1 else img_bgr.copy()
    sh, sw = small.shape[:2]
    img_area = float(sh * sw)
    cx, cy = sw * 0.5, sh * 0.5

    gray = cv2.cvtColor(small, cv2.COLOR_BGR2GRAY)
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    filtered = cv2.bilateralFilter(clahe.apply(gray), 9, 75, 75)
    med = float(np.median(filtered))
    e1 = cv2.Canny(filtered, int(max(15, 0.5 * med)), int(min(255, 1.3 * med)))
    e2 = cv2.Canny(filtered, 30, 100)
    e3 = cv2.adaptiveThreshold(filtered, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, 21, 5)
    e3 = cv2.morphologyEx(e3, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))

    best_quad, best_score = None, -1.0
    for edge_map in (e1, e2, e3):
        closed = cv2.morphologyEx(cv2.dilate(edge_map, np.ones((3, 3), np.uint8), 1), cv2.MORPH_CLOSE, np.ones((7, 7), np.uint8))
        cnts, _ = cv2.findContours(closed, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
        for c in sorted(cnts, key=cv2.contourArea, reverse=True)[:15]:
            hull = cv2.convexHull(c)
            frac = cv2.contourArea(hull) / img_area
            if frac < 0.18 or frac > 0.88 or cv2.pointPolygonTest(hull, (cx, cy), False) < 0:
                continue
            peri = cv2.arcLength(hull, True)
            for eps in (0.02, 0.035, 0.05):
                approx = cv2.approxPolyDP(hull, eps * peri, True)
                if len(approx) == 4:
                    pts = order_points(approx.reshape(4, 2).astype("float32"))
                    if not valid_quad_angles(pts):
                        continue
                    w_top, h_left = np.linalg.norm(pts[1] - pts[0]), np.linalg.norm(pts[3] - pts[0])
                    if min(w_top, h_left) / max(1.0, max(w_top, h_left)) < 0.35:
                        continue
                    score = frac if frac <= 0.78 else (0.78 - (frac - 0.78))
                    if score > best_score:
                        best_score, best_quad = score, pts
                    break

    if best_quad is None:
        return None
    return [[round(float(p[0] / sw), 4), round(float(p[1] / sh), 4)] for p in best_quad]


def warp_from_norm_corners(img_bgr, norm_corners):
    h, w = img_bgr.shape[:2]
    pts = np.array([[c[0] * w, c[1] * h] for c in norm_corners], dtype="float32")
    rect = order_points(pts)
    (tl, tr, br, bl) = rect
    maxW = int(max(np.linalg.norm(br - bl), np.linalg.norm(tr - tl)))
    maxH = int(max(np.linalg.norm(tr - br), np.linalg.norm(tl - bl)))
    if maxW < 50 or maxH < 50:
        return img_bgr
    dst = np.array([[0, 0], [maxW - 1, 0], [maxW - 1, maxH - 1], [0, maxH - 1]], dtype="float32")
    return cv2.warpPerspective(img_bgr, cv2.getPerspectiveTransform(rect, dst), (maxW, maxH))


def apply_filter_bgr(img_bgr, filter_name):
    if not filter_name or filter_name == "original":
        return img_bgr
    if filter_name == "grayscale":
        g = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY)
        return cv2.cvtColor(g, cv2.COLOR_GRAY2BGR)
    if filter_name == "lighten":
        return cv2.convertScaleAbs(img_bgr, alpha=1.12, beta=22)
    if filter_name == "magic":
        # Magic Color: crisp contrast + subtle vibrance like CamScanner
        lab = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2LAB)
        l, a, b = cv2.split(lab)
        clahe = cv2.createCLAHE(clipLimit=2.2, tileGridSize=(8, 8))
        l = clahe.apply(l)
        out = cv2.cvtColor(cv2.merge((l, a, b)), cv2.COLOR_LAB2BGR)
        return cv2.convertScaleAbs(out, alpha=1.15, beta=10)
    return img_bgr


def rotate_bgr(img_bgr, deg):
    deg = int(deg or 0) % 360
    if deg == 90:
        return cv2.rotate(img_bgr, cv2.ROTATE_90_CLOCKWISE)
    if deg == 180:
        return cv2.rotate(img_bgr, cv2.ROTATE_180)
    if deg == 270:
        return cv2.rotate(img_bgr, cv2.ROTATE_90_COUNTERCLOCKWISE)
    return img_bgr


def process_tile_image(img_bytes, target_ratio=None, use_perspective=True, crop_mode="cover",
                       manual_corners=None, rotate_deg=0, filter_name="original", max_dim=1400):
    pil_img = Image.open(io.BytesIO(img_bytes))
    pil_img = ImageOps.exif_transpose(pil_img).convert("RGB")
    if max(pil_img.size) > max_dim:
        pil_img.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
    img_bgr = cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)

    # Apply rotation first so manual corners match rotated view
    img_bgr = rotate_bgr(img_bgr, rotate_deg)

    if manual_corners and len(manual_corners) == 4:
        img_bgr = warp_from_norm_corners(img_bgr, manual_corners)
    elif use_perspective:
        auto_c = detect_tile_corners(img_bgr)
        if auto_c is not None:
            img_bgr = warp_from_norm_corners(img_bgr, auto_c)

    img_bgr = apply_filter_bgr(img_bgr, filter_name)

    if target_ratio and crop_mode == "cover":
        h, w = img_bgr.shape[:2]
        cur_ratio = w / max(1, h)
        if cur_ratio > target_ratio:
            nw = int(h * target_ratio)
            sx = (w - nw) // 2
            img_bgr = img_bgr[:, sx:sx + nw]
        elif cur_ratio < target_ratio:
            nh = int(w / target_ratio)
            sy = (h - nh) // 2
            img_bgr = img_bgr[sy:sy + nh, :]

    rgb = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2RGB)
    return Image.fromarray(rgb)


def pil_to_jpeg_bytes(pil_img, quality=88):
    buf = io.BytesIO()
    pil_img.save(buf, format="JPEG", quality=quality, optimize=True)
    return buf.getvalue()


# =========================
# AUTO CATALOG PAGE RENDERER (PDF via PyMuPDF)
# =========================
def paste_fit(canvas, img, box, crop_mode="cover"):
    x1, y1, x2, y2 = box
    bw, bh = x2 - x1, y2 - y1
    iw, ih = img.size
    if crop_mode == "cover":
        r_box = bw / max(1, bh)
        r_img = iw / max(1, ih)
        if r_img > r_box:
            nw = int(ih * r_box)
            sx = (iw - nw) // 2
            img = img.crop((sx, 0, sx + nw, ih))
        else:
            nh = int(iw / r_box)
            sy = (ih - nh) // 2
            img = img.crop((0, sy, iw, sy + nh))
        resized = img.resize((bw, bh), Image.Resampling.LANCZOS)
        canvas.paste(resized, (x1, y1))
    else:
        copy_im = img.copy()
        copy_im.thumbnail((bw, bh), Image.Resampling.LANCZOS)
        px = x1 + (bw - copy_im.width) // 2
        py = y1 + (bh - copy_im.height) // 2
        canvas.paste(copy_im, (px, py))


def render_auto_page(items, page_num, total_pages, cfg):
    # A4 portrait at ~150 DPI (1240 x 1754) -> crisp & fast for 500 pages
    W, H = 1240, 1754
    canvas = Image.new("RGB", (W, H), (255, 255, 255))
    draw = ImageDraw.Draw(canvas)

    style = cfg["style_preset"]
    layout = int(cfg["layout_mode"])
    company = cfg.get("company_name", "TILES COLLECTION") or "TILES COLLECTION"
    subtitle = cfg.get("subtitle", "") or f"{cfg.get('tile_size', '12 × 18')} TILES"
    contact = cfg.get("contact_info", "")
    phone = cfg.get("phone_info", "")
    crop_mode = cfg.get("crop_mode", "cover")

    f_title = get_font(44, True)
    f_sub = get_font(26, True)
    f_label = get_font(24, True)
    f_val = get_font(26, False)
    f_small = get_font(20, False)
    f_badge = get_font(24, True)

    navy = (20, 38, 86)
    gold = (194, 150, 72)
    border = (210, 214, 220)
    dark = (30, 41, 59)
    muted = (100, 116, 139)

    if style == "navy":
        # Dark Navy Header style (like KK ENTERPRISE screenshot)
        draw.rectangle([0, 0, W, 210], fill=navy)
        draw.text((W // 2, 82), company.upper(), fill=(255, 255, 255), font=f_title, anchor="mm")
        draw.text((W // 2, 145), subtitle.upper(), fill=(226, 232, 240), font=f_sub, anchor="mm")
        content_top, content_bottom = 245, H - 90
    elif style == "list5":
        # Header with gold accent bar (like 300x600 MM 5-design screenshot)
        draw.rectangle([0, 0, W, 18], fill=gold)
        draw.text((55, 52), company.upper(), fill=dark, font=get_font(40, True))
        draw.text((W - 55, 62), subtitle.upper(), fill=gold, font=get_font(28, True), anchor="ra")
        draw.text((55, 108), f"PRODUCT CATALOGUE  |  PAGE {page_num}/{total_pages}", fill=muted, font=f_small)
        draw.line([55, 145, W - 55, 145], fill=gold, width=3)
        content_top, content_bottom = 170, H - 120
    else:
        # Classic Card style (like TILES COLLECTION + Slide X of Y)
        draw.rectangle([0, 0, W, H], outline=(180, 76, 40), width=10)
        draw.text((W // 2, 72), company.upper(), fill=dark, font=get_font(40, True), anchor="mm")
        badge_txt = f"Page {page_num} of {total_pages}"
        draw.rounded_rectangle([W - 265, 44, W - 45, 98], radius=10, fill=(30, 30, 30))
        draw.text((W - 155, 71), badge_txt, fill=(255, 255, 255), font=f_small, anchor="mm")
        content_top, content_bottom = 128, H - 95

    # Footer
    if style == "list5":
        draw.rectangle([55, H - 95, W - 55, H - 30], fill=navy)
        ftxt = f"CONTACT: {contact or '—'}      PHONE: {phone or '—'}"
        draw.text((85, H - 62), ftxt, fill=(255, 255, 255), font=f_small, anchor="lm")
    else:
        draw.text((W - 60, H - 52), f"{page_num:02d} / {total_pages:02d}", fill=muted, font=f_small, anchor="rm")
        if contact or phone:
            draw.text((60, H - 52), f"{contact}  {phone}".strip(), fill=muted, font=f_small, anchor="lm")

    # Body Layout
    if layout == 1:
        item = items[0]
        img_box = (95, content_top + 20, W - 95, content_top + 960)
        draw.rectangle([img_box[0] - 8, img_box[1] - 8, img_box[2] + 8, img_box[3] + 8], outline=border, width=3)
        paste_fit(canvas, item["img"], img_box, crop_mode)

        y = img_box[3] + 45
        meta = item["meta"]
        name_val = meta.get("name", "")
        size_val = meta.get("size") or cfg.get("tile_size", "")
        box_val = meta.get("box", "")
        loc_val = meta.get("location", "")
        grade_val = meta.get("grade", "")

        draw.text((100, y), name_val, fill=dark, font=get_font(42, True))
        y += 66
        draw.rectangle([95, y, W - 95, y + 66], outline=border, width=2)
        draw.text((115, y + 33), f"TILE NAME:   {name_val}", fill=dark, font=f_sub, anchor="lm")
        y += 88
        draw.text((100, y), f"TILES SIZE:   {size_val}", fill=dark, font=f_sub)
        y += 52
        line_parts = []
        if box_val:
            line_parts.append(f"BOX:  {box_val}")
        if loc_val:
            line_parts.append(f"L:-  {loc_val}")
        if grade_val:
            line_parts.append(f"GRADE:  {grade_val}")
        draw.text((100, y), "        |        ".join(line_parts) if line_parts else "BOX:  —", fill=dark, font=f_sub)

    elif style == "list5" or layout == 5:
        rows = max(1, len(items))
        slot_count = 5 if layout == 5 else rows
        avail_h = content_bottom - content_top
        gap = 18
        row_h = (avail_h - gap * (slot_count - 1)) // slot_count

        for i, item in enumerate(items):
            ry = content_top + i * (row_h + gap)
            draw.rectangle([55, ry, W - 55, ry + row_h], outline=gold, width=2, fill=(255, 255, 255))
            # Index badge
            idx_num = (page_num - 1) * layout + i + 1
            draw.rectangle([75, ry + (row_h // 2) - 34, 143, ry + (row_h // 2) + 34], fill=navy)
            draw.text((109, ry + row_h // 2), str(idx_num), fill=(255, 255, 255), font=f_badge, anchor="mm")

            # Photo box
            px1, py1, px2, py2 = 175, ry + 18, 520, ry + row_h - 18
            draw.rectangle([px1 - 2, py1 - 2, px2 + 2, py2 + 2], outline=border, width=2)
            paste_fit(canvas, item["img"], (px1, py1, px2, py2), crop_mode)

            # Info column
            tx = 560
            meta = item["meta"]
            draw.text((tx, ry + 26), f"DESIGN {idx_num:02d}", fill=gold, font=get_font(26, True))
            draw.text((tx, ry + 66), f"Design No / Name:  {meta.get('name', '—')}", fill=dark, font=f_small)
            draw.text((tx, ry + 102), f"Size:  {meta.get('size') or cfg.get('tile_size', '—')}", fill=dark, font=f_small)
            draw.text((tx, ry + 138), f"Grade:  {meta.get('grade', 'PRE / COM')}", fill=dark, font=f_small)
            draw.text((tx, ry + 174), f"Location:  {meta.get('location', '—')}     Stock:  {meta.get('box', '—')}", fill=dark, font=f_small)

    else:
        # Generic grid for 2, 3, 4, 6 items per page
        cols = 1 if layout in (2, 3) else 2
        rows = (layout + cols - 1) // cols
        pad = 24
        cw = (W - 110 - pad * (cols - 1)) // cols
        ch = (content_bottom - content_top - pad * (rows - 1)) // rows

        for i, item in enumerate(items):
            r, c = i // cols, i % cols
            x1 = 55 + c * (cw + pad)
            y1 = content_top + r * (ch + pad)
            x2, y2 = x1 + cw, y1 + ch
            draw.rectangle([x1, y1, x2, y2], outline=border, width=2, fill=(252, 252, 253))
            img_h = int((y2 - y1) * 0.72)
            paste_fit(canvas, item["img"], (x1 + 12, y1 + 12, x2 - 12, y1 + img_h), crop_mode)
            meta = item["meta"]
            ty = y1 + img_h + 22
            draw.text((x1 + 18, ty), meta.get("name", ""), fill=dark, font=f_label)
            draw.text((x1 + 18, ty + 34), f"Size: {meta.get('size') or cfg.get('tile_size', '')}   Box: {meta.get('box', '—')}", fill=muted, font=f_small)
            if meta.get("location"):
                draw.text((x1 + 18, ty + 62), f"Loc: {meta.get('location')}", fill=muted, font=f_small)

    return canvas


def build_auto_pptx(all_items, cfg, out_path):
    prs = Presentation()
    prs.slide_width = Inches(8.27)   # A4 width
    prs.slide_height = Inches(11.69) # A4 height
    blank = min(prs.slide_layouts, key=lambda l: len(l.placeholders))

    layout = int(cfg["layout_mode"])
    total_pages = (len(all_items) + layout - 1) // layout
    for p in range(total_pages):
        chunk = all_items[p * layout:(p + 1) * layout]
        page_img = render_auto_page(chunk, p + 1, total_pages, cfg)
        slide = prs.slides.add_slide(blank)
        slide.shapes.add_picture(
            io.BytesIO(pil_to_jpeg_bytes(page_img, quality=88)),
            0, 0, prs.slide_width, prs.slide_height
        )
        del page_img
        if p % 10 == 0:
            gc.collect()

    prs.save(out_path)


def build_auto_pdf(all_items, cfg, out_path):
    doc = fitz.open()
    layout = int(cfg["layout_mode"])
    total_pages = (len(all_items) + layout - 1) // layout
    for p in range(total_pages):
        chunk = all_items[p * layout:(p + 1) * layout]
        page_img = render_auto_page(chunk, p + 1, total_pages, cfg)
        jpg_bytes = pil_to_jpeg_bytes(page_img, quality=85)
        page = doc.new_page(width=595, height=842)  # A4 points
        page.insert_image(fitz.Rect(0, 0, 595, 842), stream=jpg_bytes)
        del page_img, jpg_bytes
        if p % 10 == 0:
            gc.collect()
    doc.save(out_path, deflate=True)
    doc.close()


# =========================
# TEMPLATE MODE HELPERS (Original PPTX/PDF upload)
# =========================
def pdf_to_pptx(pdf_path, pptx_out_path):
    doc = fitz.open(pdf_path)
    prs = Presentation()
    blank_layout = min(prs.slide_layouts, key=lambda l: len(l.placeholders))
    first_rect = doc[0].rect
    prs.slide_width = Emu(int(first_rect.width * 12700))
    prs.slide_height = Emu(int(first_rect.height * 12700))
    for page in doc:
        pix = page.get_pixmap(dpi=150)
        slide = prs.slides.add_slide(blank_layout)
        slide.shapes.add_picture(io.BytesIO(pix.tobytes("png")), 0, 0, prs.slide_width, prs.slide_height)
    prs.save(pptx_out_path)


def render_pptx_previews(pptx_path, out_dir):
    prs = Presentation(pptx_path)
    sw, sh = prs.slide_width, prs.slide_height
    pw = 800
    ph = max(200, int(pw * (sh / sw)))
    paths = []
    for idx, slide in enumerate(prs.slides):
        canvas = Image.new("RGB", (pw, ph), (255, 255, 255))
        draw = ImageDraw.Draw(canvas)
        for shape in slide.shapes:
            x = int((shape.left / sw) * pw)
            y = int((shape.top / sh) * ph)
            w = max(1, int((shape.width / sw) * pw))
            h = max(1, int((shape.height / sh) * ph))
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    pic = Image.open(io.BytesIO(shape.image.blob)).convert("RGB").resize((w, h))
                    canvas.paste(pic, (x, y))
                except Exception:
                    draw.rectangle([x, y, x + w, y + h], outline=(0, 120, 255), width=2)
            else:
                draw.rectangle([x, y, x + w, y + h], outline=(200, 200, 200), width=1)
        p = os.path.join(out_dir, f"slide_{idx}.png")
        canvas.save(p)
        paths.append(p)
    return paths


# =========================
# ROUTES
# =========================
@app.route("/")
def index():
    return render_template("index.html")


@app.route("/detect_corners", methods=["POST"])
def api_detect_corners():
    f = request.files.get("photo")
    if not f:
        return jsonify({"corners": None})
    try:
        pil_img = ImageOps.exif_transpose(Image.open(io.BytesIO(f.read()))).convert("RGB")
        rot = int(request.form.get("rotate", 0))
        img_bgr = rotate_bgr(cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR), rot)
        return jsonify({"corners": detect_tile_corners(img_bgr)})
    except Exception:
        return jsonify({"corners": None})


@app.route("/generate_auto", methods=["POST"])
def generate_auto():
    photos = request.files.getlist("photos")
    if not photos:
        return jsonify({"error": "Kam se kam 1 tile photo upload karein"}), 400

    cleanup_old_sessions()
    sid = str(uuid.uuid4())[:8]
    sdir = get_session_dir(sid)

    cfg = {
        "export_format": request.form.get("export_format", "pdf"),
        "layout_mode": int(request.form.get("layout_mode", 1)),
        "style_preset": request.form.get("style_preset", "classic"),
        "company_name": request.form.get("company_name", "TILES COLLECTION"),
        "subtitle": request.form.get("subtitle", ""),
        "tile_size": request.form.get("tile_size", "12 × 18"),
        "contact_info": request.form.get("contact_info", ""),
        "phone_info": request.form.get("phone_info", ""),
        "crop_mode": request.form.get("crop_mode", "cover"),
    }
    use_perspective = request.form.get("use_perspective", "true") == "true"
    manual_corners = json.loads(request.form.get("manual_corners_json", "{}"))
    tile_meta_list = json.loads(request.form.get("tile_meta_json", "[]"))

    all_items = []
    for i, f in enumerate(photos):
        meta = tile_meta_list[i] if i < len(tile_meta_list) else {}
        if not meta.get("name"):
            meta["name"] = os.path.splitext(f.filename)[0]
        raw = f.read()
        img = process_tile_image(
            raw,
            target_ratio=None,
            use_perspective=use_perspective,
            crop_mode=cfg["crop_mode"],
            manual_corners=manual_corners.get(str(i)),
            rotate_deg=meta.get("rotate", 0),
            filter_name=meta.get("filter", "original"),
            max_dim=1200,
        )
        del raw
        all_items.append({"img": img, "meta": meta})
        if (i + 1) % 20 == 0:
            gc.collect()

    if cfg["export_format"] == "pptx":
        out_path = os.path.join(sdir, "Tiles_Catalog_Final.pptx")
        build_auto_pptx(all_items, cfg, out_path)
        return send_file(out_path, as_attachment=True, download_name="Tiles_Catalog_Final.pptx")
    else:
        out_path = os.path.join(sdir, "Tiles_Catalog_Final.pdf")
        build_auto_pdf(all_items, cfg, out_path)
        return send_file(out_path, as_attachment=True, download_name="Tiles_Catalog_Final.pdf")


@app.route("/upload_template", methods=["POST"])
def upload_template():
    file = request.files.get("template")
    if not file:
        return jsonify({"error": "File missing"}), 400
    cleanup_old_sessions()
    sid = str(uuid.uuid4())[:8]
    sdir = get_session_dir(sid)
    ext = os.path.splitext(file.filename)[1].lower()
    pptx_path = os.path.join(sdir, "template.pptx")
    if ext == ".pdf":
        pdf_path = os.path.join(sdir, "input.pdf")
        file.save(pdf_path)
        pdf_to_pptx(pdf_path, pptx_path)
    elif ext == ".pptx":
        file.save(pptx_path)
    else:
        return jsonify({"error": "Sirf .pptx ya .pdf upload karein"}), 400
    render_pptx_previews(pptx_path, sdir)
    prs = Presentation(pptx_path)
    return jsonify({
        "session_id": sid,
        "slide_count": len(prs.slides),
        "slides": [{"index": i, "preview_url": f"/preview/{sid}/{i}"} for i in range(len(prs.slides))]
    })


@app.route("/preview/<sid>/<int:idx>")
def get_preview(sid, idx):
    return send_file(os.path.join(UPLOAD_ROOT, sid, f"slide_{idx}.png"), mimetype="image/png")


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
