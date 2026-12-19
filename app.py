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
from PIL import Image, ImageDraw, ImageFont, ImageOps
from pptx import Presentation
from pptx.util import Emu, Inches
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
TPL_DIR = os.path.join(BASE_DIR, "templates", "templates")
if not os.path.exists(os.path.join(TPL_DIR, "index.html")):
    TPL_DIR = os.path.join(BASE_DIR, "templates")

app = Flask(__name__, template_folder=TPL_DIR)
app.config["MAX_CONTENT_LENGTH"] = 500 * 1024 * 1024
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


def pdf_to_pptx(pdf_path, pptx_out_path):
    doc = fitz.open(pdf_path)
    prs = Presentation()
    blank_layout = min(prs.slide_layouts, key=lambda l: len(l.placeholders))
    first_rect = doc[0].rect
    prs.slide_width = Emu(int(first_rect.width * 12700))
    prs.slide_height = Emu(int(first_rect.height * 12700))

    for page in doc:
        pix = page.get_pixmap(dpi=180)
        img_bytes = pix.tobytes("png")
        slide = prs.slides.add_slide(blank_layout)
        slide.shapes.add_picture(
            io.BytesIO(img_bytes), 0, 0, prs.slide_width, prs.slide_height
        )
    prs.save(pptx_out_path)


def walk_shapes_with_bounds(shapes, off_x=0.0, off_y=0.0, scale_x=1.0, scale_y=1.0, is_top=True):
    results = []
    for shape in shapes:
        ax = off_x + shape.left * scale_x
        ay = off_y + shape.top * scale_y
        aw = shape.width * scale_x
        ah = shape.height * scale_y

        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                xfrm = shape._element.grpSpPr.xfrm
                ch_ox = float(xfrm.chOff.x) if xfrm.chOff is not None else 0.0
                ch_oy = float(xfrm.chOff.y) if xfrm.chOff is not None else 0.0
                ch_cx = float(xfrm.chExt.cx) if xfrm.chExt is not None and xfrm.chExt.cx else 1.0
                ch_cy = float(xfrm.chExt.cy) if xfrm.chExt is not None and xfrm.chExt.cy else 1.0
                sx = aw / ch_cx
                sy = ah / ch_cy
                results.extend(
                    walk_shapes_with_bounds(
                        shape.shapes,
                        off_x=ax - ch_ox * sx,
                        off_y=ay - ch_oy * sy,
                        scale_x=sx,
                        scale_y=sy,
                        is_top=False,
                    )
                )
            except Exception:
                pass
        else:
            results.append((shape, ax, ay, aw, ah, is_top))
    return results


def render_pptx_previews(pptx_path, out_dir):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        try:
            subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf", "--outdir", out_dir, pptx_path],
                check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60
            )
            pdf_name = os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf"
            pdf_path = os.path.join(out_dir, pdf_name)
            if os.path.exists(pdf_path):
                doc = fitz.open(pdf_path)
                paths = []
                for idx, page in enumerate(doc):
                    pix = page.get_pixmap(dpi=130)
                    p = os.path.join(out_dir, f"slide_{idx}.png")
                    pix.save(p)
                    paths.append(p)
                return paths
        except Exception:
            pass

    prs = Presentation(pptx_path)
    sw, sh = prs.slide_width, prs.slide_height
    pw = 900
    ph = max(200, int(pw * (sh / sw)))
    paths = []

    for idx, slide in enumerate(prs.slides):
        canvas = Image.new("RGB", (pw, ph), (255, 255, 255))
        draw = ImageDraw.Draw(canvas)

        for shape, ax, ay, aw, ah, _ in walk_shapes_with_bounds(slide.shapes):
            x = int((ax / sw) * pw)
            y = int((ay / sh) * ph)
            w = max(1, int((aw / sw) * pw))
            h = max(1, int((ah / sh) * ph))

            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    pic = Image.open(io.BytesIO(shape.image.blob)).convert("RGB")
                    pic = pic.resize((w, h), Image.Resampling.LANCZOS)
                    canvas.paste(pic, (x, y))
                except Exception:
                    draw.rectangle([x, y, x + w, y + h], outline=(0, 120, 255), width=2)
            else:
                draw.rectangle([x, y, x + w, y + h], outline=(190, 190, 190), width=1)
                if shape.has_text_frame and shape.text_frame.text.strip():
                    txt = shape.text_frame.text.strip()[:35]
                    draw.text((x + 4, y + 4), txt, fill=(40, 40, 40))

        p = os.path.join(out_dir, f"slide_{idx}.png")
        canvas.save(p)
        paths.append(p)
    return paths


def is_photo_placeholder_text(txt):
    t = txt.lower().strip()
    return ("add" in t and ("photo" in t or "tile" in t or "image" in t)) or t in ("photo", "tile photo", "image")


def detect_photo_frames(slide, sw, sh):
    frames = []
    for shape, ax, ay, aw, ah, _ in walk_shapes_with_bounds(slide.shapes):
        wn, hn = aw / sw, ah / sh
        if wn > 0.90 and hn > 0.90:
            continue
        if wn < 0.08 or hn < 0.04:
            continue

        is_pic = shape.shape_type == MSO_SHAPE_TYPE.PICTURE
        is_pic_ph = (
            shape.is_placeholder
            and shape.placeholder_format.type == PP_PLACEHOLDER.PICTURE
        )
        is_txt_frame = shape.has_text_frame and is_photo_placeholder_text(shape.text_frame.text)

        if is_pic or is_pic_ph or is_txt_frame:
            frames.append({
                "x": round(ax / sw, 5),
                "y": round(ay / sh, 5),
                "w": round(wn, 5),
                "h": round(hn, 5),
            })

    frames.sort(key=lambda f: (round(f["y"], 2), f["x"]))
    return frames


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
        p0 = pts[i]
        p1 = pts[(i - 1) % 4]
        p2 = pts[(i + 1) % 4]
        v1 = p1 - p0
        v2 = p2 - p0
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
    enhanced = clahe.apply(gray)
    filtered = cv2.bilateralFilter(enhanced, 9, 75, 75)

    med = float(np.median(filtered))
    e1 = cv2.Canny(filtered, int(max(15, 0.5 * med)), int(min(255, 1.3 * med)))
    e2 = cv2.Canny(filtered, 30, 100)
    e3 = cv2.adaptiveThreshold(filtered, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, 21, 5)
    e3 = cv2.morphologyEx(e3, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))

    best_quad = None
    best_score = -1.0

    for edge_map in (e1, e2, e3):
        closed = cv2.dilate(edge_map, np.ones((3, 3), np.uint8), iterations=1)
        closed = cv2.morphologyEx(closed, cv2.MORPH_CLOSE, np.ones((7, 7), np.uint8))
        cnts, _ = cv2.findContours(closed, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
        cnts = sorted(cnts, key=cv2.contourArea, reverse=True)[:15]

        for c in cnts:
            hull = cv2.convexHull(c)
            area = cv2.contourArea(hull)
            frac = area / img_area
            if frac < 0.18 or frac > 0.88:
                continue
            if cv2.pointPolygonTest(hull, (cx, cy), False) < 0:
                continue

            peri = cv2.arcLength(hull, True)
            for eps in (0.02, 0.035, 0.05):
                approx = cv2.approxPolyDP(hull, eps * peri, True)
                if len(approx) == 4:
                    pts = order_points(approx.reshape(4, 2).astype("float32"))
                    if not valid_quad_angles(pts):
                        continue
                    w_top = np.linalg.norm(pts[1] - pts[0])
                    h_left = np.linalg.norm(pts[3] - pts[0])
                    ratio = min(w_top, h_left) / max(1.0, max(w_top, h_left))
                    if ratio < 0.35:
                        continue
                    score = frac if frac <= 0.78 else (0.78 - (frac - 0.78))
                    if score > best_score:
                        best_score = score
                        best_quad = pts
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
    M = cv2.getPerspectiveTransform(rect, dst)
    return cv2.warpPerspective(img_bgr, M, (maxW, maxH))


def apply_filter_bgr(img_bgr, filter_name="original"):
    if not filter_name or filter_name == "original":
        return img_bgr
    if filter_name == "grayscale":
        g = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY)
        return cv2.cvtColor(g, cv2.COLOR_GRAY2BGR)
    if filter_name == "lighten":
        return cv2.convertScaleAbs(img_bgr, alpha=1.12, beta=22)
    if filter_name == "magic":
        lab = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2LAB)
        l, a, b = cv2.split(lab)
        clahe = cv2.createCLAHE(clipLimit=2.2, tileGridSize=(8, 8))
        l = clahe.apply(l)
        out = cv2.cvtColor(cv2.merge((l, a, b)), cv2.COLOR_LAB2BGR)
        return cv2.convertScaleAbs(out, alpha=1.15, beta=10)
    return img_bgr


def rotate_bgr(img_bgr, deg=0):
    deg = int(deg or 0) % 360
    if deg == 90:
        return cv2.rotate(img_bgr, cv2.ROTATE_90_CLOCKWISE)
    if deg == 180:
        return cv2.rotate(img_bgr, cv2.ROTATE_180)
    if deg == 270:
        return cv2.rotate(img_bgr, cv2.ROTATE_90_COUNTERCLOCKWISE)
    return img_bgr


def process_tile_photo(
    img_bytes,
    target_ratio,
    use_perspective=True,
    crop_mode="cover",
    manual_corners=None,
    rotate_deg=0,
    filter_name="original",
    max_dim=1500,
):
    pil_img = Image.open(io.BytesIO(img_bytes))
    pil_img = ImageOps.exif_transpose(pil_img).convert("RGB")
    if max(pil_img.size) > max_dim:
        pil_img.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
    img_bgr = cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR)
    img_bgr = rotate_bgr(img_bgr, rotate_deg)

    if manual_corners and len(manual_corners) == 4:
        img_bgr = warp_from_norm_corners(img_bgr, manual_corners)
    elif use_perspective:
        auto_c = detect_tile_corners(img_bgr)
        if auto_c is not None:
            img_bgr = warp_from_norm_corners(img_bgr, auto_c)

    img_bgr = apply_filter_bgr(img_bgr, filter_name)

    h, w = img_bgr.shape[:2]
    current_ratio = w / max(1, h)

    if target_ratio and crop_mode == "cover":
        if current_ratio > target_ratio:
            new_w = int(h * target_ratio)
            start_x = (w - new_w) // 2
            img_bgr = img_bgr[:, start_x:start_x + new_w]
        elif current_ratio < target_ratio:
            new_h = int(w / target_ratio)
            start_y = (h - new_h) // 2
            img_bgr = img_bgr[start_y:start_y + new_h, :]

    ok, buf = cv2.imencode(".jpg", img_bgr, [int(cv2.IMWRITE_JPEG_QUALITY), 90])
    return io.BytesIO(buf.tobytes())


def duplicate_slide(prs, template_slide):
    new_slide = prs.slides.add_slide(template_slide.slide_layout)
    for shape in list(new_slide.shapes):
        sp = shape._element
        sp.getparent().remove(sp)

    rId_map = {}
    for rId, rel in template_slide.part.rels.items():
        if "notesSlide" in rel.reltype or "slideLayout" in rel.reltype:
            continue
        if rel.is_external:
            rId_map[rId] = new_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else:
            rId_map[rId] = new_slide.part.relate_to(rel.target_part, rel.reltype)

    src_spTree = template_slide.shapes._spTree
    dst_spTree = new_slide.shapes._spTree
    for child in src_spTree:
        if child.tag.endswith("nvGrpSpPr") or child.tag.endswith("grpSpPr"):
            continue
        new_child = copy.deepcopy(child)
        for elem in new_child.iter():
            for k, v in list(elem.attrib.items()):
                if v in rId_map:
                    elem.attrib[k] = rId_map[v]
        dst_spTree.append(new_child)

    ns = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    src_cSld = template_slide._element.cSld
    dst_cSld = new_slide._element.cSld
    src_bg = src_cSld.find(f"{ns}bg")
    if src_bg is not None:
        dst_bg = dst_cSld.find(f"{ns}bg")
        if dst_bg is not None:
            dst_cSld.remove(dst_bg)
        new_bg = copy.deepcopy(src_bg)
        for elem in new_bg.iter():
            for k, v in list(elem.attrib.items()):
                if v in rId_map:
                    elem.attrib[k] = rId_map[v]
        dst_cSld.insert(0, new_bg)

    return new_slide


def overlap_fraction(ax, ay, aw, ah, bx, by, bw, bh):
    ix1, iy1 = max(ax, bx), max(ay, by)
    ix2, iy2 = min(ax + aw, bx + bw), min(ay + ah, by + bh)
    if ix2 <= ix1 or iy2 <= iy1:
        return 0.0
    inter = (ix2 - ix1) * (iy2 - iy1)
    min_area = max(1e-9, min(aw * ah, bw * bh))
    return inter / min_area


def place_photo_in_box(slide, sw, sh, box, img_stream):
    fx, fy, fw, fh = box["x"], box["y"], box["w"], box["h"]
    spTree = slide.shapes._spTree
    insert_pos = None

    for shape, ax, ay, aw, ah, is_top in walk_shapes_with_bounds(slide.shapes):
        nx, ny, nw, nh = ax / sw, ay / sh, aw / sw, ah / sh
        if nw > 0.90 and nh > 0.90:
            continue
        if overlap_fraction(nx, ny, nw, nh, fx, fy, fw, fh) > 0.55:
            is_pic = shape.shape_type == MSO_SHAPE_TYPE.PICTURE
            is_pic_ph = shape.is_placeholder and shape.placeholder_format.type == PP_PLACEHOLDER.PICTURE
            if (is_pic or is_pic_ph) and is_top:
                el = shape._element
                if el.getparent() == spTree:
                    insert_pos = list(spTree).index(el)
                    spTree.remove(el)
            elif shape.has_text_frame and is_photo_placeholder_text(shape.text_frame.text):
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        run.text = ""

    left = Emu(int(fx * sw))
    top = Emu(int(fy * sh))
    width = Emu(int(fw * sw))
    height = Emu(int(fh * sh))
    pic_shape = slide.shapes.add_picture(img_stream, left, top, width, height)
    if insert_pos is not None:
        pic_el = pic_shape._element
        spTree.remove(pic_el)
        spTree.insert(insert_pos, pic_el)


def resolve_slide_boxes(slide, sw, sh, fallback_boxes, deltas, auto_frame_fit):
    if not auto_frame_fit:
        return fallback_boxes
    detected = detect_photo_frames(slide, sw, sh)
    if len(detected) == len(fallback_boxes) and len(detected) > 0:
        out = []
        for i, d in enumerate(detected):
            dl = deltas[i] if i < len(deltas) else {"dx": 0, "dy": 0, "dw": 0, "dh": 0}
            out.append({
                "x": max(0.0, min(0.95, d["x"] + dl.get("dx", 0))),
                "y": max(0.0, min(0.95, d["y"] + dl.get("dy", 0))),
                "w": max(0.03, min(1.0, d["w"] + dl.get("dw", 0))),
                "h": max(0.03, min(1.0, d["h"] + dl.get("dh", 0))),
            })
        return out
    return fallback_boxes


# =========================
# AUTO CATALOG BUILDERS (1-up, 5-up, Grid -> PDF & PPTX)
# =========================
def paste_fit_pil(canvas, pil_img, box, crop_mode="cover"):
    x1, y1, x2, y2 = box
    bw, bh = max(1, x2 - x1), max(1, y2 - y1)
    iw, ih = pil_img.size
    if crop_mode == "cover":
        r_box = bw / bh
        r_img = iw / max(1, ih)
        if r_img > r_box:
            nw = int(ih * r_box)
            sx = (iw - nw) // 2
            im = pil_img.crop((sx, 0, sx + nw, ih))
        else:
            nh = int(iw / r_box)
            sy = (ih - nh) // 2
            im = pil_img.crop((0, sy, iw, sy + nh))
        canvas.paste(im.resize((bw, bh), Image.Resampling.LANCZOS), (x1, y1))
    else:
        im = pil_img.copy()
        im.thumbnail((bw, bh), Image.Resampling.LANCZOS)
        canvas.paste(im, (x1 + (bw - im.width) // 2, y1 + (bh - im.height) // 2))


def render_auto_page(items, page_num, total_pages, cfg):
    W, H = 1240, 1754
    canvas = Image.new("RGB", (W, H), (255, 255, 255))
    draw = ImageDraw.Draw(canvas)

    style = cfg.get("style_preset", "classic")
    layout = int(cfg.get("layout_mode", 1))
    company = cfg.get("company_name", "TILES COLLECTION") or "TILES COLLECTION"
    subtitle = cfg.get("subtitle", "") or f"{cfg.get('tile_size', '12 × 18')} TILES"
    contact = cfg.get("contact_info", "")
    phone = cfg.get("phone_info", "")
    crop_mode = cfg.get("crop_mode", "cover")

    f_title = get_font(42, True)
    f_sub = get_font(26, True)
    f_label = get_font(24, True)
    f_small = get_font(20, False)
    f_badge = get_font(24, True)

    navy = (20, 38, 86)
    gold = (194, 150, 72)
    border = (210, 214, 220)
    dark = (30, 41, 59)
    muted = (100, 116, 139)

    if style == "navy":
        draw.rectangle([0, 0, W, 205], fill=navy)
        draw.text((W // 2, 82), company.upper(), fill=(255, 255, 255), font=f_title, anchor="mm")
        draw.text((W // 2, 145), subtitle.upper(), fill=(226, 232, 240), font=f_sub, anchor="mm")
        top_y, bot_y = 240, H - 90
    elif style == "list5" or layout == 5:
        draw.rectangle([0, 0, W, 18], fill=gold)
        draw.text((55, 52), company.upper(), fill=dark, font=get_font(38, True))
        draw.text((W - 55, 62), subtitle.upper(), fill=gold, font=get_font(28, True), anchor="ra")
        draw.text((55, 108), f"PRODUCT CATALOGUE  |  PAGE {page_num}/{total_pages}", fill=muted, font=f_small)
        draw.line([55, 145, W - 55, 145], fill=gold, width=3)
        top_y, bot_y = 170, H - 120
        draw.rectangle([55, H - 95, W - 55, H - 30], fill=navy)
        draw.text((85, H - 62), f"CONTACT: {contact or '—'}      PHONE: {phone or '—'}", fill=(255, 255, 255), font=f_small, anchor="lm")
    else:
        draw.rectangle([0, 0, W, H], outline=(180, 76, 40), width=10)
        draw.text((W // 2, 72), company.upper(), fill=dark, font=get_font(38, True), anchor="mm")
        draw.rounded_rectangle([W - 265, 44, W - 45, 98], radius=10, fill=(30, 30, 30))
        draw.text((W - 155, 71), f"Page {page_num} of {total_pages}", fill=(255, 255, 255), font=f_small, anchor="mm")
        top_y, bot_y = 128, H - 95
        draw.text((W - 60, H - 52), f"{page_num:02d} / {total_pages:02d}", fill=muted, font=f_small, anchor="rm")
        if contact or phone:
            draw.text((60, H - 52), f"{contact}  {phone}".strip(), fill=muted, font=f_small, anchor="lm")

    if layout == 1:
        item = items[0]
        box = (95, top_y + 20, W - 95, top_y + 960)
        draw.rectangle([box[0] - 8, box[1] - 8, box[2] + 8, box[3] + 8], outline=border, width=3)
        paste_fit_pil(canvas, item["img"], box, crop_mode)
        meta = item["meta"]
        y = box[3] + 45
        draw.text((100, y), meta.get("name", ""), fill=dark, font=get_font(40, True))
        y += 66
        draw.rectangle([95, y, W - 95, y + 66], outline=border, width=2)
        draw.text((115, y + 33), f"TILE NAME:   {meta.get('name', '')}", fill=dark, font=f_sub, anchor="lm")
        y += 88
        draw.text((100, y), f"TILES SIZE:   {meta.get('size') or cfg.get('tile_size', '')}", fill=dark, font=f_sub)
        y += 52
        parts = []
        if meta.get("box"):
            parts.append(f"BOX:  {meta['box']}")
        if meta.get("location"):
            parts.append(f"L:-  {meta['location']}")
        if meta.get("grade"):
            parts.append(f"GRADE:  {meta['grade']}")
        draw.text((100, y), "        |        ".join(parts) if parts else "BOX:  —", fill=dark, font=f_sub)
    elif style == "list5" or layout == 5:
        gap = 18
        row_h = (bot_y - top_y - gap * 4) // 5
        for i, item in enumerate(items):
            ry = top_y + i * (row_h + gap)
            draw.rectangle([55, ry, W - 55, ry + row_h], outline=gold, width=2, fill=(255, 255, 255))
            idx_num = (page_num - 1) * 5 + i + 1
            draw.rectangle([75, ry + (row_h // 2) - 34, 143, ry + (row_h // 2) + 34], fill=navy)
            draw.text((109, ry + row_h // 2), str(idx_num), fill=(255, 255, 255), font=f_badge, anchor="mm")
            paste_fit_pil(canvas, item["img"], (175, ry + 18, 520, ry + row_h - 18), crop_mode)
            meta = item["meta"]
            tx = 560
            draw.text((tx, ry + 26), f"DESIGN {idx_num:02d}", fill=gold, font=get_font(26, True))
            draw.text((tx, ry + 66), f"Design No / Name:  {meta.get('name', '—')}", fill=dark, font=f_small)
            draw.text((tx, ry + 102), f"Size:  {meta.get('size') or cfg.get('tile_size', '—')}", fill=dark, font=f_small)
            draw.text((tx, ry + 138), f"Grade:  {meta.get('grade', 'PRE / COM')}", fill=dark, font=f_small)
            draw.text((tx, ry + 174), f"Location:  {meta.get('location', '—')}     Stock:  {meta.get('box', '—')}", fill=dark, font=f_small)
    else:
        cols = 1 if layout in (2, 3) else 2
        rows = (layout + cols - 1) // cols
        pad = 24
        cw = (W - 110 - pad * (cols - 1)) // cols
        ch = (bot_y - top_y - pad * (rows - 1)) // rows
        for i, item in enumerate(items):
            r, c = i // cols, i % cols
            x1 = 55 + c * (cw + pad)
            y1 = top_y + r * (ch + pad)
            x2, y2 = x1 + cw, y1 + ch
            draw.rectangle([x1, y1, x2, y2], outline=border, width=2, fill=(252, 252, 253))
            img_h = int((y2 - y1) * 0.72)
            paste_fit_pil(canvas, item["img"], (x1 + 12, y1 + 12, x2 - 12, y1 + img_h), crop_mode)
            meta = item["meta"]
            ty = y1 + img_h + 22
            draw.text((x1 + 18, ty), meta.get("name", ""), fill=dark, font=f_label)
            draw.text((x1 + 18, ty + 34), f"Size: {meta.get('size') or cfg.get('tile_size', '')}   Box: {meta.get('box', '—')}", fill=muted, font=f_small)
    return canvas


def build_auto_pdf(items, cfg, out_path):
    doc = fitz.open()
    layout = max(1, int(cfg.get("layout_mode", 1)))
    total_pages = (len(items) + layout - 1) // layout
    for p in range(total_pages):
        chunk = items[p * layout:(p + 1) * layout]
        page_img = render_auto_page(chunk, p + 1, total_pages, cfg)
        buf = io.BytesIO()
        page_img.save(buf, format="JPEG", quality=85, optimize=True)
        page = doc.new_page(width=595, height=842)
        page.insert_image(fitz.Rect(0, 0, 595, 842), stream=buf.getvalue())
        del page_img, buf
        if p % 10 == 0:
            gc.collect()
    doc.save(out_path, deflate=True)
    doc.close()


def build_auto_pptx(items, cfg, out_path):
    prs = Presentation()
    prs.slide_width = Inches(8.27)
    prs.slide_height = Inches(11.69)
    blank = min(prs.slide_layouts, key=lambda l: len(l.placeholders))
    layout = max(1, int(cfg.get("layout_mode", 1)))
    total_pages = (len(items) + layout - 1) // layout
    for p in range(total_pages):
        chunk = items[p * layout:(p + 1) * layout]
        page_img = render_auto_page(chunk, p + 1, total_pages, cfg)
        buf = io.BytesIO()
        page_img.save(buf, format="JPEG", quality=88, optimize=True)
        buf.seek(0)
        slide = prs.slides.add_slide(blank)
        slide.shapes.add_picture(buf, 0, 0, prs.slide_width, prs.slide_height)
        del page_img, buf
        if p % 10 == 0:
            gc.collect()
    prs.save(out_path)


# =========================
# ROUTES (Original index.html compatible)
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
        pil_img = Image.open(io.BytesIO(f.read()))
        pil_img = ImageOps.exif_transpose(pil_img).convert("RGB")
        rot = int(request.form.get("rotate", 0))
        img_bgr = rotate_bgr(cv2.cvtColor(np.array(pil_img), cv2.COLOR_RGB2BGR), rot)
        corners = detect_tile_corners(img_bgr)
        return jsonify({"corners": corners})
    except Exception:
        return jsonify({"corners": None})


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
    slides_info = []
    for i, slide in enumerate(prs.slides):
        slides_info.append({
            "index": i,
            "preview_url": f"/preview/{sid}/{i}",
            "frames": detect_photo_frames(slide, prs.slide_width, prs.slide_height)
        })

    return jsonify({
        "session_id": sid,
        "slide_count": len(prs.slides),
        "slides": slides_info
    })


@app.route("/preview/<sid>/<int:idx>")
def get_preview(sid, idx):
    p = os.path.join(UPLOAD_ROOT, sid, f"slide_{idx}.png")
    return send_file(p, mimetype="image/png")


@app.route("/generate", methods=["POST"])
def generate_catalog():
    sid = request.form.get("session_id")
    template_idx = int(request.form.get("template_idx", 0))
    fill_mode = request.form.get("fill_mode", "multi_fill_all")
    auto_frame_fit = request.form.get("auto_frame_fit", "true") == "true"
    use_perspective = request.form.get("perspective", "true") == "true"
    crop_mode = request.form.get("crop_mode", "cover")
    boxes = json.loads(request.form.get("boxes_json", "[]"))
    deltas = json.loads(request.form.get("deltas_json", "[]"))
    manual_corners = json.loads(request.form.get("manual_corners_json", "{}"))
    if not boxes:
        boxes = [{"x": 0.2, "y": 0.2, "w": 0.6, "h": 0.6}]

    photos = request.files.getlist("photos")
    if not sid or not photos:
        return jsonify({"error": "Session ya photos missing hain"}), 400

    sdir = get_session_dir(sid)
    pptx_path = os.path.join(sdir, "template.pptx")
    prs = Presentation(pptx_path)
    sw, sh = prs.slide_width, prs.slide_height

    if fill_mode == "multi_fill_all":
        total_slides = len(prs.slides)
        p_idx = 0

        for s_idx in range(total_slides):
            if p_idx >= len(photos):
                break
            slide = prs.slides[s_idx]
            s_boxes = resolve_slide_boxes(slide, sw, sh, boxes, deltas, auto_frame_fit)
            for b in s_boxes:
                if p_idx >= len(photos):
                    break
                raw_bytes = photos[p_idx].read()
                target_ratio = (b["w"] * sw) / max(1, (b["h"] * sh))
                mc = manual_corners.get(str(p_idx))
                img_stream = process_tile_photo(raw_bytes, target_ratio, use_perspective, crop_mode, mc)
                del raw_bytes
                place_photo_in_box(slide, sw, sh, b, img_stream)
                del img_stream
                p_idx += 1
                if p_idx % 10 == 0:
                    gc.collect()

        last_template = prs.slides[total_slides - 1]
        last_boxes = resolve_slide_boxes(last_template, sw, sh, boxes, deltas, auto_frame_fit)
        while p_idx < len(photos):
            nslide = duplicate_slide(prs, last_template)
            for b in last_boxes:
                if p_idx >= len(photos):
                    break
                raw_bytes = photos[p_idx].read()
                target_ratio = (b["w"] * sw) / max(1, (b["h"] * sh))
                mc = manual_corners.get(str(p_idx))
                img_stream = process_tile_photo(raw_bytes, target_ratio, use_perspective, crop_mode, mc)
                del raw_bytes
                place_photo_in_box(nslide, sw, sh, b, img_stream)
                del img_stream
                p_idx += 1
                if p_idx % 10 == 0:
                    gc.collect()
    else:
        template_slide = prs.slides[template_idx]
        per_page = 1 if fill_mode == "single_repeat" else len(boxes)
        active_boxes = [boxes[0]] if fill_mode == "single_repeat" else boxes

        new_slide_elems = []
        for start in range(0, len(photos), per_page):
            chunk = photos[start:start + per_page]
            nslide = duplicate_slide(prs, template_slide)

            for bi, photo in enumerate(chunk):
                p_idx = start + bi
                b = active_boxes[bi]
                tile_name = os.path.splitext(photo.filename)[0]
                if fill_mode == "single_repeat":
                    for shp in nslide.shapes:
                        if shp.has_text_frame:
                            for para in shp.text_frame.paragraphs:
                                for run in para.runs:
                                    if "{{NAME}}" in run.text:
                                        run.text = run.text.replace("{{NAME}}", tile_name)

                raw_bytes = photo.read()
                target_ratio = (b["w"] * sw) / max(1, (b["h"] * sh))
                mc = manual_corners.get(str(p_idx))
                img_stream = process_tile_photo(raw_bytes, target_ratio, use_perspective, crop_mode, mc)
                del raw_bytes
                place_photo_in_box(nslide, sw, sh, b, img_stream)
                del img_stream

            if start % 10 == 0:
                gc.collect()
            new_slide_elems.append(prs.slides._sldIdLst[-1])

        sldIdLst = prs.slides._sldIdLst
        for el in new_slide_elems:
            sldIdLst.remove(el)
        for offset, el in enumerate(new_slide_elems):
            sldIdLst.insert(template_idx + 1 + offset, el)

        old_rId = sldIdLst[template_idx].rId
        prs.part.drop_rel(old_rId)
        del sldIdLst[template_idx]

    out_path = os.path.join(sdir, "Tiles_Catalog_Final.pptx")
    prs.save(out_path)
    return send_file(out_path, as_attachment=True, download_name="Tiles_Catalog_Final.pptx")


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

    items = []
    for i, f in enumerate(photos):
        meta = tile_meta_list[i] if i < len(tile_meta_list) else {}
        if not meta.get("name"):
            meta["name"] = os.path.splitext(f.filename)[0]
        raw = f.read()
        stream = process_tile_photo(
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
        items.append({"img": Image.open(stream).convert("RGB"), "meta": meta})
        if (i + 1) % 20 == 0:
            gc.collect()

    if cfg["export_format"] == "pptx":
        out_path = os.path.join(sdir, "Tiles_Catalog_Final.pptx")
        build_auto_pptx(items, cfg, out_path)
        return send_file(out_path, as_attachment=True, download_name="Tiles_Catalog_Final.pptx")

    out_path = os.path.join(sdir, "Tiles_Catalog_Final.pdf")
    build_auto_pdf(items, cfg, out_path)
    return send_file(out_path, as_attachment=True, download_name="Tiles_Catalog_Final.pdf")


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port)
