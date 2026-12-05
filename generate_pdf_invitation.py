"""
Generates a single-page A4 royal burgundy-and-gold Engagement Invitation PDF
for Tulsi Priya & Badal Kumar with natively shaped Hindi Devanagari text
(via Windows DirectWrite Nirmala UI at high DPI) and a clickable Google Maps link.
"""

from __future__ import annotations

import json
import math
import subprocess
from pathlib import Path

from PIL import Image
import pypdf
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas

BASE_DIR = Path(__file__).resolve().parent
SCRATCH_DIR = Path(r"C:\Users\aravr\.gemini\antigravity\brain\3f83728b-2b94-4fec-ba9c-552df9085e00\scratch")
PS_SCRIPT = Path(r"C:\Users\aravr\.gemini\antigravity\scratch\engagement-invitation-video\render_hindi_texts.ps1")

SPRITES_DIR = SCRATCH_DIR / "pdf_hindi_sprites"
SPEC_JSON = SCRATCH_DIR / "pdf_hindi_spec.json"
OUT_PDF = BASE_DIR / "tulsi-badal-engagement-invitation.pdf"

MAPS_URL = "https://maps.app.goo.gl/sDHf2k4xsJ7FCm378"

W, H = A4  # 595.27 x 841.89 pt

C_BURGUNDY = colors.HexColor("#350914")
C_MAROON = colors.HexColor("#5B1022")
C_MAROON_LIGHT = colors.HexColor("#6D1629")
C_GOLD = colors.HexColor("#C9A45C")
C_GOLD_LIGHT = colors.HexColor("#F3DFA5")
C_PEACH = colors.HexColor("#FEDEC4")
C_ROSE = colors.HexColor("#E07A8C")


def render_hindi_sprites() -> dict[str, tuple[Path, int, int]]:
    # Render at 3x resolution so Devanagari text is 288+ DPI sharp in print
    scale = 3.0
    items = [
        {"id": "mantra", "text": "॥ श्री गणेशाय नमः ॥", "size": 14 * scale, "bold": True, "color": "#F3DFA5", "max_width": 420 * scale, "line_height": 0},
        {"id": "title_hi", "text": "शुभ सगाई निमंत्रण", "size": 28 * scale, "bold": True, "color": "#FEDEC4", "max_width": 460 * scale, "line_height": 0},
        {"id": "shloka", "text": "मंगलम् भगवान विष्णुः, मंगलम् गरुडध्वजः । मंगलम् पुण्डरीकाक्षः, मंगलाय तनोहरि ॥", "size": 9.8 * scale, "bold": False, "color": "#E8D5A3", "max_width": 470 * scale, "line_height": 14 * scale},
        {"id": "intro", "text": "परमपिता परमात्मा की असीम कृपा से", "size": 11 * scale, "bold": False, "color": "#E8D5A3", "max_width": 400 * scale, "line_height": 0},
        {"id": "bride_name", "text": "आयुष्मति तुलसी प्रिया", "size": 22 * scale, "bold": True, "color": "#FEDEC4", "max_width": 440 * scale, "line_height": 0},
        {"id": "bride_meta", "text": "(सुपुत्री श्रीमती हेमलता देवी एवं श्री प्रदीप सिंह)\nनिवासी सिकंदरपुर, चंडी प्रसाद लेन, भागलपुर", "size": 10.5 * scale, "bold": False, "color": "#E8D5A3", "max_width": 430 * scale, "line_height": 15.5 * scale},
        {"id": "sang", "text": "संग", "size": 14 * scale, "bold": True, "color": "#F3DFA5", "max_width": 120 * scale, "line_height": 0},
        {"id": "groom_name", "text": "आयुष्मान बादल कुमार", "size": 22 * scale, "bold": True, "color": "#FEDEC4", "max_width": 440 * scale, "line_height": 0},
        {"id": "groom_meta", "text": "(सुपुत्र श्रीमती रानी सिंह एवं श्री दीपक कुमार सिंह)\nनिवासी लक्ष्मीपुर (चंदनिया), संग्रामपुर, मुंगेर", "size": 10.5 * scale, "bold": False, "color": "#E8D5A3", "max_width": 430 * scale, "line_height": 15.5 * scale},
        {"id": "invite_msg", "text": "के शुभ सगाई (रिंग सेरेमनी) के पावन अवसर पर आपको सपरिवार सादर आमंत्रित करते हैं।\nकृपया पधार कर वर-वधु को अपना शुभ आशीर्वाद प्रदान कर हमें अनुग्रहित करें।", "size": 10.2 * scale, "bold": False, "color": "#FEDEC4", "max_width": 420 * scale, "line_height": 15.5 * scale},
        {"id": "date_main", "text": "रविवार, दिनांक 13 दिसम्बर 2026", "size": 15.5 * scale, "bold": True, "color": "#F3DFA5", "max_width": 420 * scale, "line_height": 0},
        {"id": "time_main", "text": "प्रातः 10:00 बजे से दोपहर 2:00 बजे तक", "size": 11.5 * scale, "bold": True, "color": "#FEDEC4", "max_width": 420 * scale, "line_height": 0},
        {"id": "ev1_t", "text": "स्वागत एवं गणेश वंदना", "size": 9.8 * scale, "bold": True, "color": "#FEDEC4", "max_width": 145 * scale, "line_height": 0},
        {"id": "ev1_s", "text": "प्रातः 10:00 बजे", "size": 8.8 * scale, "bold": False, "color": "#C9A45C", "max_width": 145 * scale, "line_height": 0},
        {"id": "ev2_t", "text": "शुभ सगाई व रिंग सेरेमनी", "size": 9.8 * scale, "bold": True, "color": "#FEDEC4", "max_width": 148 * scale, "line_height": 0},
        {"id": "ev2_s", "text": "प्रातः 11:30 बजे", "size": 8.8 * scale, "bold": False, "color": "#C9A45C", "max_width": 145 * scale, "line_height": 0},
        {"id": "ev3_t", "text": "स्नेहभोज एवं आशीर्वाद", "size": 9.8 * scale, "bold": True, "color": "#FEDEC4", "max_width": 145 * scale, "line_height": 0},
        {"id": "ev3_s", "text": "दोपहर 12:30 – 2:00 बजे", "size": 8.8 * scale, "bold": False, "color": "#C9A45C", "max_width": 145 * scale, "line_height": 0},
        {"id": "venue_lbl", "text": "कार्यक्रम स्थल", "size": 9.5 * scale, "bold": True, "color": "#C9A45C", "max_width": 300 * scale, "line_height": 0},
        {"id": "venue_name", "text": "अर्चना विवाभवन (Archana Vhibabhaban)", "size": 13.5 * scale, "bold": True, "color": "#FEDEC4", "max_width": 440 * scale, "line_height": 0},
        {"id": "venue_addr", "text": "सिकंदरपुर रोड, भागलपुर (बिहार)", "size": 10.5 * scale, "bold": False, "color": "#E8D5A3", "max_width": 420 * scale, "line_height": 0},
        {"id": "end_bless", "text": "आपकी उपस्थिति एवं शुभ आशीर्वाद हमारे लिए अमूल्य हैं।", "size": 10.5 * scale, "bold": True, "color": "#F3DFA5", "max_width": 460 * scale, "line_height": 0},
        {"id": "sender", "text": "प्रेषक : श्रीमती हेमलता देवी एवं श्री प्रदीप सिंह (भागलपुर)  |  श्रीमती रानी सिंह एवं श्री दीपक कुमार सिंह (मुंगेर)", "size": 9.2 * scale, "bold": False, "color": "#E8D5A3", "max_width": 480 * scale, "line_height": 13.5 * scale},
    ]

    SPEC_JSON.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
    subprocess.run(
        [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(PS_SCRIPT),
            "-SpecJsonPath",
            str(SPEC_JSON),
            "-OutDir",
            str(SPRITES_DIR),
        ],
        check=True,
    )

    out: dict[str, tuple[Path, int, int]] = {}
    for item in items:
        p = SPRITES_DIR / f"{item['id']}.png"
        with Image.open(p) as im:
            out[item["id"]] = (p, im.width, im.height)
    return out


def draw_sprite_center(c: canvas.Canvas, info: tuple[Path, int, int], cx: float, cy: float, scale: float = 1 / 3.0) -> None:
    path, pw, ph = info
    dw, dh = pw * scale, ph * scale
    c.drawImage(str(path), cx - dw / 2.0, cy - dh / 2.0, width=dw, height=dh, mask="auto")


def draw_mandala(c: canvas.Canvas, cx: float, cy: float, radius: float) -> None:
    c.saveState()
    c.setStrokeColor(C_GOLD)
    c.setStrokeAlpha(0.11)
    c.setLineWidth(0.7)
    for r in [radius, radius * 0.82, radius * 0.52]:
        c.circle(cx, cy, r, stroke=1, fill=0)
    for i in range(16):
        ang = 2 * math.pi * i / 16.0
        px = cx + math.cos(ang) * radius * 0.62
        py = cy + math.sin(ang) * radius * 0.62
        c.circle(px, py, radius * 0.22, stroke=1, fill=0)
        c.line(cx, cy, cx + math.cos(ang) * radius, cy + math.sin(ang) * radius)
    c.restoreState()


def draw_ganesh_icon(c: canvas.Canvas, cx: float, cy: float) -> None:
    c.saveState()
    c.setStrokeColor(C_GOLD)
    c.setFillColor(C_GOLD)
    c.setLineWidth(1.8)
    c.setLineCap(1)
    c.setLineJoin(1)

    # Crown
    p = c.beginPath()
    p.moveTo(cx - 7, cy + 12)
    p.lineTo(cx, cy + 23)
    p.lineTo(cx + 7, cy + 12)
    p.close()
    c.setFillAlpha(0.32)
    c.drawPath(p, stroke=1, fill=1)

    # Head circle & ears
    c.setFillAlpha(0.12)
    c.circle(cx, cy, 12, stroke=1, fill=1)
    c.circle(cx - 14, cy + 1, 6, stroke=1, fill=0)
    c.circle(cx + 14, cy + 1, 6, stroke=1, fill=0)

    # Eyes
    c.setFillColor(C_PEACH)
    c.setFillAlpha(1.0)
    c.circle(cx - 4.2, cy + 2, 1.3, stroke=0, fill=1)
    c.circle(cx + 4.2, cy + 2, 1.3, stroke=0, fill=1)

    # Trunk
    t = c.beginPath()
    t.moveTo(cx, cy - 1)
    t.curveTo(cx, cy - 12, cx + 4, cy - 20, cx + 10, cy - 17)
    c.drawPath(t, stroke=1, fill=0)

    # Base arch
    b = c.beginPath()
    b.moveTo(cx - 24, cy - 24)
    b.curveTo(cx - 10, cy - 18, cx + 10, cy - 18, cx + 24, cy - 24)
    c.drawPath(b, stroke=1, fill=0)
    c.restoreState()


def draw_divider(c: canvas.Canvas, cx: float, cy: float, half_w: float = 95) -> None:
    c.saveState()
    c.setStrokeColor(C_GOLD)
    c.setLineWidth(0.9)
    c.line(cx - half_w, cy, cx - 10, cy)
    c.line(cx + 10, cy, cx + half_w, cy)
    p = c.beginPath()
    p.moveTo(cx, cy + 4)
    p.lineTo(cx + 4, cy)
    p.lineTo(cx, cy - 4)
    p.lineTo(cx - 4, cy)
    p.close()
    c.setFillColor(C_GOLD)
    c.drawPath(p, stroke=0, fill=1)
    c.restoreState()


def draw_rings(c: canvas.Canvas, cx: float, cy: float) -> None:
    c.saveState()
    c.setLineWidth(1.6)
    c.setStrokeColor(C_GOLD_LIGHT)
    c.circle(cx - 6, cy, 8.5, stroke=1, fill=0)
    c.setStrokeColor(C_ROSE)
    c.circle(cx + 6, cy, 8.5, stroke=1, fill=0)
    # Diamond glint
    p = c.beginPath()
    p.moveTo(cx + 6, cy + 12.5)
    p.lineTo(cx + 8.5, cy + 10)
    p.lineTo(cx + 6, cy + 7.5)
    p.lineTo(cx + 3.5, cy + 10)
    p.close()
    c.setFillColor(C_GOLD_LIGHT)
    c.drawPath(p, stroke=0, fill=1)
    c.restoreState()


def build_pdf() -> None:
    sprites = render_hindi_sprites()
    c = canvas.Canvas(str(OUT_PDF), pagesize=A4)
    c.setTitle("शुभ सगाई निमंत्रण — तुलसी प्रिया संग बादल कुमार")
    c.setAuthor("Pradeep Singh & Deepak Kumar Singh Families")

    # 1. Royal Burgundy Backdrop + Subtle Radial Glow
    c.setFillColor(C_BURGUNDY)
    c.rect(0, 0, W, H, stroke=0, fill=1)

    c.saveState()
    c.setFillColor(C_MAROON_LIGHT)
    c.setFillAlpha(0.35)
    c.circle(W / 2, H * 0.72, 230, stroke=0, fill=1)
    c.circle(W / 2, H * 0.22, 210, stroke=0, fill=1)
    c.restoreState()

    draw_mandala(c, W / 2, H * 0.54, 210)

    # 2. Outer & Inner Gold Borders + Corner Diamonds
    m1 = 8 * mm
    m2 = 10.5 * mm
    c.setStrokeColor(C_GOLD)
    c.setLineWidth(1.8)
    c.roundRect(m1, m1, W - 2 * m1, H - 2 * m1, 4, stroke=1, fill=0)

    c.saveState()
    c.setDash(3, 3)
    c.setLineWidth(0.9)
    c.setStrokeAlpha(0.78)
    c.roundRect(m2, m2, W - 2 * m2, H - 2 * m2, 2, stroke=1, fill=0)
    c.restoreState()

    for dx, dy in [(m1, m1), (W - m1, m1), (m1, H - m1), (W - m1, H - m1)]:
        p = c.beginPath()
        p.moveTo(dx, dy + 4.5)
        p.lineTo(dx + 4.5, dy)
        p.lineTo(dx, dy - 4.5)
        p.lineTo(dx - 4.5, dy)
        p.close()
        c.setFillColor(C_GOLD)
        c.drawPath(p, stroke=0, fill=1)

    cx = W / 2.0

    # 3. Header Section
    draw_ganesh_icon(c, cx, H - 30 * mm)
    draw_sprite_center(c, sprites["mantra"], cx, H - 43 * mm)
    draw_sprite_center(c, sprites["title_hi"], cx, H - 55 * mm)

    c.setFont("Times-Italic", 12)
    c.setFillColor(C_GOLD)
    c.drawCentredString(cx, H - 64 * mm, "ENGAGEMENT INVITATION")

    draw_sprite_center(c, sprites["shloka"], cx, H - 72 * mm)

    # 4. Arched Couple Card
    arch_x = 18 * mm
    arch_w = W - 36 * mm
    arch_y = 97 * mm
    arch_h = 114 * mm

    c.saveState()
    c.setFillColor(C_MAROON)
    c.setFillAlpha(0.42)
    c.setStrokeColor(C_GOLD)
    c.setLineWidth(1.4)
    c.roundRect(arch_x, arch_y, arch_w, arch_h, 24, stroke=1, fill=1)
    c.setLineWidth(0.6)
    c.setStrokeAlpha(0.45)
    c.roundRect(arch_x + 4, arch_y + 4, arch_w - 8, arch_h - 8, 21, stroke=1, fill=0)
    c.restoreState()

    draw_sprite_center(c, sprites["intro"], cx, arch_y + arch_h - 10 * mm)
    draw_sprite_center(c, sprites["bride_name"], cx, arch_y + arch_h - 21 * mm)
    draw_sprite_center(c, sprites["bride_meta"], cx, arch_y + arch_h - 33 * mm)

    draw_rings(c, cx - 22 * mm, arch_y + arch_h - 48 * mm)
    draw_sprite_center(c, sprites["sang"], cx, arch_y + arch_h - 48 * mm)
    draw_rings(c, cx + 22 * mm, arch_y + arch_h - 48 * mm)

    draw_sprite_center(c, sprites["groom_name"], cx, arch_y + arch_h - 62 * mm)
    draw_sprite_center(c, sprites["groom_meta"], cx, arch_y + arch_h - 74 * mm)

    draw_divider(c, cx, arch_y + 24 * mm, half_w=95)
    draw_sprite_center(c, sprites["invite_msg"], cx, arch_y + 12 * mm)

    # 5. Date, Program & Venue Card
    det_x = 18 * mm
    det_w = W - 36 * mm
    det_y = 29 * mm
    det_h = 62 * mm

    c.saveState()
    c.setFillColor(C_MAROON)
    c.setFillAlpha(0.55)
    c.setStrokeColor(C_GOLD)
    c.setLineWidth(1.2)
    c.roundRect(det_x, det_y, det_w, det_h, 8, stroke=1, fill=1)
    c.restoreState()

    draw_sprite_center(c, sprites["date_main"], cx, det_y + det_h - 7.5 * mm)
    draw_sprite_center(c, sprites["time_main"], cx, det_y + det_h - 14.5 * mm)

    # 3 Mini Program Boxes
    gap = 4 * mm
    box_w = (det_w - 14 * mm - 2 * gap) / 3.0
    box_h = 14.5 * mm
    box_y = det_y + det_h - 33 * mm
    start_bx = det_x + 7 * mm

    for idx, (tid, sid) in enumerate([("ev1_t", "ev1_s"), ("ev2_t", "ev2_s"), ("ev3_t", "ev3_s")]):
        bx = start_bx + idx * (box_w + gap)
        c.saveState()
        c.setFillColor(C_BURGUNDY)
        c.setFillAlpha(0.58)
        c.setStrokeColor(C_GOLD)
        c.setStrokeAlpha(0.7)
        c.setLineWidth(0.8)
        c.roundRect(bx, box_y, box_w, box_h, 5, stroke=1, fill=1)
        c.restoreState()
        draw_sprite_center(c, sprites[tid], bx + box_w / 2.0, box_y + 9.5 * mm)
        draw_sprite_center(c, sprites[sid], bx + box_w / 2.0, box_y + 4.3 * mm)

    # Venue & Clickable Google Maps Button
    draw_sprite_center(c, sprites["venue_lbl"], cx, det_y + 23.5 * mm)
    draw_sprite_center(c, sprites["venue_name"], cx, det_y + 18 * mm)
    draw_sprite_center(c, sprites["venue_addr"], cx, det_y + 12.5 * mm)

    btn_w = 72 * mm
    btn_h = 7.8 * mm
    btn_x = cx - btn_w / 2.0
    btn_y = det_y + 2.5 * mm

    c.saveState()
    c.setFillColor(C_GOLD_LIGHT)
    c.setStrokeColor(C_GOLD)
    c.setLineWidth(0.9)
    c.roundRect(btn_x, btn_y, btn_w, btn_h, btn_h / 2.0, stroke=1, fill=1)
    c.setFillColor(C_MAROON)
    c.setFont("Helvetica-Bold", 9.5)
    c.drawCentredString(cx, btn_y + 2.6 * mm, "Open Venue Location on Google Maps")
    c.restoreState()

    # Clickable PDF Link Annotation
    c.linkURL(MAPS_URL, (btn_x, btn_y, btn_x + btn_w, btn_y + btn_h), relative=0)

    # 6. Footer / Sender
    draw_sprite_center(c, sprites["end_bless"], cx, 21.5 * mm)
    draw_sprite_center(c, sprites["sender"], cx, 15.2 * mm)

    c.showPage()
    c.save()

    reader = pypdf.PdfReader(str(OUT_PDF))
    annots = [a.get_object().get("/A", {}).get("/URI") for a in (reader.pages[0].get("/Annots") or [])]
    print("PDF:", OUT_PDF)
    print("Pages:", len(reader.pages))
    print("Links:", annots)
    print("Size KB:", round(OUT_PDF.stat().st_size / 1024, 1))


if __name__ == "__main__":
    build_pdf()
