# -*- coding: utf-8 -*-
"""
dem_plat / build_pptx.py
"""

import sys, os, copy
sys.stdout.reconfigure(encoding="utf-8")

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from lxml import etree

BASE   = r"c:\ws_soy\dem_plat"
IMGDIR = os.path.join(BASE, "images")
FIRST3 = os.path.join(BASE, "first 3 slides.pptx")
OUTPUT = os.path.join(BASE, "final_output.pptx")

C_NAVY    = RGBColor(0x1C, 0x2C, 0x4A)
C_INDIGO  = RGBColor(0x3B, 0x4E, 0x7A)
C_GOLD    = RGBColor(0xC9, 0xA8, 0x4C)
C_CREAM   = RGBColor(0xF5, 0xF1, 0xE8)
C_RED     = RGBColor(0x8B, 0x1A, 0x2F)
C_WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
C_LGRAY   = RGBColor(0xCC, 0xCC, 0xCC)
C_OVERLAY = RGBColor(0x1C, 0x2C, 0x4A)

SW = Inches(13.33)
SH = Inches(7.5)

def pt(n): return Pt(n)
def inch(n): return Inches(n)

def set_line_spacing(para, spacing=1.15):
    pPr = para._pPr
    if pPr is None:
        pPr = para._p.get_or_add_pPr()
    lnSpc = pPr.find(qn('a:lnSpc'))
    if lnSpc is None:
        lnSpc = etree.SubElement(pPr, qn('a:lnSpc'))
    spcPct = lnSpc.find(qn('a:spcPct'))
    if spcPct is None:
        spcPct = etree.SubElement(lnSpc, qn('a:spcPct'))
    spcPct.set('val', str(int(spacing * 100000)))

def set_bg_color(slide, rgb: RGBColor):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = rgb

def add_rect(slide, left, top, width, height, fill_rgb=None, alpha=None, line_rgb=None, line_width=None):
    shape = slide.shapes.add_shape(1, left, top, width, height)
    shape.line.fill.background()
    if fill_rgb:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_rgb
    else:
        shape.fill.background()
    if line_rgb and line_width:
        shape.line.color.rgb = line_rgb
        shape.line.width = line_width
    elif not line_rgb:
        shape.line.fill.background()
    return shape

def add_textbox(slide, left, top, width, height):
    txb = slide.shapes.add_textbox(left, top, width, height)
    txb.text_frame.word_wrap = True
    return txb

def add_para(tf, text, font_name="Noto Sans KR", font_size=20, bold=False,
             color=None, align=PP_ALIGN.LEFT, space_before=0, space_after=6,
             line_spacing=1.15):
    if len(tf.paragraphs) == 1 and tf.paragraphs[0].text == "":
        p = tf.paragraphs[0]
    else:
        p = tf.add_paragraph()
    p.text = text
    p.alignment = align
    run = p.runs[0] if p.runs else p.add_run()
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = color
    p.space_before = Pt(space_before)
    p.space_after  = Pt(space_after)
    set_line_spacing(p, line_spacing)
    return p

def add_image_cover(slide, img_path, left, top, width, height):
    if not os.path.exists(img_path):
        print(f"  [SKIP] {img_path}")
        return None
    try:
        pic = slide.shapes.add_picture(img_path, left, top, width=width, height=height)
        return pic
    except Exception as e:
        print(f"  [FAIL] {img_path}: {e}")
        return None

def add_gold_accent_line(slide, left, top, width=Inches(0.8), height=Pt(3)):
    bar = slide.shapes.add_shape(1, left, top, width, height)
    bar.fill.solid()
    bar.fill.fore_color.rgb = C_GOLD
    bar.line.fill.background()
    return bar

def add_footer(slide, slide_idx):
    # page number
    tx = add_textbox(slide, SW - inch(1.0), SH - inch(0.5), inch(0.8), inch(0.3))
    p = add_para(tx.text_frame, str(slide_idx + 1), font_name="Noto Sans KR", font_size=12, color=C_GOLD, align=PP_ALIGN.RIGHT, space_after=0)
    # logo text
    tx2 = add_textbox(slide, inch(0.5), SH - inch(0.5), inch(2.0), inch(0.3))
    p2 = add_para(tx2.text_frame, "느티나무도서관", font_name="Noto Sans KR", font_size=12, color=C_GOLD, bold=True, align=PP_ALIGN.LEFT, space_after=0)

def make_fullbleed_photo_slide(prs, img_name, overlay_text, sub_text=None,
                                overlay_y_ratio=0.48, overlay_h_ratio=0.32,
                                text_align=PP_ALIGN.CENTER, dark_overlay=True):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    img_path = os.path.join(IMGDIR, img_name)
    add_image_cover(slide, img_path, 0, 0, SW, SH)
    if dark_overlay:
        ov_top  = int(SH * overlay_y_ratio)
        ov_h    = int(SH * overlay_h_ratio)
        overlay = add_rect(slide, 0, ov_top, SW, ov_h, fill_rgb=C_OVERLAY)
        spPr = overlay.fill._xPr
        solidFill = spPr.find(qn('a:solidFill'))
        if solidFill is not None:
            srgbClr = solidFill.find(qn('a:srgbClr'))
            if srgbClr is None: srgbClr = solidFill.find(qn('a:sysClr'))
            if srgbClr is not None:
                alpha_el = etree.SubElement(srgbClr, qn('a:alpha'))
                alpha_el.set('val', '80000')

    ov_top2 = int(SH * overlay_y_ratio)
    ov_h2   = int(SH * overlay_h_ratio)
    tx = add_textbox(slide, inch(0.8), ov_top2 + pt(16), SW - inch(1.6), ov_h2 - pt(32))
    add_para(tx.text_frame, overlay_text,
             font_name="Noto Serif KR", font_size=32, bold=False,
             color=C_WHITE, align=text_align, line_spacing=1.3)
    if sub_text:
        add_para(tx.text_frame, sub_text,
                 font_name="Noto Sans KR", font_size=18,
                 color=C_CREAM, align=text_align,
                 space_before=6, line_spacing=1.15)
    return slide

def make_two_col_slide(prs, title, bullets, img_name, img_right=True, bg_rgb=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = bg_rgb or C_CREAM
    set_bg_color(slide, bg)
    text_color = C_NAVY if bg == C_CREAM else C_WHITE
    title_color = C_NAVY if bg == C_CREAM else C_WHITE

    add_rect(slide, 0, 0, SW, inch(1.1), fill_rgb=C_NAVY)
    tx = add_textbox(slide, inch(0.7), inch(0.18), SW - inch(1.4), inch(0.8))
    add_para(tx.text_frame, title,
             font_name="Noto Sans KR", font_size=28, bold=True,
             color=C_WHITE, align=PP_ALIGN.LEFT, space_after=0, line_spacing=1.15)

    img_w = inch(5.8)
    txt_w = SW - img_w - inch(0.2)
    if img_right: img_x, txt_x = SW - img_w, inch(0.5)
    else: img_x, txt_x = 0, img_w + inch(0.2)
    img_h = SH - inch(1.2)
    img_path = os.path.join(IMGDIR, img_name)
    add_image_cover(slide, img_path, img_x, inch(1.1), img_w, img_h)

    body_y = inch(1.3)
    body_h = SH - inch(1.5)
    body = add_textbox(slide, txt_x, body_y, txt_w, body_h)
    
    for i, item in enumerate(bullets):
        style = item.get("style", "body")
        text  = item.get("text", "")
        if style == "eyebrow":
            add_para(body.text_frame, text, font_name="Noto Sans KR", font_size=11, bold=True, color=C_GOLD, space_before=0, space_after=2, line_spacing=1.15)
        elif style == "heading":
            add_para(body.text_frame, text, font_name="Noto Serif KR", font_size=22, bold=False, color=title_color, space_before=6, space_after=4, line_spacing=1.25)
        elif style == "bullet":
            add_para(body.text_frame, "• " + text, font_name="Noto Serif KR", font_size=17, color=text_color, space_before=4, space_after=4, line_spacing=1.2)
        elif style == "quote":
            add_para(body.text_frame, "❝ " + text + " ❞", font_name="Noto Serif KR", font_size=16, color=C_RED, space_before=8, space_after=4, line_spacing=1.3)
        else:
            add_para(body.text_frame, text, font_name="Noto Serif KR", font_size=17, color=text_color, space_before=3, space_after=4, line_spacing=1.2)
    return slide

def make_text_only_slide(prs, title, blocks, bg_rgb=None, accent_side=True):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = bg_rgb or C_CREAM
    set_bg_color(slide, bg)
    add_rect(slide, 0, 0, SW, inch(1.0), fill_rgb=C_NAVY)
    tx = add_textbox(slide, inch(0.7), inch(0.15), SW - inch(1.4), inch(0.8))
    add_para(tx.text_frame, title, font_name="Noto Sans KR", font_size=28, bold=True, color=C_WHITE, align=PP_ALIGN.LEFT, space_after=0)

    if accent_side:
        bar = slide.shapes.add_shape(1, inch(0.6), inch(1.15), Pt(4), inch(5.8))
        bar.fill.solid(); bar.fill.fore_color.rgb = C_GOLD
        bar.line.fill.background()
        x_start = inch(0.95)
    else: x_start = inch(0.7)

    body = add_textbox(slide, x_start, inch(1.2), SW - x_start - inch(0.5), inch(6.0))
    text_color = C_NAVY if bg == C_CREAM else C_WHITE

    for item in blocks:
        style = item.get("style", "body")
        text  = item.get("text", "")
        if style == "eyebrow": add_para(body.text_frame, text, font_name="Noto Sans KR", font_size=11, bold=True, color=C_GOLD, space_before=10, space_after=2, line_spacing=1.15)
        elif style == "heading": add_para(body.text_frame, text, font_name="Noto Serif KR", font_size=26, bold=False, color=text_color, space_before=6, space_after=4, line_spacing=1.25)
        elif style == "bullet": add_para(body.text_frame, "▸  " + text, font_name="Noto Serif KR", font_size=18, color=text_color, space_before=5, space_after=4, line_spacing=1.2)
        elif style == "subbullet": add_para(body.text_frame, "    —  " + text, font_name="Noto Serif KR", font_size=15, color=C_INDIGO, space_before=2, space_after=2, line_spacing=1.15)
        elif style == "quote": add_para(body.text_frame, "❝  " + text + "  ❞", font_name="Noto Serif KR", font_size=18, color=C_RED, space_before=10, space_after=6, line_spacing=1.35)
        elif style == "stat": add_para(body.text_frame, text, font_name="Noto Sans KR", font_size=32, bold=True, color=C_GOLD, space_before=8, space_after=2, line_spacing=1.1)
        elif style == "divider": add_para(body.text_frame, "─" * 40, font_name="Noto Sans KR", font_size=9, color=C_LGRAY, space_before=8, space_after=6, line_spacing=1.0)
        else: add_para(body.text_frame, text, font_name="Noto Serif KR", font_size=18, color=text_color, space_before=3, space_after=4, line_spacing=1.2)

    return slide

def make_photo_grid_slide(prs, title, img_names, caption=None, note=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg_color(slide, C_NAVY)
    tx = add_textbox(slide, inch(0.7), inch(0.15), SW - inch(1.4), inch(0.75))
    add_para(tx.text_frame, title, font_name="Noto Sans KR", font_size=26, bold=True, color=C_WHITE, space_after=0)
    add_gold_accent_line(slide, inch(0.7), inch(0.9), width=inch(1.2))

    n = len(img_names)
    if n == 1:
        add_image_cover(slide, os.path.join(IMGDIR, img_names[0]), inch(0.5), inch(1.1), SW - inch(1.0), SH - inch(1.6))
    elif n == 2:
        gap = inch(0.15); w = (SW - inch(1.0) - gap) / 2; h = SH - inch(1.6)
        for k, name in enumerate(img_names): add_image_cover(slide, os.path.join(IMGDIR, name), inch(0.5) + k*(w+gap), inch(1.1), w, h)
    elif n == 3:
        gap = inch(0.12); w = (SW - inch(1.0) - gap*2) / 3; h = SH - inch(1.6)
        for k, name in enumerate(img_names): add_image_cover(slide, os.path.join(IMGDIR, name), inch(0.5) + k*(w+gap), inch(1.1), w, h)
    else:
        gap = inch(0.1); w = (SW - inch(0.9) - gap) / 2; h = (SH - inch(1.6) - gap) / 2
        for k, name in enumerate(img_names):
            row, col = divmod(k, 2)
            add_image_cover(slide, os.path.join(IMGDIR, name), inch(0.4) + col*(w+gap), inch(1.1) + row*(h+gap), w, h)

    if caption:
        cap = add_textbox(slide, inch(0.5), SH - inch(0.55), SW - inch(1.0), inch(0.5))
        add_para(cap.text_frame, caption, font_name="Noto Sans KR", font_size=13, color=C_CREAM, align=PP_ALIGN.CENTER, space_after=0)
    if note:
        nt = add_textbox(slide, inch(0.5), SH - inch(0.35), SW - inch(1.0), inch(0.3))
        add_para(nt.text_frame, note, font_name="Noto Sans KR", font_size=11, color=C_LGRAY, align=PP_ALIGN.CENTER, space_after=0)
    return slide

def make_closing_slide(prs, main_text, sub_text, img_name=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg_color(slide, C_NAVY)
    if img_name:
        add_image_cover(slide, os.path.join(IMGDIR, img_name), inch(6.0), 0, inch(7.33), SH)
        ov = add_rect(slide, inch(4.0), 0, inch(9.33), SH, fill_rgb=C_NAVY)
        spPr2 = ov.fill._xPr
        solidFill2 = spPr2.find(qn('a:solidFill'))
        if solidFill2 is not None:
            srgbClr2 = solidFill2.find(qn('a:srgbClr'))
            if srgbClr2 is not None:
                alpha_el2 = etree.SubElement(srgbClr2, qn('a:alpha')); alpha_el2.set('val', '70000')

    bar = slide.shapes.add_shape(1, inch(0.8), inch(1.5), Pt(4), inch(4.5))
    bar.fill.solid(); bar.fill.fore_color.rgb = C_GOLD; bar.line.fill.background()
    tx = add_textbox(slide, inch(1.15), inch(1.8), inch(7.5), inch(3.0))
    add_para(tx.text_frame, main_text, font_name="Noto Serif KR", font_size=34, color=C_WHITE, line_spacing=1.35, space_after=12)
    sub = add_textbox(slide, inch(1.15), inch(5.0), inch(7.5), inch(1.2))
    add_para(sub.text_frame, sub_text, font_name="Noto Sans KR", font_size=17, color=C_GOLD, line_spacing=1.2, space_after=0)
    return slide

# ==========================================
# 메인 빌드
# ==========================================
prs = Presentation()
prs.slide_width  = SW
prs.slide_height = SH

print("슬라이드 1~3: 복사 중...")
src = Presentation(FIRST3)
for idx in range(3):
    src_slide = src.slides[idx]
    blank = prs.slide_layouts[6]
    new_slide = prs.slides.add_slide(blank)

    dst_tree = new_slide.shapes._spTree
    for el in list(dst_tree): dst_tree.remove(el)

    if src_slide.background.fill.type is not None:
        try:
            bg_fill = src_slide.background.fill
            new_slide.background.fill.solid()
            new_slide.background.fill.fore_color.rgb = bg_fill.fore_color.rgb
        except: pass

    img_rId_map = {}
    for rel in src_slide.part.rels.values():
        if "/image" in rel.reltype:
            img_part = rel.target_part
            new_rId = new_slide.part.relate_to(img_part, rel.reltype)
            img_rId_map[rel.rId] = new_rId

    for el in src_slide.shapes._spTree:
        new_el = copy.deepcopy(el)
        for blip in new_el.iter(qn('a:blip')):
            old_rid = blip.get(qn('r:embed'))
            if old_rid and old_rid in img_rId_map:
                blip.set(qn('r:embed'), img_rId_map[old_rid])
        
        # 슬라이드 1, 3의 경우 텍스트를 흰색으로 강제 변경 (가독성 피드백)
        if idx in [0, 2]:
            for rPr in new_el.iter(qn('a:rPr')):
                solidFill = rPr.find(qn('a:solidFill'))
                if solidFill is None:
                    solidFill = etree.SubElement(rPr, qn('a:solidFill'))
                else:
                    for child in list(solidFill): solidFill.remove(child)
                srgbClr = etree.SubElement(solidFill, qn('a:srgbClr'))
                srgbClr.set('val', 'FFFFFF')
        
        dst_tree.append(new_el)
    
    add_footer(new_slide, idx)
    print(f"  슬라이드 {idx+1} 완료")

print("슬라이드 4: 전환의 인식...")
slide = make_text_only_slide(prs, "낡은 것은 죽어가고, 새 것은 아직 태어나지 않았다", [
    {"style": "eyebrow", "text": "ANTONIO GRAMSCI  ·  『옥중수고』"},
    {"style": "quote",   "text": "낡은 것은 죽어가고 있으며, 새 것은 아직 태어날 수 없다.\n지금은 바로 그 공백의 시간이다."},
    {"style": "divider", "text": ""},
    {"style": "body",    "text": "그러나, 우리 동네 도서관에서는 이미 새 것이 태어나고 있습니다."},
    {"style": "body",    "text": "공공도서관 1,297개, 작은도서관 7,000여 개."},
    {"style": "body",    "text": "이 거대한 인프라가 아직 아무도 온전히 상상하지 못한 잠재력을 품고 있습니다."},
])
add_footer(slide, 3)

print("슬라이드 5: AI/LLM 시대...")
slide = make_two_col_slide(prs, "AI 시대, 지식은 동사로 작동해야 합니다", [
    {"style": "eyebrow",  "text": "LLM 시대의 정보란?"},
    {"style": "heading",  "text": "빠른 답보다 좋은 질문이 필요한 시대"},
    {"style": "body",     "text": "LLM은 정보를 순식간에 생성합니다. 그러나 그것이 '참'인지, '옳은 방향'인지는 시민이 함께 검증해야 합니다."},
    {"style": "divider",  "text": ""},
    {"style": "eyebrow",  "text": "도서관의 역할"},
    {"style": "bullet",   "text": "CI (Collective Intelligence) — 집단지성의 장"},
    {"style": "bullet",   "text": "HI (Human Intelligence) — 인간 고유의 판단력 배양"},
    {"style": "bullet",   "text": "PI (Public Intelligence) — 공공 지성의 공론화"},
    {"style": "body",     "text": "AI의 답을 소비하는 곳이 아니라,\n시민이 질문을 만들고 공론으로 키우는 플랫폼."},
], "20250625_Future Work with AI.png", img_right=True)
add_footer(slide, 4)

print("슬라이드 6: 이용자관...")
slide = make_text_only_slide(prs, "우리는 이용자를 왕처럼 모시지 않습니다", [
    {"style": "eyebrow", "text": "느티나무도서관의 철학"},
    {"style": "quote",   "text": "이용자를 왕처럼 모시지 않겠습니다.\n손님으로 대접하기보다, 함께 만드는 시민으로 초대합니다."},
    {"style": "divider", "text": ""},
    {"style": "body",    "text": "서비스를 소비하는 수동적 이용자가 아니라,"},
    {"style": "body",    "text": "도서관을 공유하고 함께 가꾸는 능동적 시민."},
    {"style": "body",    "text": "그 관계의 전환이 도서관을 민주주의 플랫폼으로 만드는 출발점입니다."},
], bg_rgb=C_NAVY)
y = SH - inch(2.5)
w = inch(2.5)
h = inch(1.7)
add_image_cover(slide, os.path.join(IMGDIR, "이런 우정_동네정원_장연우랑 박승길님.JPG"), inch(1.0), y, w, h)
add_image_cover(slide, os.path.join(IMGDIR, "IMG_2327.JPG"), inch(3.8), y, w, h)
add_image_cover(slide, os.path.join(IMGDIR, "IMG_2328.JPG"), inch(6.6), y, w, h)
add_image_cover(slide, os.path.join(IMGDIR, "느만사.JPG"), inch(9.4), y, w, h)
add_footer(slide, 5)

print("슬라이드 7: 버스킹 아웃리치...")
slide = prs.slides.add_slide(prs.slide_layouts[6])
set_bg_color(slide, C_CREAM)
add_rect(slide, 0, 0, SW, inch(1.1), fill_rgb=C_NAVY)
tx = add_textbox(slide, inch(0.7), inch(0.18), SW - inch(1.4), inch(0.8))
add_para(tx.text_frame, "삶터로 나가는 도서관 — 컬렉션 버스킹", font_name="Noto Sans KR", font_size=28, bold=True, color=C_WHITE)

body = add_textbox(slide, inch(0.5), inch(1.3), inch(5.2), SH - inch(1.5))
add_para(body.text_frame, "아웃리치 프로그램", font_name="Noto Sans KR", font_size=11, bold=True, color=C_GOLD)
add_para(body.text_frame, "책을 들고 거리로, 골목으로", font_name="Noto Serif KR", font_size=22, color=C_NAVY, space_before=6)
add_para(body.text_frame, "5,947명  ·  4,552km", font_name="Noto Sans KR", font_size=32, bold=True, color=C_GOLD, space_before=8)
add_para(body.text_frame, "도서관 문턱을 넘지 못하는 시민에게 먼저 다가갑니다.", font_name="Noto Serif KR", font_size=17, color=C_NAVY, space_before=3)
add_para(body.text_frame, "• 실제 버스킹 현장: 이발소, 꽃집, 골목가게", font_name="Noto Serif KR", font_size=17, color=C_NAVY)
add_para(body.text_frame, "• 사람이 있는 곳이 도서관이 됩니다", font_name="Noto Serif KR", font_size=17, color=C_NAVY)
add_para(body.text_frame, "<머리도 수염도 걱정도 잘라드립니다>", font_name="Noto Sans KR", font_size=22, bold=True, color=C_RED, space_before=24, align=PP_ALIGN.CENTER)

add_image_cover(slide, os.path.join(IMGDIR, "사진_01_버스킹.JPG"), inch(6.2), inch(1.3), inch(3.3), inch(2.7))
add_image_cover(slide, os.path.join(IMGDIR, "버스킹_세상좀바꾸고.jpg"), inch(9.7), inch(1.3), inch(3.3), inch(2.7))
add_image_cover(slide, os.path.join(IMGDIR, "IMG_2332.JPG"), inch(6.2), inch(4.2), inch(3.3), inch(2.7))
add_image_cover(slide, os.path.join(IMGDIR, "deal - 175.jpg"), inch(9.7), inch(4.2), inch(3.3), inch(2.7))
add_footer(slide, 6)

print("슬라이드 8: 마을포럼...")
slide = make_fullbleed_photo_slide(prs, "IMG_2329.JPG", 
    "마을포럼 — 하나의 합의된 결론을 내리지 않습니다", 
    "다름이 공존하는 숙의 공간. 서로의 다름을 듣고, 공존의 방식을 찾는다.")
add_footer(slide, 7)

print("슬라이드 9: 골목히어로...")
slide = make_two_col_slide(prs, "자조모임 — 골목의 히어로들", [
    {"style": "eyebrow",  "text": "자조모임 · 셀프헬프 그룹"},
    {"style": "heading",  "text": "누군가의 '잉여'가 마을의 자원이 됩니다"},
    {"style": "body",     "text": "경로당에서 하루하루를 보내던 어르신이 희곡을 쓰고 무대에 섭니다."},
    {"style": "bullet",   "text": "자폐스펙트럼을 가진 아이 — 자신만의 방식으로 도서관을 안내하는 히어로"},
    {"style": "bullet",   "text": "은둔·고립 청년 — 작은 모임에서 첫 연결을 시작"},
    {"style": "bullet",   "text": "경로당 어르신들 — '시니어살롱 희곡낭독' 골목히어로로 활약"},
    {"style": "body",     "text": "약함이라고 불리던 것들이,\n도서관 안에서 힘이 됩니다."},
], "희곡낭독 골목히어로 경로당_conv.jpg", img_right=False)
add_footer(slide, 8)

print("슬라이드 10: 활동 사진 갤러리...")
slide = make_photo_grid_slide(prs,
    "공간에서 관계로 — 도서관이 살아있는 장면들",
    ["추석잔치.jpg", "이런 우정_동네정원_장연우랑 박승길님.JPG", "책안부_답장_rot.jpg"],
    caption="추석잔치  ·  동네정원  ·  책안부 가방",
    note="사진: 느티나무도서관"
)
add_footer(slide, 9)

print("슬라이드 11: 세계 사례...")
slide = make_two_col_slide(prs, "세계는 이미 변하고 있습니다", [
    {"style": "eyebrow",  "text": "해외 선진 도서관 사례"},
    {"style": "bullet",   "text": "콜롬비아 메데인 도서관공원\n     소외 지역에 배치, 교육·문화·시민권 통합"},
    {"style": "bullet",   "text": "덴마크 Dokk1 (오르후스)\n     도서관 + 시민서비스 + 광장 — 도시의 거실"},
    {"style": "bullet",   "text": "핀란드 Oodi (헬싱키)\n     도서관법에 '능동적 시민권·민주주의·표현의 자유' 명시"},
    {"style": "divider",  "text": ""},
    {"style": "body",     "text": "공간의 디자인이 아니라,\n민주주의의 작동 조건을 디자인합니다."},
], "Medellin.jpg", img_right=True)

add_image_cover(slide, os.path.join(IMGDIR, "oodi top-floor.png"), inch(0.5), inch(5.3), inch(2.8), inch(1.6))
lbl = add_textbox(slide, inch(0.5), inch(6.9), inch(2.8), inch(0.3))
add_para(lbl.text_frame, "핀란드 Oodi", font_name="Noto Sans KR", font_size=11, color=C_NAVY, align=PP_ALIGN.CENTER)

add_image_cover(slide, os.path.join(IMGDIR, "IMG_2333.JPG"), inch(3.6), inch(5.3), inch(2.8), inch(1.6))
lbl2 = add_textbox(slide, inch(3.6), inch(6.9), inch(2.8), inch(0.3))
add_para(lbl2.text_frame, "덴마크 Dokk1", font_name="Noto Sans KR", font_size=11, color=C_NAVY, align=PP_ALIGN.CENTER)
add_footer(slide, 10)

print("슬라이드 12: 법제도 제안...")
slide = make_text_only_slide(prs, "제도적 전환 — 도서관법이 바뀌어야 합니다", [
    {"style": "eyebrow",  "text": "입법·정책 제안"},
    {"style": "heading",  "text": "필요한 것은 더 많은 프로그램이 아닙니다"},
    {"style": "body",     "text": "이 역할을 가능하게 하는 법과 제도입니다."},
    {"style": "divider",  "text": ""},
    {"style": "bullet",   "text": "도서관법 목적 조항에 '민주주의·시민참여·공론장 지원' 명시"},
    {"style": "subbullet","text": "현행: '정보이용·독서·문화·평생학습 시설'  →  한계 분명"},
    {"style": "bullet",   "text": "운영평가 지표에 '시민 자기조직화 지원' 축 신설"},
    {"style": "bullet",   "text": "사서 직무 기준에 '지역사회 관계망 형성·매개' 반영"},
    {"style": "subbullet","text": "책 대출 건수를 세는 사서  →  시민의 연결을 돕는 매개자"},
])
add_footer(slide, 11)

print("슬라이드 13: 세월호 컬렉션...")
slide = make_two_col_slide(prs, "기억이 연대가 되는 도서관", [
    {"style": "eyebrow",  "text": "세월호 컬렉션 · 시민 아카이브"},
    {"style": "heading",  "text": "도서관은 기억을 보존하고 연결합니다"},
    {"style": "body",     "text": "시민들이 책에 남긴 댓글이 또 다른 시민의 댓글을 불렀습니다."},
    {"style": "body",     "text": "위로받던 유가족이 자원봉사자가 되고,\n글로벌 북토크를 여는 주최자가 되었습니다."},
    {"style": "quote",    "text": "한 사람의 일상이 돌아오기 시작한 자리,\n그것이 도서관이었습니다."},
], "세월호컬렉션 대댓글01.jpg", img_right=True)
add_footer(slide, 12)

print("슬라이드 14: 마무리...")
slide = make_closing_slide(prs,
    "식기 전에 건넨 콩죽 한 그릇.\n\n그 작은 환대가\n공공의 연대로 확장되는 기적 —\n이것이 도서관이 민주주의\n플랫폼인 증거입니다.",
    "느티나무도서관 박영숙  ·  국회토론회 발제  2026",
    img_name="콩죽 사람들_conv.jpg"
)
add_footer(slide, 13)

prs.save(OUTPUT)
print(f"\n✅ 완료! → {OUTPUT}")
