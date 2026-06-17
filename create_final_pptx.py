import collections
import collections.abc
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os
import json

# Load slide data from JSON
data_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "slides_data.json")
with open(data_path, "r", encoding="utf-8") as f:
    slides_data = json.load(f)

images_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "images")
prs = Presentation()
prs.slide_width = 12192000
prs.slide_height = 6858000
blank_layout = prs.slide_layouts[6]

for i, data in enumerate(slides_data):
    slide = prs.slides.add_slide(blank_layout)

    if data.get("type") == "title":
        txBox = slide.shapes.add_textbox(
            Pt(50), prs.slide_height // 2 - Pt(100),
            prs.slide_width - Pt(100), Pt(100)
        )
        tf = txBox.text_frame
        p = tf.paragraphs[0]
        p.text = data["title"]
        p.font.name = "Noto Sans KR"
        p.font.size = Pt(44)
        p.font.bold = True
        p.alignment = PP_ALIGN.CENTER

        subBox = slide.shapes.add_textbox(
            Pt(50), prs.slide_height // 2 + Pt(20),
            prs.slide_width - Pt(100), Pt(100)
        )
        sub_tf = subBox.text_frame
        sub_p = sub_tf.paragraphs[0]
        sub_p.text = data["subtitle"]
        sub_p.font.name = "Noto Serif KR"
        sub_p.font.size = Pt(24)
        sub_p.alignment = PP_ALIGN.CENTER
    else:
        txBox = slide.shapes.add_textbox(
            Pt(36), Pt(36), prs.slide_width - Pt(72), Pt(50)
        )
        tf = txBox.text_frame
        p = tf.paragraphs[0]
        p.text = data["title"]
        p.font.name = "Noto Sans KR"
        p.font.size = Pt(32)
        p.font.bold = True

        images = data.get("images", [])
        has_image = len(images) > 0

        content_w = prs.slide_width // 2 - Pt(50) if has_image else prs.slide_width - Pt(72)
        contentBox = slide.shapes.add_textbox(
            Pt(36), Pt(120), content_w, prs.slide_height - Pt(160)
        )
        c_tf = contentBox.text_frame
        c_tf.word_wrap = True

        lines = data["content"].strip().split("\n")
        for j, line in enumerate(lines):
            c_p = c_tf.paragraphs[0] if j == 0 else c_tf.add_paragraph()
            c_p.text = line
            c_p.font.name = "Noto Serif KR"
            c_p.font.size = Pt(20)
            c_p.space_after = Pt(10)

        if has_image:
            left_m = prs.slide_width // 2 + Pt(18)
            avail_w = prs.slide_width // 2 - Pt(54)
            avail_h = prs.slide_height - Pt(160)
            top_m = Pt(120)
            gap = Pt(10)
            img_h = (avail_h - gap * (len(images) - 1)) // len(images)

            for k, img_name in enumerate(images):
                img_path = os.path.join(images_dir, img_name)
                if not os.path.exists(img_path):
                    print(f"  [SKIP] Not found: {img_name}")
                    continue
                try:
                    y = top_m + (img_h + gap) * k
                    pic = slide.shapes.add_picture(img_path, left_m, y, height=img_h)
                    if pic.width > avail_w:
                        slide.shapes._spTree.remove(pic._element)
                        pic = slide.shapes.add_picture(img_path, left_m, y, width=avail_w)
                    print(f"  [OK] Slide {i+1}: {img_name}")
                except Exception as e:
                    print(f"  [FAIL] Slide {i+1}: {img_name} - {e}")

output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "final_output.pptx")
prs.save(output_path)
print(f"\nDone! -> {output_path}")
