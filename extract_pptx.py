import json
from pptx import Presentation

prs = Presentation('민주주의플랫폼_국회토론_박영숙.pptx')
slides_info = []

for i, slide in enumerate(prs.slides):
    slide_text = []
    for shape in slide.shapes:
        if hasattr(shape, "text") and shape.text.strip():
            slide_text.append(shape.text.strip())
    slides_info.append({
        "slide_number": i + 1,
        "text": slide_text
    })

with open("extracted_modified_pptx.json", "w", encoding="utf-8") as f:
    json.dump(slides_info, f, ensure_ascii=False, indent=2)
