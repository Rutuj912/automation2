import fitz
import easyocr
import numpy as np
import json

pdf_path = "sample2.pdf"
reader = easyocr.Reader(['en'])

pdf_doc = fitz.open(pdf_path)
lines = []

for page_num in range(len(pdf_doc)):
    page = pdf_doc[page_num]
    pix = page.get_pixmap(dpi=300)

    img = np.frombuffer(
        pix.samples,
        dtype=np.uint8
    ).reshape(pix.height, pix.width, pix.n)

    results = reader.readtext(img, detail=1)

    current_line = ""
    prev_y = None

    for bbox, text, conf in results:
        y = bbox[0][1]  # Y coordinate

        if prev_y is None:
            current_line = text
        elif abs(y - prev_y) < 15:
            current_line += " " + text
        else:
            lines.append(current_line)
            current_line = text

        prev_y = y

    if current_line:
        lines.append(current_line)

formatted_text = "\n".join(lines)

ocr_json = {
    "structured_text": lines,
    "formatted_text": formatted_text
}

print(formatted_text)

with open("output.json", "w", encoding="utf-8") as f:
    json.dump(ocr_json, f, indent=4, ensure_ascii=False)

print("\nOCR saved to output.json")
