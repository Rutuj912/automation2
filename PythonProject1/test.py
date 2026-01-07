import fitz
import easyocr
import numpy as np
import json
import os
import time
from pywinauto.application import Application
from pywinauto.keyboard import send_keys

os.system("taskkill /f /im WINWORD.EXE 2>nul")
time.sleep(2)


save_dir = r"C:\threepdfs"
os.makedirs(save_dir, exist_ok=True)

pdf_files = ["sample.pdf"]
word_names = ["file1",]

app = Application(backend="uia").start(
    r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"
)
time.sleep(3)


reader = easyocr.Reader(['en'])


for i, pdf_path in enumerate(pdf_files):
    print(f"\n{'=' * 60}")
    print(f"Processing file {i+1}/{len(pdf_files)}: {pdf_path}")
    print(f"{'=' * 60}")

    word_filename = word_names[i]

    # ---------------- OCR PART ----------------
    pdf_doc = fitz.open(pdf_path)
    lines = []

    for page_num in range(len(pdf_doc)):
        page = pdf_doc[page_num]
        pix = page.get_pixmap(dpi=300)
        img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)

        results = reader.readtext(img, detail=1)

        current_line = ""
        prev_y = None
        for bbox, text, conf in results:
            y = bbox[0][1]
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
    ocr_json = {"structured_text": lines, "formatted_text": formatted_text}

    print("OCR preview:", formatted_text[:200])
    with open("output.json", "w", encoding="utf-8") as f:
        json.dump(ocr_json, f, indent=4, ensure_ascii=False)
    print("OCR completed")

    # ---------------- WORD PART ----------------
    word_window = app.top_window()
    word_window.set_focus()

    if i > 0:

        send_keys("^n")
        time.sleep(2)


    send_keys("^a{DEL}")
    time.sleep(1)


    for line in formatted_text.split("\n"):
        send_keys(line)
        send_keys("{ENTER}")


    send_keys("{F12}")
    time.sleep(2)

    full_path = rf"{save_dir}\{word_filename}.docx"
    send_keys(full_path)
    time.sleep(1)
    send_keys("{ENTER}")
    time.sleep(2)


    send_keys("^w")
    time.sleep(2)

    print(f"File saved: {full_path}")

# ============================================================================
# CLOSE WORD AFTER ALL FILES
# ============================================================================
app.kill()
print("\nAll Word files created and saved to D:\\threepdfs")



outlook_path = r"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE"
app = Application(backend="uia").start(outlook_path)
time.sleep(15)

outlook_window = app.window(title_re=".*Outlook.*")
outlook_window.wait("visible", timeout=30)

# New email
new_email_button = outlook_window.child_window(title="New Email", auto_id="NewItem", control_type="Button")
new_email_button.click_input()

email_window = app.window(title_re=".*- Message.*")
email_window.wait("visible", timeout=20)

# Fill fields
to_field = email_window.child_window(control_type="Edit", found_index=0)
to_field.set_focus()
to_field.type_keys("rutuj912@gmail.com", with_spaces=True)

subject_field = email_window.child_window(control_type="Edit", found_index=2)
subject_field.set_focus()
subject_field.type_keys("Automation Task – PDF Data Extraction and Email Sharing", with_spaces=True)

message_field = email_window.child_window(control_type="Edit", found_index=3)
message_field.set_focus()
message_field.type_keys(
    "Hello, here is the Word file attached of the extracted document from the OCR automation task.",
    with_spaces=True
)

# Attach file using full path
attachment_button = email_window.child_window(title="Attach File...", auto_id="AttachFileSplit", control_type="MenuItem")
attachment_button.click_input()

browse_pc = email_window.child_window(title="Browse This PC...", control_type="MenuItem")
browse_pc.click_input()
time.sleep(2)

# Instead of clicking folders, just type the full path
full_path = r"C:\threepdfs\file1.docx"   # change to file2.docx, file3.docx in your loop
send_keys(full_path)
time.sleep(1)
send_keys("^({ENTER})")
time.sleep(2)

print(f"Attached file: {full_path}")

