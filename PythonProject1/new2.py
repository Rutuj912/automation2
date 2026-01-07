import fitz
import easyocr
import numpy as np
import json
from pywinauto.application import Application
import time
from pywinauto.keyboard import send_keys
import os

# ============================================================================
# CLOSE ANY EXISTING WORD WINDOWS
# ============================================================================
os.system("taskkill /f /im WINWORD.EXE 2>nul")
time.sleep(2)

# ============================================================================
# DEFINE FILES
# ============================================================================
pdf_files = ["sample.pdf", "sample2.pdf", "testimage.png"]
word_names = ["file1", "file2", "file3"]

# ============================================================================
# START WORD ONCE
# ============================================================================
app = Application(backend="uia").start(
    r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"
)
time.sleep(3)

# ============================================================================
# INITIALIZE EASYOCR ONCE
# ============================================================================
reader = easyocr.Reader(['en'])

# ============================================================================
# LOOP FOR 3 FILES
# ============================================================================
for i in range(len(pdf_files)):

    print(f"\n{'=' * 60}")
    print(f"Processing file {i + 1}/3: {pdf_files[i]}")
    print(f"{'=' * 60}")

    pdf_path = pdf_files[i]
    word_filename = word_names[i]

    # OCR PART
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

    ocr_json = {
        "structured_text": lines,
        "formatted_text": formatted_text
    }

    print(formatted_text[:200])

    with open("output.json", "w", encoding="utf-8") as f:
        json.dump(ocr_json, f, indent=4, ensure_ascii=False)

    print("OCR completed")

    # WORD PART
    word_window = app.top_window()

    if i > 0:
        # Create new document for files 2 and 3
        word_window.type_keys("^n")
        time.sleep(3)
        # Clear any selection
        word_window.type_keys("{ESC}")
        time.sleep(1)

    # Make sure document is empty and ready
    word_window.type_keys("^{HOME}")  # Go to start of document
    time.sleep(1)

    formatted_text = ocr_json["formatted_text"]

    for line in formatted_text.split("\n"):
        word_window.type_keys(line, with_spaces=True)
        word_window.type_keys("{ENTER}")

    file_tab = word_window.child_window(title="File Tab", auto_id="FileTabButton", control_type="Button")
    file_tab.click_input()

    save_file = word_window.child_window(title="Save As", control_type="ListItem")
    save_file.click_input()

    this_pc = word_window.child_window(title="This PC", control_type="TabItem")
    this_pc.click_input()

    desktop = word_window.child_window(title="Desktop", control_type="ListItem")
    desktop.click_input()

    time.sleep(2)

    click_threepdfs = word_window.child_window(title="threepdfs", auto_id="0", control_type="ListItem")
    click_threepdfs.click_input()

    open_btn = word_window.child_window(title="Open", auto_id="1", control_type="Button")
    open_btn.click_input()

    time.sleep(1)

    full_path = rf"D:\threepdfs\{word_filename}.docx"
    filename.type_keys(full_path, with_spaces=True)

    save = word_window.child_window(title="Save", auto_id="1", control_type="Button")
    save.click_input()

    time.sleep(2)

    # Close the current document (not Word itself)
    word_window.type_keys("^w")  # Ctrl+W closes current document
    time.sleep(2)

    print(f"File saved: {word_filename}.docx")

# Close Word after all files are done
print("\nAll 3 Word files created! Closing Word...")
word_window = app.top_window()
close = word_window.child_window(title="Close", control_type="Button", found_index=0)
close.click_input()
time.sleep(2)

# ============================================================================
# EMAIL PART
# ============================================================================
outlook_path = r"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE"
app = Application(backend="uia").start(outlook_path)
time.sleep(15)

outlook_window = app.window(title_re=".*Outlook.*")
outlook_window.wait("visible", timeout=30)

new_email_button = outlook_window.child_window(title="New Email", auto_id="NewItem", control_type="Button")
new_email_button.click_input()

email_window = app.window(title_re=".*- Message.*")
email_window.wait("visible", timeout=20)

to_field = email_window.child_window(control_type="Edit", found_index=0)
to_field.set_focus()
to_field.type_keys("dilip@zylitix.ai", with_spaces=True)
to_field.click_input()

subject_field = email_window.child_window(control_type="Edit", found_index=2)
subject_field.set_focus()
subject_field.type_keys("Automation Task – PDF Data Extraction and Email Sharing", with_spaces=True)

message_field = email_window.child_window(control_type="Edit", found_index=3)
message_field.set_focus()
message_field.type_keys(
    "Hello, here is the word file attached of the extracted document from the OCR for pywinauto module automation task",
    with_spaces=True)

# Attach file 1
attachment_field = email_window.child_window(title="Attach File...", auto_id="AttachFileSplit", control_type="MenuItem")
attachment_field.set_focus()
attachment_field.click_input()

browse = email_window.child_window(title="Browse This PC...", control_type="MenuItem")
browse.click_input()

time.sleep(2)

folder = email_window.child_window(title="threepdfs", control_type="TreeItem")
folder.click_input()

open_btn = email_window.child_window(title="Open", auto_id="1", control_type="Button")
open_btn.click_input()

time.sleep(1)

test1 = email_window.child_window(title="file1", auto_id="0", control_type="ListItem")
test1.click_input()

insert = email_window.child_window(title="Insert", auto_id="1", control_type="Button")
insert.click_input()

time.sleep(2)

# Attach file 2
attachfile = email_window.child_window(title="Attach File...", auto_id="AttachFileSplit", control_type="MenuItem")
attachfile.click_input()

browse = email_window.child_window(title="Browse This PC...", control_type="MenuItem")
browse.click_input()

time.sleep(2)

folder = email_window.child_window(title="threepdfs", control_type="TreeItem")
folder.click_input()

open_btn = email_window.child_window(title="Open", auto_id="1", control_type="Button")
open_btn.click_input()

time.sleep(1)

test2 = email_window.child_window(title="file2", auto_id="1", control_type="ListItem")
test2.click_input()

insert = email_window.child_window(title="Insert", auto_id="1", control_type="Button")
insert.click_input()

time.sleep(2)

# Attach file 3
attachfile = email_window.child_window(title="Attach File...", auto_id="AttachFileSplit", control_type="MenuItem")
attachfile.click_input()

browse = email_window.child_window(title="Browse This PC...", control_type="MenuItem")
browse.click_input()

time.sleep(2)

folder = email_window.child_window(title="threepdfs", control_type="TreeItem")
folder.click_input()

open_btn = email_window.child_window(title="Open", auto_id="1", control_type="Button")
open_btn.click_input()

time.sleep(1)

test3 = email_window.child_window(title="file3", auto_id="2", control_type="ListItem")
test3.click_input()

insert = email_window.child_window(title="Insert", auto_id="1", control_type="Button")
insert.click_input()

time.sleep(2)


email_window.set_focus()


send_keys("^({ENTER})")   # Ctrl+Enter

time.sleep(5)

print("\nEmail sent successfully!")
print("=" * 60)
print("AUTOMATION COMPLETED!")
print("=" * 60)

