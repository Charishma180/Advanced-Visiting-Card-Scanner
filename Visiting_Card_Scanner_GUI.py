import os, re, csv, subprocess
from datetime import datetime
from tkinter import *
from tkinter import filedialog, messagebox
from PIL import Image, ImageTk
import pytesseract
import pandas as pd
from reportlab.pdfgen import canvas

pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

DATA_FOLDER = "Database"
EXCEL_FILE = os.path.join(DATA_FOLDER, "visiting_cards.xlsx")
CSV_FILE = os.path.join(DATA_FOLDER, "visiting_cards.csv")
os.makedirs(DATA_FOLDER, exist_ok=True)

selected_image = ""
raw_text = ""
details = {}
preview_img = None

def extract_details(text):
    email = re.findall(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", text)
    phone = re.findall(r"\+?\d[\d\s-]{8,}\d", text)
    website = re.findall(r"(?:https?://)?(?:www\.)?[A-Za-z0-9.-]+\.(?:com|in|org|net|co)", text)
    lines = [line.strip() for line in text.split("\n") if line.strip()]

    return {
        "Name": lines[0] if len(lines) > 0 else "",
        "Company": lines[1] if len(lines) > 1 else "",
        "Title": lines[2] if len(lines) > 2 else "",
        "Email": email[0] if email else "",
        "Phone": phone[0] if phone else "",
        "Website": website[0] if website else "",
        "Address": " ".join(lines[3:]) if len(lines) > 3 else "",
        "RawText": text.replace("\n", "\\n"),
        "ScannedDate": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    }

def save_excel_auto():
    df_new = pd.DataFrame([details])
    if os.path.exists(EXCEL_FILE):
        df_old = pd.read_excel(EXCEL_FILE)
        df = pd.concat([df_old, df_new], ignore_index=True)
    else:
        df = df_new
    df.to_excel(EXCEL_FILE, index=False)

def show_image(path):
    global preview_img

    img = Image.open(path)
    img.thumbnail((650, 245), Image.LANCZOS)

    preview_img = ImageTk.PhotoImage(img)
    image_canvas.delete("all")

    x = (700 - preview_img.width()) // 2
    y = (260 - preview_img.height()) // 2

    image_canvas.create_rectangle(0, 0, 700, 260, fill="white", outline="")
    image_canvas.create_image(x, y, anchor=NW, image=preview_img)

def upload_card():
    global selected_image

    selected_image = filedialog.askopenfilename(
        title="Select Visiting Card Image",
        filetypes=[
            ("Image Files", "*.jpg *.jpeg *.png *.bmp *.tiff *.tif *.webp"),
            ("All Files", "*.*")
        ]
    )

    if not selected_image:
        return

    show_image(selected_image)
    output_box.delete(1.0, END)
    output_box.insert(END, "Image uploaded successfully.\nNow click Scan Card.")
    status_var.set("Image uploaded ✅")

def scan_card():
    global raw_text, details

    if not selected_image:
        messagebox.showwarning("Upload Required", "Please upload a card first.")
        return

    raw_text = pytesseract.image_to_string(Image.open(selected_image))
    details = extract_details(raw_text)

    save_excel_auto()
    generate_csv_data()

    status_var.set("Scanned + Excel saved ✅")
    messagebox.showinfo("Success", "Scanned successfully.\nExcel updated automatically.")

def display_details():
    if not details:
        messagebox.showwarning("Scan Required", "Please scan card first.")
        return

    output_box.delete(1.0, END)
    for k, v in details.items():
        output_box.insert(END, f"{k}: {v}\n")

def generate_csv_data():
    if not details:
        messagebox.showwarning("Scan Required", "Please scan card first.")
        return

    output_box.delete(1.0, END)
    output_box.insert(END, ",".join(details.keys()) + "\n")
    output_box.insert(END, ",".join([f'"{v}"' for v in details.values()]) + "\n\n")
    output_box.insert(END, raw_text)

def save_excel():
    if not details:
        messagebox.showwarning("Scan Required", "Please scan card first.")
        return

    save_excel_auto()
    messagebox.showinfo("Excel Saved", f"Saved here:\n{os.path.abspath(EXCEL_FILE)}")
    subprocess.Popen(f'explorer /select,"{os.path.abspath(EXCEL_FILE)}"')

def export_csv():
    if not details:
        messagebox.showwarning("Scan Required", "Please scan card first.")
        return

    file_exists = os.path.exists(CSV_FILE)

    with open(CSV_FILE, "a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=details.keys())
        if not file_exists:
            writer.writeheader()
        writer.writerow(details)

    messagebox.showinfo("CSV Exported", f"Saved here:\n{os.path.abspath(CSV_FILE)}")
    subprocess.Popen(f'explorer /select,"{os.path.abspath(CSV_FILE)}"')

def export_pdf():
    if not details:
        messagebox.showwarning("Scan Required", "Please scan card first.")
        return

    pdf_path = os.path.join(DATA_FOLDER, "visiting_card_details.pdf")

    c = canvas.Canvas(pdf_path)
    c.setFont("Helvetica-Bold", 18)
    c.drawString(80, 800, "Visiting Card Details")

    y = 760
    c.setFont("Helvetica", 11)

    for k, v in details.items():
        c.drawString(70, y, f"{k}: {str(v)[:100]}")
        y -= 24

    c.save()

    messagebox.showinfo("PDF Exported", f"Saved here:\n{os.path.abspath(pdf_path)}")
    subprocess.Popen(f'explorer /select,"{os.path.abspath(pdf_path)}"')

def open_folder():
    subprocess.Popen(f'explorer "{os.path.abspath(DATA_FOLDER)}"')

def make_button(parent, text, color, command):
    return Button(
        parent,
        text=text,
        command=command,
        bg=color,
        fg="white",
        font=("Segoe UI", 10, "bold"),
        relief=FLAT,
        width=20,
        height=1,
        pady=5,
        cursor="hand2"
    )

root = Tk()
root.title("Visiting Card Scanner")
root.geometry("1180x760")
root.state("zoomed")
root.config(bg="#f5f8ff")

menu = Menu(root)
file_menu = Menu(menu, tearoff=0)
file_menu.add_command(label="Open Data Folder", command=open_folder)
file_menu.add_command(label="Exit", command=root.destroy)
menu.add_cascade(label="File", menu=file_menu)

help_menu = Menu(menu, tearoff=0)
help_menu.add_command(
    label="About",
    command=lambda: messagebox.showinfo("About", "Visiting Card Scanner using Python OCR")
)
menu.add_cascade(label="Help", menu=help_menu)
root.config(menu=menu)

header = Frame(root, bg="#ffd0ad")
header.pack(fill=X)

Label(
    header,
    text="Visiting Card Scanner",
    font=("Segoe UI", 30, "bold"),
    bg="#ffd0ad",
    fg="#7c2d12"
).pack(pady=(10, 0))

Label(
    header,
    text="Upload, scan, display, save, and export card details",
    font=("Segoe UI", 12, "italic"),
    bg="#ffd0ad",
    fg="#111827"
).pack(pady=(0, 8))

top_frame = Frame(root, bg="#f5f8ff")
top_frame.pack(fill=X, expand=False, padx=12, pady=10)

left_frame = Frame(top_frame, bg="white", bd=1, relief=SOLID, width=230, height=360)
left_frame.pack(side=LEFT, fill=Y, padx=(0, 10))
left_frame.pack_propagate(False)

make_button(left_frame, "Upload Card", "#ff5b00", upload_card).pack(pady=(10, 3))
make_button(left_frame, "Scan Card", "#0078d7", scan_card).pack(pady=3)
make_button(left_frame, "Display Details", "#00a000", display_details).pack(pady=3)
make_button(left_frame, "Generate CSV Data", "#f6b800", generate_csv_data).pack(pady=3)
make_button(left_frame, "Save/Update Excel", "#00a6a6", save_excel).pack(pady=3)
make_button(left_frame, "Export CSV", "#8a2be2", export_csv).pack(pady=3)
make_button(left_frame, "Export PDF", "#ff1f1f", export_pdf).pack(pady=3)
make_button(left_frame, "Open Data Folder", "#777777", open_folder).pack(pady=3)

status_var = StringVar(value="Ready")
Label(
    left_frame,
    textvariable=status_var,
    bg="white",
    fg="green",
    font=("Segoe UI", 9, "bold"),
    wraplength=190
).pack(pady=3)

preview_frame = Frame(top_frame, bg="white", bd=1, relief=SOLID)
preview_frame.pack(side=LEFT, fill=BOTH, expand=True)

Label(
    preview_frame,
    text="Selected Image Preview",
    font=("Segoe UI", 13, "bold"),
    bg="white",
    fg="#00005c"
).pack(pady=6)

image_canvas = Canvas(
    preview_frame,
    width=700,
    height=260,
    bg="white",
    highlightthickness=1
)
image_canvas.pack(pady=5)
image_canvas.create_text(
    350,
    130,
    text="No image selected",
    fill="gray",
    font=("Segoe UI", 12, "italic")
)

output_frame = Frame(root, bg="white", bd=1, relief=SOLID)
output_frame.pack(fill=BOTH, expand=True, padx=12, pady=(0, 10))

Label(
    output_frame,
    text="Output / CSV Preview",
    font=("Segoe UI", 13, "bold"),
    bg="white",
    fg="#00005c"
).pack(anchor=W, padx=10, pady=(8, 0))

text_area_frame = Frame(output_frame, bg="white")
text_area_frame.pack(fill=BOTH, expand=True, padx=10, pady=8)

v_scroll = Scrollbar(text_area_frame, orient=VERTICAL)
v_scroll.pack(side=RIGHT, fill=Y)

h_scroll = Scrollbar(text_area_frame, orient=HORIZONTAL)
h_scroll.pack(side=BOTTOM, fill=X)

output_box = Text(
    text_area_frame,
    font=("Consolas", 10),
    bg="white",
    fg="black",
    wrap=NONE,
    yscrollcommand=v_scroll.set,
    xscrollcommand=h_scroll.set
)
output_box.pack(side=LEFT, fill=BOTH, expand=True)

v_scroll.config(command=output_box.yview)
h_scroll.config(command=output_box.xview)

output_box.insert(END, "Output / CSV Preview will appear here...")

root.mainloop()