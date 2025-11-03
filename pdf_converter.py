import fitz
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from PIL import Image, ImageTk
import io
import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import subprocess
import platform

# ---------------- PDF to Word Function ----------------
def pdf_to_word_pro(pdf_path, word_path, image_max_width=5, progress_callback=None):
    if not os.path.exists(pdf_path):
        messagebox.showerror("Error", f"PDF not found: {pdf_path}")
        return False

    doc = Document()
    try:
        pdf = fitz.open(pdf_path)
    except Exception as e:
        messagebox.showerror("Error", f"Unable to open PDF: {e}")
        return False

    total_pages = len(pdf)
    for page_num in range(total_pages):
        page = pdf.load_page(page_num)
        blocks = page.get_text("dict")["blocks"]

        doc.add_heading(f"Page {page_num + 1}", level=1)

        # Text extraction
        for block in blocks:
            if "lines" in block:
                for line in block["lines"]:
                    paragraph = doc.add_paragraph()
                    for span in line["spans"]:
                        run = paragraph.add_run(span["text"])
                        run.font.size = Pt(span.get("size", 12))
                        flags = span.get("flags", 0)
                        run.bold = flags & 2 != 0
                        run.italic = flags & 1 != 0
                    paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT

        # Images
        images = page.get_images(full=True)
        for img_index, img in enumerate(images):
            xref = img[0]
            base_image = pdf.extract_image(xref)
            image_bytes = base_image["image"]
            image_ext = base_image["ext"]
            image = Image.open(io.BytesIO(image_bytes))
            width_inch = min(image_max_width, image.width / 96)
            temp_img_path = f"temp_image_{page_num+1}_{img_index+1}.{image_ext}"
            image.save(temp_img_path)
            doc.add_picture(temp_img_path, width=Inches(width_inch))
            os.remove(temp_img_path)

        if page_num < total_pages - 1:
            doc.add_page_break()

        if progress_callback:
            progress_callback(page_num + 1, total_pages)

    try:
        doc.save(word_path)
    except Exception as e:
        messagebox.showerror("Error", f"Failed to save Word file: {e}")
        return False

    pdf.close()
    messagebox.showinfo("Success", f"PDF converted successfully!\nSaved as:\n{word_path}")
    return True

# ---------------- Extract Images Function ----------------
def extract_images_from_pdf():
    pdf_path = pdf_path_var.get()
    if not pdf_path:
        messagebox.showwarning("Warning", "Please select a PDF file first.")
        return
    
    if not os.path.exists(pdf_path):
        messagebox.showerror("Error", "Selected PDF file not found.")
        return
    
    # Ask for output folder
    output_folder = filedialog.askdirectory(title="Select folder to save images")
    if not output_folder:
        return
    
    try:
        pdf = fitz.open(pdf_path)
    except Exception as e:
        messagebox.showerror("Error", f"Unable to open PDF: {e}")
        return
    
    # Create subfolder for images
    pdf_name = os.path.splitext(os.path.basename(pdf_path))[0]
    images_folder = os.path.join(output_folder, f"{pdf_name}_images")
    os.makedirs(images_folder, exist_ok=True)
    
    image_count = 0
    
    for page_num in range(len(pdf)):
        page = pdf.load_page(page_num)
        images = page.get_images(full=True)
        
        for img_index, img in enumerate(images):
            xref = img[0]
            try:
                base_image = pdf.extract_image(xref)
                image_bytes = base_image["image"]
                image_ext = base_image["ext"]
                
                image_filename = f"page_{page_num+1}_img_{img_index+1}.{image_ext}"
                image_path = os.path.join(images_folder, image_filename)
                
                with open(image_path, "wb") as img_file:
                    img_file.write(image_bytes)
                
                image_count += 1
            except Exception as e:
                print(f"Error extracting image: {e}")
                continue
    
    pdf.close()
    
    if image_count > 0:
        messagebox.showinfo("Success", f"Extracted {image_count} images!\nSaved to:\n{images_folder}")
        # Open folder
        if platform.system() == "Windows":
            os.startfile(images_folder)
        elif platform.system() == "Darwin":  # macOS
            subprocess.Popen(["open", images_folder])
        else:  # Linux
            subprocess.Popen(["xdg-open", images_folder])
    else:
        messagebox.showinfo("Info", "No images found in the PDF.")

# ---------------- Preview Functions ----------------
def show_pdf_preview():
    pdf_path = pdf_path_var.get()
    if not pdf_path:
        messagebox.showwarning("Warning", "Please select a PDF file first.")
        return
    
    if not os.path.exists(pdf_path):
        messagebox.showerror("Error", "Selected PDF file not found.")
        return
    
    try:
        pdf = fitz.open(pdf_path)
    except Exception as e:
        messagebox.showerror("Error", f"Unable to open PDF: {e}")
        return
    
    # Create preview window
    preview_window = tk.Toplevel(root)
    preview_window.title("PDF Preview")
    preview_window.geometry("900x700")
    preview_window.configure(bg="#ecf0f1")
    
    # Header
    header = tk.Frame(preview_window, bg="#2c3e50", height=60)
    header.pack(fill="x")
    
    title = tk.Label(
        header,
        text=f"📄 PDF Preview: {os.path.basename(pdf_path)}",
        font=("Segoe UI", 14, "bold"),
        bg="#2c3e50",
        fg="white"
    )
    title.pack(pady=15)
    
    info_label = tk.Label(
        preview_window,
        text=f"Total Pages: {len(pdf)}",
        font=("Segoe UI", 10, "bold"),
        bg="#ecf0f1",
        fg="#34495e"
    )
    info_label.pack(pady=10)
    
    # Create scrollable frame
    canvas = tk.Canvas(preview_window, bg="#ecf0f1", highlightthickness=0)
    scrollbar = ttk.Scrollbar(preview_window, orient="vertical", command=canvas.yview)
    scrollable_frame = tk.Frame(canvas, bg="#ecf0f1")
    
    scrollable_frame.bind(
        "<Configure>",
        lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
    )
    
    canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
    canvas.configure(yscrollcommand=scrollbar.set)
    
    # Load and display thumbnails
    max_display = min(10, len(pdf))
    
    for page_num in range(max_display):
        page = pdf.load_page(page_num)
        
        # Render page to image
        pix = page.get_pixmap(matrix=fitz.Matrix(0.5, 0.5))
        img_data = pix.tobytes("png")
        img = Image.open(io.BytesIO(img_data))
        
        # Resize for display
        img.thumbnail((700, 900), Image.Resampling.LANCZOS)
        photo = ImageTk.PhotoImage(img)
        
        # Page frame
        page_frame = tk.Frame(scrollable_frame, bg="white", relief="solid", bd=1)
        page_frame.pack(pady=10, padx=20, fill="x")
        
        page_label = tk.Label(
            page_frame,
            text=f"Page {page_num + 1}",
            font=("Segoe UI", 10, "bold"),
            bg="white",
            fg="#2c3e50"
        )
        page_label.pack(pady=5)
        
        img_label = tk.Label(page_frame, image=photo, bg="white")
        img_label.image = photo
        img_label.pack(pady=5)
    
    if len(pdf) > max_display:
        more_label = tk.Label(
            scrollable_frame,
            text=f"... and {len(pdf) - max_display} more pages",
            font=("Segoe UI", 10, "italic"),
            bg="#ecf0f1",
            fg="#7f8c8d"
        )
        more_label.pack(pady=20)
    
    canvas.pack(side="left", fill="both", expand=True, padx=10, pady=10)
    scrollbar.pack(side="right", fill="y", pady=10)
    
    # Close button
    close_btn = tk.Button(
        preview_window,
        text="Close Preview",
        command=preview_window.destroy,
        font=("Segoe UI", 11, "bold"),
        bg="#e74c3c",
        fg="white",
        activebackground="#c0392b",
        activeforeground="white",
        relief="flat",
        cursor="hand2",
        padx=20,
        pady=10
    )
    close_btn.pack(pady=10)
    
    pdf.close()
    
    # Enable mouse wheel scrolling
    def on_mousewheel(event):
        canvas.yview_scroll(int(-1*(event.delta/120)), "units")
    
    canvas.bind_all("<MouseWheel>", on_mousewheel)
    preview_window.protocol("WM_DELETE_WINDOW", lambda: [canvas.unbind_all("<MouseWheel>"), preview_window.destroy()])

def show_word_preview():
    output_folder = output_path_var.get()
    pdf_path = pdf_path_var.get()
    
    if not pdf_path:
        messagebox.showwarning("Warning", "Please select a PDF file first.")
        return
    
    if not output_folder:
        messagebox.showwarning("Warning", "Please select an output folder first.")
        return
    
    # Create temporary word file for preview
    filename = os.path.splitext(os.path.basename(pdf_path))[0] + "_preview.docx"
    word_path = os.path.join(output_folder, filename)
    
    # Show converting message
    preview_word_btn.config(state="disabled")
    status_label.config(text="Generating Word preview...", fg="#9b59b6")
    root.update_idletasks()
    
    # Convert to Word
    success = pdf_to_word_pro(pdf_path, word_path, progress_callback=None)
    
    if success:
        # Open the Word document
        try:
            if platform.system() == "Windows":
                os.startfile(word_path)
            elif platform.system() == "Darwin":  # macOS
                subprocess.Popen(["open", word_path])
            else:  # Linux
                subprocess.Popen(["xdg-open", word_path])
            
            messagebox.showinfo("Preview", f"Word preview opened!\nFile saved as:\n{word_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Unable to open Word file: {e}")
    
    preview_word_btn.config(state="normal")
    status_label.config(text="Ready to convert", fg="#7f8c8d")

# ---------------- Drag and Drop Functions ----------------
def on_drop(event):
    # Get dropped file path
    file_path = event.data
    
    # Clean up the path (remove curly braces if present)
    if file_path.startswith('{') and file_path.endswith('}'):
        file_path = file_path[1:-1]
    
    # Check if it's a PDF file
    if file_path.lower().endswith('.pdf'):
        pdf_path_var.set(file_path)
        status_label.config(text="PDF file loaded via drag & drop!", fg="#27ae60")
    else:
        messagebox.showwarning("Invalid File", "Please drop a PDF file only.")
        status_label.config(text="Invalid file type. Please use PDF files.", fg="#e74c3c")

def on_drag_enter(event):
    pdf_input_frame.config(bg="#d5f4e6", relief="solid", bd=2)

def on_drag_leave(event):
    pdf_input_frame.config(bg="#ffffff", relief="flat", bd=0)

# ---------------- GUI Functions ----------------
def browse_pdf():
    path = filedialog.askopenfilename(filetypes=[("PDF Files", "*.pdf")])
    if path:
        pdf_path_var.set(path)
        status_label.config(text="PDF file selected!", fg="#27ae60")

def browse_output():
    folder = filedialog.askdirectory()
    if folder:
        output_path_var.set(folder)

def clear_fields():
    pdf_path_var.set("")
    output_path_var.set("")
    progress_var.set(0)
    status_label.config(text="Ready to convert", fg="#7f8c8d")

def start_conversion():
    pdf_path = pdf_path_var.get()
    output_folder = output_path_var.get()
    if not pdf_path or not output_folder:
        messagebox.showwarning("Warning", "Please select both PDF and output folder.")
        return

    filename = os.path.splitext(os.path.basename(pdf_path))[0] + "_converted.docx"
    word_path = os.path.join(output_folder, filename)

    convert_btn.config(state="disabled")
    clear_btn.config(state="disabled")
    preview_pdf_btn.config(state="disabled")
    preview_word_btn.config(state="disabled")
    extract_images_btn.config(state="disabled")
    progress_var.set(0)
    status_label.config(text="Converting...", fg="#3498db")
    root.update_idletasks()

    def update_progress(current, total):
        progress_var.set(int((current / total) * 100))
        status_label.config(text=f"Processing page {current} of {total}...", fg="#3498db")
        root.update_idletasks()

    pdf_to_word_pro(pdf_path, word_path, progress_callback=update_progress)
    convert_btn.config(state="normal")
    clear_btn.config(state="normal")
    preview_pdf_btn.config(state="normal")
    preview_word_btn.config(state="normal")
    extract_images_btn.config(state="normal")
    status_label.config(text="Conversion complete!", fg="#27ae60")

# ---------------- Splash Screen / Loader ----------------
def show_splash_screen():
    splash = tk.Tk()
    splash.title("Loading...")
    splash.overrideredirect(True)  # Remove window decorations
    
    # Splash screen dimensions
    splash_width = 500
    splash_height = 350
    
    # Center splash screen
    screen_width = splash.winfo_screenwidth()
    screen_height = splash.winfo_screenheight()
    x = (screen_width - splash_width) // 2
    y = (screen_height - splash_height) // 2
    splash.geometry(f"{splash_width}x{splash_height}+{x}+{y}")
    
    # Main frame with gradient-like effect
    main_frame = tk.Frame(splash, bg="#2c3e50", relief="flat", bd=0)
    main_frame.pack(fill="both", expand=True)
    
    # Inner content frame
    content_frame = tk.Frame(main_frame, bg="#ecf0f1", relief="flat", bd=0)
    content_frame.place(relx=0.5, rely=0.5, anchor="center", width=460, height=310)
    
    # Logo/Icon area (you can replace with actual image)
    icon_label = tk.Label(
        content_frame,
        text="📄",
        font=("Segoe UI", 80),
        bg="#ecf0f1",
        fg="#2c3e50"
    )
    icon_label.pack(pady=(30, 10))
    
    # App name
    title_label = tk.Label(
        content_frame,
        text="PDF to Word Converter Pro",
        font=("Segoe UI", 18, "bold"),
        bg="#ecf0f1",
        fg="#2c3e50"
    )
    title_label.pack(pady=(0, 5))
    
    # Version
    version_label = tk.Label(
        content_frame,
        text="Version 1.0",
        font=("Segoe UI", 10),
        bg="#ecf0f1",
        fg="#7f8c8d"
    )
    version_label.pack(pady=(0, 20))
    
    # Loading text
    loading_label = tk.Label(
        content_frame,
        text="Loading application...",
        font=("Segoe UI", 10),
        bg="#ecf0f1",
        fg="#34495e"
    )
    loading_label.pack(pady=(10, 10))
    
    # Progress bar
    progress_style = ttk.Style()
    progress_style.theme_use('clam')
    progress_style.configure(
        "Splash.Horizontal.TProgressbar",
        troughcolor='#bdc3c7',
        background='#3498db',
        bordercolor='#ecf0f1',
        lightcolor='#3498db',
        darkcolor='#3498db',
        thickness=8
    )
    
    progress = ttk.Progressbar(
        content_frame,
        style="Splash.Horizontal.TProgressbar",
        length=400,
        mode='indeterminate'
    )
    progress.pack(pady=(0, 20))
    progress.start(10)
    
    # Copyright
    copyright_label = tk.Label(
        content_frame,
        text="© 2024 PDF Converter Pro",
        font=("Segoe UI", 8),
        bg="#ecf0f1",
        fg="#95a5a6"
    )
    copyright_label.pack(side="bottom", pady=(0, 10))
    
    splash.update()
    
    return splash

# Show splash screen
splash_screen = show_splash_screen()

# Simulate loading time (you can adjust this)
import time
time.sleep(2)  # Show splash for 2 seconds

# Close splash screen
splash_screen.destroy()

# ---------------- Tkinter GUI ----------------
# Try to use TkinterDnD for drag & drop support
try:
    from tkinterdnd2 import TkinterDnD
    root = TkinterDnD.Tk()
except ImportError:
    # Fallback to regular Tk if tkinterdnd2 not installed
    root = tk.Tk()

root.title("PDF to Word Converter Pro")

# Set custom icon (if icon file exists)
try:
    root.iconbitmap("app_icon.ico")  # For Windows
except:
    pass  # If icon file not found, use default icon

# Get screen dimensions
screen_width = root.winfo_screenwidth()
screen_height = root.winfo_screenheight()

# Set window dimensions
window_width = 750
window_height = 680

# Calculate position to center the window
x_position = (screen_width - window_width) // 2
y_position = (screen_height - window_height) // 2

# Set geometry with centered position
root.geometry(f"{window_width}x{window_height}+{x_position}+{y_position}")
root.resizable(False, False)

root.configure(bg="#2c3e50")

pdf_path_var = tk.StringVar()
output_path_var = tk.StringVar()
progress_var = tk.IntVar()

# Main container with padding
main_container = tk.Frame(root, bg="#ecf0f1", padx=30, pady=25)
main_container.pack(fill="both", expand=True, padx=15, pady=15)

# Header
header_frame = tk.Frame(main_container, bg="#ecf0f1")
header_frame.pack(fill="x", pady=(0, 20))

title_label = tk.Label(
    header_frame, 
    text="📄 PDF to Word Converter Pro",
    font=("Segoe UI", 20, "bold"),
    bg="#ecf0f1",
    fg="#2c3e50"
)
title_label.pack()

subtitle_label = tk.Label(
    header_frame,
    text="Convert, Preview & Extract - All in One Tool",
    font=("Segoe UI", 10),
    bg="#ecf0f1",
    fg="#7f8c8d"
)
subtitle_label.pack()

# Separator line
separator1 = tk.Frame(main_container, height=2, bg="#bdc3c7")
separator1.pack(fill="x", pady=(0, 20))

# PDF Selection Section
pdf_section = tk.Frame(main_container, bg="#ecf0f1")
pdf_section.pack(fill="x", pady=(0, 15))

pdf_label = tk.Label(
    pdf_section,
    text="📂 Select PDF File (or Drag & Drop here)",
    font=("Segoe UI", 11, "bold"),
    bg="#ecf0f1",
    fg="#34495e",
    anchor="w"
)
pdf_label.pack(fill="x", pady=(0, 8))

pdf_input_frame = tk.Frame(pdf_section, bg="#ffffff", relief="flat", bd=0)
pdf_input_frame.pack(fill="x")

pdf_entry = tk.Entry(
    pdf_input_frame,
    textvariable=pdf_path_var,
    font=("Segoe UI", 10),
    bg="#ffffff",
    fg="#2c3e50",
    relief="flat",
    bd=0
)
pdf_entry.pack(side="left", fill="x", expand=True, padx=10, pady=10)

pdf_browse_btn = tk.Button(
    pdf_input_frame,
    text="Browse",
    command=browse_pdf,
    font=("Segoe UI", 10, "bold"),
    bg="#3498db",
    fg="white",
    activebackground="#2980b9",
    activeforeground="white",
    relief="flat",
    cursor="hand2",
    padx=20,
    pady=8
)
pdf_browse_btn.pack(side="right", padx=10, pady=5)

# Enable drag and drop on PDF input frame
try:
    from tkinterdnd2 import DND_FILES
    pdf_input_frame.drop_target_register(DND_FILES)
    pdf_input_frame.dnd_bind('<<Drop>>', on_drop)
    pdf_input_frame.dnd_bind('<<DragEnter>>', on_drag_enter)
    pdf_input_frame.dnd_bind('<<DragLeave>>', on_drag_leave)
except:
    pass  # Drag and drop not available, browse button still works

# Output Folder Section
output_section = tk.Frame(main_container, bg="#ecf0f1")
output_section.pack(fill="x", pady=(0, 20))

output_label = tk.Label(
    output_section,
    text="💾 Select Output Folder",
    font=("Segoe UI", 11, "bold"),
    bg="#ecf0f1",
    fg="#34495e",
    anchor="w"
)
output_label.pack(fill="x", pady=(0, 8))

output_input_frame = tk.Frame(output_section, bg="#ffffff", relief="flat", bd=0)
output_input_frame.pack(fill="x")

output_entry = tk.Entry(
    output_input_frame,
    textvariable=output_path_var,
    font=("Segoe UI", 10),
    bg="#ffffff",
    fg="#2c3e50",
    relief="flat",
    bd=0
)
output_entry.pack(side="left", fill="x", expand=True, padx=10, pady=10)

output_browse_btn = tk.Button(
    output_input_frame,
    text="Browse",
    command=browse_output,
    font=("Segoe UI", 10, "bold"),
    bg="#3498db",
    fg="white",
    activebackground="#2980b9",
    activeforeground="white",
    relief="flat",
    cursor="hand2",
    padx=20,
    pady=8
)
output_browse_btn.pack(side="right", padx=10, pady=5)

# Main Action Button
convert_btn = tk.Button(
    main_container,
    text="🚀 Convert to Word",
    command=start_conversion,
    font=("Segoe UI", 12, "bold"),
    bg="#27ae60",
    fg="white",
    activebackground="#229954",
    activeforeground="white",
    relief="flat",
    cursor="hand2",
    padx=30,
    pady=15
)
convert_btn.pack(fill="x", pady=(0, 15))

# Secondary Buttons Frame (2 rows)
secondary_frame = tk.Frame(main_container, bg="#ecf0f1")
secondary_frame.pack(fill="x", pady=(0, 15))

# First row - Preview buttons
preview_row = tk.Frame(secondary_frame, bg="#ecf0f1")
preview_row.pack(fill="x", pady=(0, 8))

preview_pdf_btn = tk.Button(
    preview_row,
    text="👁️ Preview PDF",
    command=show_pdf_preview,
    font=("Segoe UI", 10, "bold"),
    bg="#9b59b6",
    fg="white",
    activebackground="#8e44ad",
    activeforeground="white",
    relief="flat",
    cursor="hand2",
    padx=20,
    pady=10
)
preview_pdf_btn.pack(side="left", expand=True, padx=(0, 4))

preview_word_btn = tk.Button(
    preview_row,
    text="📝 Preview Word",
    command=show_word_preview,
    font=("Segoe UI", 10, "bold"),
    bg="#f39c12",
    fg="white",
    activebackground="#e67e22",
    activeforeground="white",
    relief="flat",
    cursor="hand2",
    padx=20,
    pady=10
)
preview_word_btn.pack(side="left", expand=True, padx=(4, 0))

# Second row - Extract & Clear buttons
action_row = tk.Frame(secondary_frame, bg="#ecf0f1")
action_row.pack(fill="x")

extract_images_btn = tk.Button(
    action_row,
    text="🖼️ Extract Images",
    command=extract_images_from_pdf,
    font=("Segoe UI", 10, "bold"),
    bg="#16a085",
    fg="white",
    activebackground="#138d75",
    activeforeground="white",
    relief="flat",
    cursor="hand2",
    padx=20,
    pady=10
)
extract_images_btn.pack(side="left", expand=True, padx=(0, 4))

clear_btn = tk.Button(
    action_row,
    text="🗑️ Clear All",
    command=clear_fields,
    font=("Segoe UI", 10, "bold"),
    bg="#e74c3c",
    fg="white",
    activebackground="#c0392b",
    activeforeground="white",
    relief="flat",
    cursor="hand2",
    padx=20,
    pady=10
)
clear_btn.pack(side="left", expand=True, padx=(4, 0))

# Progress Section
progress_section = tk.Frame(main_container, bg="#ecf0f1")
progress_section.pack(fill="x", pady=(5, 0))

progress_label = tk.Label(
    progress_section,
    text="Progress",
    font=("Segoe UI", 10, "bold"),
    bg="#ecf0f1",
    fg="#34495e"
)
progress_label.pack(anchor="w", pady=(0, 5))

# Custom styled progress bar
style = ttk.Style()
style.theme_use('clam')
style.configure(
    "Custom.Horizontal.TProgressbar",
    troughcolor='#d5dbdb',
    background='#3498db',
    bordercolor='#ecf0f1',
    lightcolor='#3498db',
    darkcolor='#3498db'
)

progress_bar = ttk.Progressbar(
    progress_section,
    variable=progress_var,
    maximum=100,
    length=690,
    style="Custom.Horizontal.TProgressbar",
    mode='determinate'
)
progress_bar.pack(pady=(0, 10))

# Status Label
status_label = tk.Label(
    progress_section,
    text="Ready to convert",
    font=("Segoe UI", 9),
    bg="#ecf0f1",
    fg="#7f8c8d"
)
status_label.pack()

# Footer
footer_label = tk.Label(
    main_container,
    text="© 2024 PDF Converter Pro | Convert • Preview • Extract",
    font=("Segoe UI", 8),
    bg="#ecf0f1",
    fg="#95a5a6"
)
footer_label.pack(side="bottom", pady=(15, 0))

root.mainloop()