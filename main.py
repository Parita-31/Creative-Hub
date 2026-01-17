import os
import cv2
import numpy as np
import networkx as nx
import matplotlib.pyplot as plt
import pretty_midi
import random
import pygame
import sounddevice as sd
import librosa
import math
import noisereduce as nr
from scipy.io.wavfile import write
import speech_recognition as sr
from googletrans import Translator
from gtts import gTTS
import tkinter as tk
from tkinter import filedialog, ttk, messagebox, simpledialog
from fpdf import FPDF
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from tkinter import filedialog
from tkinter.colorchooser import askcolor
from PIL import Image, ImageDraw ,ImageFilter


pygame.mixer.init()

LANGUAGES = {
    "English": "en", "French": "fr", "Spanish": "es", "Hindi": "hi",
    "German": "de", "Italian": "it", "Chinese": "zh-cn", "Japanese": "ja",
    "Korean": "ko", "Arabic": "ar", "Russian": "ru", "Portuguese": "pt"
}

# ---------------- Image to Sketch ----------------
def image_to_sketch():
    file_path = filedialog.askopenfilename(title="Select an Image", filetypes=[("Image Files", "*.jpg;*.png;*.jpeg")])
    if not file_path:
        return

    image = cv2.imread(file_path, cv2.IMREAD_GRAYSCALE)
    inverted = 255 - image
    blurred = cv2.GaussianBlur(inverted, (21, 21), 0)
    sketch = cv2.divide(image, 255 - blurred, scale=256.0)

    # Darken the sketch by multiplying with a factor < 1
    darken_factor = 0.7  # Change this to control darkness (lower = darker)
    sketch_darker = cv2.multiply(sketch, darken_factor)

    cv2.imwrite("sketch_output.png", sketch_darker)

    cv2.namedWindow("Sketch", cv2.WINDOW_NORMAL)
    screen_res = 1280, 720
    scale_width = screen_res[0] / sketch_darker.shape[1]
    scale_height = screen_res[1] / sketch_darker.shape[0]
    scale = min(scale_width, scale_height)
    window_width = int(sketch_darker.shape[1] * scale)
    window_height = int(sketch_darker.shape[0] * scale)
    cv2.resizeWindow("Sketch", window_width, window_height)
    cv2.moveWindow("Sketch", int((screen_res[0] - window_width) / 2), int((screen_res[1] - window_height) / 2))
    cv2.imshow("Sketch", sketch_darker)
    cv2.waitKey(0)
    cv2.destroyAllWindows()



# ---------------- Mind Map ----------------
def generate_mind_map():
    topics = simpledialog.askstring("Mind Map", "Enter topics (comma-separated):")
    if not topics:
        return
    nodes = [x.strip() for x in topics.split(',') if x.strip()]
    if len(nodes) < 2:
        messagebox.showerror("Error", "Please enter at least two topics.")
        return
    G = nx.Graph()
    G.add_nodes_from(nodes)
    messagebox.showinfo("Relation", "Enter relationships in the format: A,B (type 'done' to stop)")
    while True:
        rel = simpledialog.askstring("Relation", "Enter a relation (A,B):")
        if rel.lower() == 'done':
            break
        try:
            a, b = map(str.strip, rel.split(','))
            if a in nodes and b in nodes:
                G.add_edge(a, b)
            else:
                messagebox.showerror("Invalid", f"Nodes must be in: {nodes}")
        except:
            messagebox.showerror("Error", "Invalid format. Use: A,B")
    layout = simpledialog.askstring("Layout", "Choose layout (spring, circular, shell):", initialvalue="spring")
    node_color = simpledialog.askstring("Color", "Enter node color (e.g., lightblue, pink):", initialvalue="lightblue")
    pos = nx.spring_layout(G) if layout == "spring" else nx.circular_layout(G) if layout == "circular" else nx.shell_layout(G)
    plt.figure(figsize=(8, 6))
    nx.draw(G, pos, with_labels=True, node_color=node_color, edge_color="gray", node_size=3000, font_size=10)
    plt.savefig("mind_map.png")
    plt.show()

# ---------------- Resume Builder ----------------
def generate_resume():
    form = tk.Toplevel(root)
    form.title("Resume Builder")
    form.geometry("600x700")
    form.configure(bg="#f5f5f5")
    entries = {}
    fields = [("Full Name", ""), ("Contact Info", ""), ("Summary", ""), ("Skills", ""), ("Education", ""), ("Experience", ""), ("Projects", "")]
    template_var = tk.StringVar()
    template_var.set("Modern")
    tk.Label(form, text="Select Template", bg="#f5f5f5", font=("Arial", 12, "bold")).pack(anchor="w", padx=10, pady=10)
    template_menu = ttk.Combobox(form, textvariable=template_var, values=["Modern", "Classic", "Professional"], state="readonly", width=30)
    template_menu.pack(padx=10, pady=10)
    for idx, (label, _) in enumerate(fields):
        tk.Label(form, text=label, bg="#f5f5f5", font=("Arial", 12, "bold")).pack(anchor="w", padx=10, pady=(10, 0))
        txt = tk.Text(form, height=3 if label not in ["Full Name", "Contact Info"] else 1, width=60)
        txt.pack(padx=10, pady=5)
        entries[label] = txt

    def save_pdf():
        template = template_var.get()
        pdf = FPDF()
        pdf.add_page()

    # Full Name - shown once at the top-right
        full_name = entries["Full Name"].get("1.0", "end").strip()
        if template == "Modern":
            pdf.set_font("Arial", "B", 15)
            pdf.set_xy(150, 10)
            pdf.cell(0, 10, full_name, ln=True, align='R')
            pdf.set_draw_color(0, 0, 0)
            pdf.line(10, 25, 200, 25)
            pdf.set_y(30)
        if template == "Classic":
            pdf.set_font("Arial", "B", 18)
            pdf.cell(0, 10, entries["Full Name"].get("1.0", "end").strip(), ln=True, align='C')
            pdf.ln(5)
            pdf.set_draw_color(0, 0, 0)
            pdf.line(10, 25, 200, 25)
            pdf.ln(5)
        if template == "Professional":
            pdf.set_font("Arial", "B", 16)
            pdf.set_fill_color(200, 200, 200)  # Light gray background
            pdf.cell(0, 10, entries["Full Name"].get("1.0", "end").strip(), ln=True, fill=True)
            pdf.ln(5)

        for label, _ in fields[1:]:  # skip "Full Name"
            content = entries[label].get("1.0", "end").strip()
            if not content:
                continue  # skip empty sections

            if template == "Modern":
                pdf.set_font("Arial", "B", 12)
                pdf.cell(0, 10, label, ln=True)
                pdf.set_font("Arial", "", 11)
                pdf.multi_cell(0, 8, content)
            elif template == "Classic":
                pdf.set_font("Arial", "B", 14)
                pdf.cell(0, 10, label, ln=True)
                pdf.set_font("Arial", "", 12)
                pdf.multi_cell(0, 10, content)
            elif template == "Professional":
                pdf.set_font("Arial", "B", 15)
                pdf.cell(0, 10, label, ln=True)
                pdf.set_font("Arial", "", 13)
                pdf.multi_cell(0, 12, content)

            pdf.ln(5)
        pdf.output("generated_resume.pdf")
        form.destroy()
        os.startfile("generated_resume.pdf")

    tk.Button(form, text="Generate Resume", command=save_pdf, bg="green", fg="white", font=("Arial", 12, "bold")).pack(pady=20)

# ---------------- Speech Translator ----------------

def reduce_noise(file):
    y, sr = librosa.load(file, sr=44100)
    reduced_noise = nr.reduce_noise(y=y, sr=sr, stationary=True)
    write("clean_audio.wav", sr, (reduced_noise * 32767).astype(np.int16))
    return "clean_audio.wav"

def record_audio():
    status_label.config(text="🎤 Recording...", fg="yellow")
    root.update()
    audio = sd.rec(int(5 * 44100), samplerate=44100, channels=1, dtype='int16')
    sd.wait()
    write("recorded_audio.wav", 44100, audio)
    status_label.config(text="🔄 Reducing Noise...", fg="yellow")
    return reduce_noise("recorded_audio.wav")

def audio_to_text(filename, lang):
    recognizer = sr.Recognizer()
    with sr.AudioFile(filename) as source:
        audio_data = recognizer.record(source)
    try:
        return recognizer.recognize_google(audio_data, language=lang)
    except sr.UnknownValueError:
        messagebox.showerror("Error", "Sorry, I could not understand the audio.")
        return None
    except sr.RequestError:
        messagebox.showerror("Error", "Could not request results from Google Speech Recognition service.")
        return None

def translate_speech():
    try:
        from_lang = LANGUAGES[speaking_lang.get()]
        to_lang = LANGUAGES[translate_lang.get()]
        
        # 1. Record & reduce noise
        status_label.config(text="🎤 Recording...", fg="yellow")
        audio_file = record_audio()
        
        # 2. Convert audio to text
        status_label.config(text="🧠 Converting Speech to Text...", fg="yellow")
        text = audio_to_text(audio_file, from_lang)
        if not text:
            status_label.config(text="❗ No speech detected", fg="red")
            return
        print("🎤 Recognized:", text)

        # 3. Translate text
        translator = Translator()
        translated = translator.translate(text, src=from_lang, dest=to_lang)
        translated_text.set(translated.text)
        print("🌍 Translated:", translated.text)

        # 4. Stop previous playback if running
        if pygame.mixer.music.get_busy():
            pygame.mixer.music.stop()
        pygame.mixer.quit()
        pygame.mixer.init()

        # 5. Delete previous output.mp3 if exists
        if os.path.exists("output.mp3"):
            try:
                os.remove("output.mp3")
            except PermissionError:
                import time
                time.sleep(0.5)
                os.remove("output.mp3")

        # 6. Generate new output.mp3
        tts = gTTS(text=translated.text, lang=to_lang)
        tts.save("output.mp3")

        # 7. Ensure file was created
        if not os.path.exists("output.mp3"):
            raise FileNotFoundError("Output audio file was not created.")

        # 8. Play translation
        pygame.mixer.music.load("output.mp3")
        pygame.mixer.music.play()
        status_label.config(text="🔊 Playing Translation...", fg="lightgreen")
        print("🔊 Playing output.mp3...")

        # 9. Wait until playback finishes
        while pygame.mixer.music.get_busy():
            pygame.time.Clock().tick(10)

    except Exception as e:
        messagebox.showerror("Error", str(e))




# ---------------- PPT Generator ----------------

# Diagonal Lines Pattern on the Right Side
def create_right_diagonal_pattern(width, height, line_width_min=5, line_width_max=20):
    img = Image.new('RGB', (width, height), (255, 255, 255))  # White background
    draw = ImageDraw.Draw(img)
    
    # Create diagonal lines on the right side
    for i in range(0, 100, random.randint(line_width_min, line_width_max)):
        line_color = (0, 122, 255)
        line_width = random.randint(line_width_min, line_width_max)
        draw.line([(width - i, 0), (width - i, 100)], fill=line_color, width=line_width)  # Vertical lines
    for y in range(0, 70, 10):
        wave_y = int(10 * math.sin(2 * math.pi * y / 10))
        draw.line([(0, y), (width, y + wave_y)], fill=(0, 122, 255), width=3)
    
    return img
#neonstyle
def create_artistic_neon_style(width=1280, height=720):
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)

    # Orange vertical strip on the left
    orange_color = (255, 80, 0)
    draw.rectangle([0, 0, width // 3, height], fill=orange_color)

    # Title and subtitle text
    try:
        font_title = ImageFont.truetype("arialbd.ttf", 60)
        font_sub = ImageFont.truetype("arial.ttf", 32)
    except:
        font_title = font_sub = None  # fallback if fonts not available

    # Abstract modern shapes (right side)
    draw.polygon([(width - 180, 100), (width - 120, 300), (width - 200, 250)], fill="black")  # black triangle
    draw.ellipse([width - 150, 450, width - 100, 500], fill=orange_color)
    draw.ellipse([width - 80, 520, width - 50, 550], fill=orange_color)

    
    return img
# Wavy Horizontal Lines Pattern on the Left Side
def create_wavy_left_pattern(width, height, wave_height=10, wave_frequency=10):
    img = Image.new('RGB', (width, height), (255, 255, 255))  # White background
    draw = ImageDraw.Draw(img)
    
    for line_offset in range(0, 100, 30):  # multiple wave lines stacked
        points = []
        for x in range(0, width):
            y = height - 50 - line_offset + 12 * math.sin(2 * math.pi * x / 100)
            points.append((x, y))
        draw.line(points, fill=(0, 100, 255), width=3)
    
    return img

# Geometric Shapes Pattern on the Left Side
def create_geometric_pattern(width, height, num_shapes=10):
    img = Image.new('RGB', (width, height), (255, 255, 255))  # White background
    draw = ImageDraw.Draw(img)
    
    # Generate geometric shapes (rectangles) on the left side
    for i in range(num_shapes):
        x0 = random.randint(0, width // 3)
        y0 = random.randint(0, height)
        x1 = x0 + random.randint(20, 100)
        y1 = y0 + random.randint(20, 100)
        shape_color = (random.randint(50, 255), random.randint(50, 255), random.randint(50, 255))
        draw.rectangle([x0, y0, x1, y1], fill=shape_color)
    
    return img

def create_smooth_gradient_pattern(width, height):
    img = Image.new('RGB', (width, height), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    for y in range(height):
        r = int(255 * (y / height))
        g = int(255 * (1 - y / height))
        b = 255
        draw.line((0, y, width, y), fill=(r, g, b))
    img = img.filter(ImageFilter.GaussianBlur(radius=8))
    return img

def generate_content(topic):
    return {
        "Introduction": f"This presentation is about {topic}. We will explore key insights.",
        "Importance": f"Why {topic} is crucial in modern times.",
        "Applications": f"Practical applications and use-cases of {topic}.",
        "Challenges": f"Challenges and obstacles related to {topic}.",
        "Future": f"The future of {topic} and upcoming trends."
    }

def apply_background(slide, prs, pattern_image=None):
    if pattern_image:
        pattern_image.save("pattern_bg.png")
        slide.shapes.add_picture("pattern_bg.png", 0, 0, width=prs.slide_width, height=prs.slide_height)

def apply_style(slide, title, text, style):
    title_box = slide.shapes.add_textbox(Inches(1), Inches(0.5), Inches(8), Inches(1))
    title_tf = title_box.text_frame
    title_tf.text = title
    title_tf.paragraphs[0].font.size = Pt(32)
    title_tf.paragraphs[0].font.bold = True
    title_tf.paragraphs[0].font.color.rgb = style["font_color"]
    title_tf.paragraphs[0].font.name = style["font_name"]
    title_tf.paragraphs[0].alignment = style["alignment"]

    content_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(5))
    content_tf = content_box.text_frame
    content_tf.text = text
    content_tf.paragraphs[0].font.size = Pt(20)
    content_tf.paragraphs[0].font.color.rgb = style["font_color"]
    content_tf.paragraphs[0].font.name = style["font_name"]
    content_tf.paragraphs[0].alignment = style["alignment"]

def generate_ppt():
    topic = simpledialog.askstring("PPT Generator", "Enter the topic for your presentation:")
    if not topic:
        return


    def ask_dropdown(title, prompt, options, initial_value=None):
        result = {}

        def on_ok():
            result['selection'] = var.get()
            popup.destroy()

        popup = tk.Toplevel()
        popup.title(title)
        popup.geometry("300x150")
        popup.grab_set()  # Makes it modal like simpledialog

        tk.Label(popup, text=prompt).pack(pady=10)

        var = tk.StringVar(value=initial_value if initial_value else options[0])
        dropdown = ttk.Combobox(popup, textvariable=var, values=options, state="readonly")
        dropdown.pack(pady=5)

        tk.Button(popup, text="OK", command=on_ok).pack(pady=10)

        popup.wait_window()  # Wait until window is closed
        return result.get('selection', None)


    bg_choice = ask_dropdown(
    title="Background Choice",
    prompt="Choose background pattern:",
    options=["gradient", "rightpattern", "wavy", "geometric","neon"],
    initial_value="gradient"
    )

    if bg_choice == "gradient":
        bg_pattern = create_smooth_gradient_pattern(1280, 720)
    elif bg_choice == "rightpattern":
        bg_pattern = create_right_diagonal_pattern(1280, 720)
    elif bg_choice == "wavy":
        bg_pattern = create_wavy_left_pattern(1280, 720)
    elif bg_choice == "geometric":
        bg_pattern = create_geometric_pattern(1280, 720)
    elif bg_choice == "gradient_left":
        bg_pattern = create_gradient_pattern(1280, 720)
    elif bg_choice == "neon":
        bg_pattern = create_artistic_neon_style(1280, 720)
    else:
        messagebox.showerror("Error", "Invalid pattern selected!")
        return
    # Auto-style mapping based on background choice
    bg_styles = {
    "gradient": {"font_color": RGBColor(0, 56, 168), "font_size": Pt(24), "bold": True, "font_name": "Arial","alignment": PP_ALIGN.CENTER},
    "rightpattern": {"font_color": RGBColor(0, 0, 255), "font_size": Pt(20), "italic": True, "font_name": "Georgia","alignment": PP_ALIGN.LEFT},
    "wavy": {"font_color": RGBColor(0, 122, 255), "font_size": Pt(22), "font_name": "Calibri","alignment": PP_ALIGN.CENTER},
    "geometric": {"font_color": RGBColor(50, 50, 50), "font_size": Pt(24), "bold": True, "font_name": "Futura","alignment": PP_ALIGN.RIGHT},
    "neon": {"font_color": RGBColor(105, 58, 146), "font_size": Pt(26), "bold": True, "font_name": "Arial Black","alignment": PP_ALIGN.CENTER},
    }
    style = bg_styles.get(bg_choice, bg_styles["gradient"])

    content = generate_content(topic)
    prs = Presentation()

    # Add title slide
    title_slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank layout
    apply_background(title_slide, prs, pattern_image=bg_pattern)
    
    title_box = title_slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1))
    title_tf = title_box.text_frame
    title_tf.text = f"{topic} "
    title_tf.paragraphs[0].font.size = Pt(36)
    title_tf.paragraphs[0].font.bold = True
    title_tf.paragraphs[0].font.color.rgb = style["font_color"]
    title_tf.paragraphs[0].font.name = style["font_name"]
    title_tf.paragraphs[0].alignment = style["alignment"]

    subtitle_box = title_slide.shapes.add_textbox(Inches(1), Inches(3), Inches(8), Inches(1))
    subtitle_tf = subtitle_box.text_frame
    subtitle_tf.text = "Generated by AI Creative Hub"
    subtitle_tf.paragraphs[0].font.size = Pt(20)
    subtitle_tf.paragraphs[0].font.color.rgb = style["font_color"]
    subtitle_tf.paragraphs[0].font.name = style["font_name"]
    subtitle_tf.paragraphs[0].alignment = style["alignment"]

    # Add content slides
    slide_layout = prs.slide_layouts[6]  # blank layout
    for section, text in content.items():
        slide = prs.slides.add_slide(slide_layout)
        apply_background(slide, prs, bg_pattern)
        apply_style(slide, section, text, style)

    filename = f"{topic}_presentation.pptx"
    prs.save(filename)
    os.startfile(filename)
    messagebox.showinfo("Success", f"PPT saved as {filename}")
# ---------------- GUI ----------------
root = tk.Tk()
root.title("AI Creative Hub 🎨")
root.state("zoomed")
root.configure(bg="#121212")

tk.Label(root, text="🎨 AI Creative Hub", font=("Arial", 24, "bold"), bg="#121212", fg="cyan").pack(pady=20)
button_style = {"font": ("Arial", 14, "bold"), "width": 30, "height": 2}

tk.Button(root, text="🖼️ Image to Sketch", command=image_to_sketch, **button_style, bg="blue", fg="white").pack(pady=10)
tk.Button(root, text="🧠 Mind Map", command=generate_mind_map, **button_style, bg="green", fg="white").pack(pady=10)
tk.Button(root, text="📄 Resume Builder", command=generate_resume, **button_style, bg="red", fg="white").pack(pady=10)
tk.Button(root, text="📊 PPT Generator", command=generate_ppt, **button_style, bg="teal", fg="white").pack(pady=10)

tk.Label(root, text="🎤 Speech Translator", font=("Arial", 16, "bold"), bg="#121212", fg="white").pack(pady=10)

speaking_lang = ttk.Combobox(root, values=list(LANGUAGES.keys()), state="readonly", width=15)
speaking_lang.current(0)
speaking_lang.pack(pady=5)

translate_lang = ttk.Combobox(root, values=list(LANGUAGES.keys()), state="readonly", width=15)
translate_lang.current(1)
translate_lang.pack(pady=5)

translated_text = tk.StringVar()
tk.Entry(root, textvariable=translated_text, state="readonly", width=50, font=("Arial", 12)).pack(pady=5)

status_label = tk.Label(root, text="Ready", fg="lightgreen", bg="#121212", font=("Arial", 12, "bold"))
status_label.pack(pady=5)

tk.Button(root, text="🎤 Translate Speech", command=translate_speech, **button_style, bg="orange", fg="black").pack(pady=10)

root.mainloop()