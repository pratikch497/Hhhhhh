from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# Create Word document
doc = Document()
doc.styles['Normal'].font.name = 'Calibri'
doc.styles['Normal'].font.size = Pt(11)

def add_colored_heading(text, level, color_rgb):
    heading = doc.add_heading(text, level=level)
    heading.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
    run = heading.runs[0]
    run.font.color.rgb = RGBColor(*color_rgb)
    run.font.bold = True

def add_bullets(text_list, emoji="•"):
    for t in text_list:
        p = doc.add_paragraph(f"{emoji} {t}", style='List Bullet')
        p.runs[0].font.size = Pt(11)

def add_numbered(text_list, emoji=""):
    for i, t in enumerate(text_list, 1):
        p = doc.add_paragraph(f"{emoji}{i}. {t}", style='List Number')
        p.runs[0].font.size = Pt(11)

def add_section_box(title_text, content_list, heading_color, bullet_emoji="•"):
    # Add colored heading
    add_colored_heading(title_text, 2, heading_color)
    
    # Add a box (border effect)
    table = doc.add_table(rows=1, cols=1)
    table.style = 'Table Grid'
    cell = table.cell(0, 0)
    cell.text = ""
    for item in content_list:
        cell.add_paragraph(f"{bullet_emoji} {item}")
    # Set shading
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:fill'), 'FFFFCC')  # Light yellow
    cell._tc.get_or_add_tcPr().append(shading_elm)

# Title
title = doc.add_heading('✨ Virtual Assistant (Jarvis) Notes ✨', 0)
title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
title.runs[0].font.color.rgb = RGBColor(0, 102, 204)
title.runs[0].font.bold = True

# Section 1: Introduction
add_colored_heading("🟢 1. Introduction", 1, (0, 153, 0))
doc.add_paragraph(
    "Jarvis is a voice-controlled Virtual Assistant implemented in Python. "
    "It can open websites like Google, Facebook, YouTube, WhatsApp, and play songs from a predefined music library."
)

# Section 2: Libraries Used with box
libraries = [
    'speech_recognition – For voice recognition 🎤',
    'pyttsx3 – For text-to-speech conversion 🗣️',
    'webbrowser – To open websites 🌐',
    'pyaudio – For microphone input 🎧',
    'musiclibrary – Custom library for song links 🎵'
]
add_section_box("🔵 2. Libraries Used", libraries, (0, 102, 204), bullet_emoji="✅ ")

# Section 3: Main Functionalities with box
funcs = [
    'Initialize recognizer and TTS engine 🟢',
    'Listen to user commands via microphone 🎙️',
    'Open Google, Facebook, YouTube, WhatsApp on voice command 🌐',
    'Play songs from the music library 🎵',
    'Handle unknown commands gracefully ❌'
]
add_section_box("⚡ 3. Main Functionalities", funcs, (255, 102, 0), bullet_emoji="🔥 ")

# Section 4: How it Works with box
how_it_works = [
    "Assistant initializes and waits for the trigger word 'Jarvis' 🔔",
    "On hearing 'Jarvis', it listens for a command 🗣️",
    "Commands are processed by the function processCommand() ⚙️",
    "Recognized commands perform actions like opening websites or playing music 🎶",
    "If a command is not understood, the assistant responds politely 🤝"
]
add_section_box("💡 4. How it Works", how_it_works, (255, 204, 0), bullet_emoji="💡 ")

# Section 5: Tips with box
tips = [
    'Ensure microphone is working properly 🎧',
    'Music library should be correctly defined 🎵',
    'Internet connection required for opening websites 🌐',
    'Adjust phrase_time_limit for better recognition ⏱️'
]
add_section_box("📝 5. Tips", tips, (153, 0, 153), bullet_emoji="💡 ")

# Save file
doc.save('Jarvis_VA_Notes_Premium.docx')
print("Premium decorative Word file created! ✅")
