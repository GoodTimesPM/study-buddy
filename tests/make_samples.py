"""Builds a small fake class library (slides, a PDF chapter, Word notes) for testing."""
import os, sys
from pptx import Presentation
from pptx.util import Inches
import docx
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

out = sys.argv[1]
anat = os.path.join(out, "Anatomy 101"); phys = os.path.join(out, "Physiology")
os.makedirs(anat, exist_ok=True); os.makedirs(phys, exist_ok=True)

prs = Presentation()
for title, bullets, notes in [
    ("Bones of the lower limb", ["Femur: longest bone in the body", "Tibia: medial, weight-bearing bone of the leg", "Fibula: lateral, thin"], "Remind class the tibia is the shin bone."),
    ("Knee joint", ["Articulation of femur and tibia", "Menisci cushion the tibial plateau"], ""),
    ("Upper limb", ["Humerus, radius, ulna", "Rotator cuff muscles stabilize the shoulder"], ""),
]:
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = title
    tf = s.placeholders[1].text_frame
    tf.text = bullets[0]
    for b in bullets[1:]:
        tf.add_paragraph().text = b
    if notes:
        s.notes_slide.notes_text_frame.text = notes
prs.save(os.path.join(anat, "Lecture 4 - Skeleton.pptx"))

c = canvas.Canvas(os.path.join(anat, "Textbook Chapter 7.pdf"), pagesize=letter)
pages = [
    ["Chapter 7: The Appendicular Skeleton", "The skeleton of the limbs and girdles."],
    ["7.3 The Leg", "The tibia is the second largest bone in the body.", "The tibial tuberosity is where the patellar ligament attaches.", "Tibiae fractures are common in contact sports."],
    ["7.4 The Foot", "The talus articulates with the tibia and fibula at the ankle."],
]
for lines in pages:
    y = 720
    for ln in lines:
        c.drawString(72, y, ln); y -= 22
    c.showPage()
c.save()

d = docx.Document()
d.add_heading("Muscle physiology review", 1)
d.add_paragraph("Tibialis anterior dorsiflexes the foot.")
d.add_heading("Cardiac output", 1)
d.add_paragraph("Cardiac output equals heart rate times stroke volume.")
d.save(os.path.join(phys, "Exam 2 study guide.docx"))
open(os.path.join(phys, "old deck.ppt"), "wb").write(b"not really")
print("samples in", out)

# ---- pictures with text in them, for OCR
from PIL import Image, ImageDraw, ImageFont
import io

def label_image(w, h, labels, size=34):
    img = Image.new("RGB", (w, h), (250, 248, 240))
    d = ImageDraw.Draw(img)
    f = ImageFont.truetype("arial.ttf", size)
    d.line([(w // 2, 40), (w // 2, h - 40)], fill=(120, 110, 90), width=18)  # a "bone"
    for x, y, t in labels:
        d.text((x, y), t, fill="black", font=f)
        d.line([(x - 10, y + size // 2), (w // 2, y + size // 2)], fill="gray", width=2)
    return img

# Scanned handout: every page is a picture, no text layer.
scan_pages = []
for lines in (["Lab 3 handout", "Palpate the tibial tuberosity", "below the patella."],
              ["Medial malleolus is the distal end", "of the tibia at the ankle."]):
    img = Image.new("RGB", (1700, 2200), "white")
    d = ImageDraw.Draw(img)
    f = ImageFont.truetype("times.ttf", 46)
    for n, ln in enumerate(lines):
        d.text((160, 220 + n * 80), ln, fill=(30, 30, 30), font=f)
    scan_pages.append(img.rotate(0.6, fillcolor="white"))  # slightly crooked, like a scan
scan_pages[0].save(os.path.join(anat, "Scanned lab handout.pdf"), save_all=True,
                   append_images=scan_pages[1:], resolution=200)

# A slide that is only a labeled diagram picture.
prs = Presentation()
s = prs.slides.add_slide(prs.slide_layouts[6])  # blank
buf = io.BytesIO()
label_image(1200, 800, [(700, 120, "Femur"), (700, 420, "Tibia"), (700, 620, "Lateral malleolus")]).save(buf, "PNG")
buf.seek(0)
s.shapes.add_picture(buf, Inches(0.5), Inches(0.5), width=Inches(9))
prs.save(os.path.join(anat, "Lecture 5 - Diagrams.pptx"))
print("ocr samples added")

# A typed textbook page with a labeled figure (labels only in the picture).
from reportlab.lib.utils import ImageReader
fig = label_image(1200, 800, [(700, 120, "Patella"), (700, 420, "Popliteus"), (700, 620, "Soleus")])
c = canvas.Canvas(os.path.join(anat, "Textbook Chapter 8.pdf"), pagesize=letter)
c.drawString(72, 720, "8.1 Muscles of the posterior leg")
c.drawString(72, 700, "Figure 8.1 shows the deep muscles behind the knee.")
c.drawImage(ImageReader(fig), 72, 300, width=420, height=280)
c.drawImage(ImageReader(Image.new("RGB", (40, 40), "red")), 520, 720, width=20, height=20)  # an icon to skip
c.showPage()
c.save()

# A Word study guide with a labeled picture under a heading.
d = docx.Document()
d.add_heading("Leg muscles", 1)
d.add_paragraph("Label the diagram before the exam.")
buf = io.BytesIO()
label_image(1200, 800, [(700, 120, "Gastrocnemius"), (700, 420, "Soleus"), (700, 620, "Achilles tendon")]).save(buf, "PNG")
buf.seek(0)
d.add_picture(buf, width=Inches(5))
d.add_heading("Ankle", 1)
d.add_paragraph("Review the ankle ligaments.")
d.save(os.path.join(phys, "Diagram study guide.docx"))
print("figure samples added")
