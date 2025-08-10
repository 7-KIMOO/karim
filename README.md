# Run this in Google Colab
!pip install python-docx reportlab

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet

# Hair routine data
days = [
    ("Monday 🌞", "💦 Morning: Light water spray\n🌿 Evening: ACV treatment (1 part Wadi Food ACV, 2–3 parts water, spray on scalp, leave 5–15 min, rinse well)\n💧 Moisturize + Black Castor Oil if needed"),
    ("Tuesday 💪", "💦 Morning: Light water spray\n📚 Evening: Gym day — ACV if scalp itchy, otherwise moisturize\n🧴 Conditioner mid-week if needed"),
    ("Wednesday 🌸", "💦 Morning: Light water spray\n🌿 Evening: ACV treatment\n💧 Moisturize + Black Castor Oil"),
    ("Thursday 📖", "💦 Morning: Light water spray\n🌙 Evening: Light moisturizing oil\n🧴 No ACV unless itchy"),
    ("Friday 🏋️", "💦 Morning: Light water spray\n🧴 Conditioner after gym\n💧 Moisturize well"),
    ("Saturday 🎨", "💦 Morning: Light water spray\n🌿 Evening: ACV treatment\n💧 Moisturize + Black Castor Oil"),
    ("Sunday ☀️", "💦 Morning: Light water spray\n🧴 Moisturize if dry\n🌙 Rest day — no ACV"),
]

colors_rgb = [
    RGBColor(255, 0, 0),     # Red
    RGBColor(255, 127, 0),   # Orange
    RGBColor(255, 255, 0),   # Yellow
    RGBColor(0, 255, 0),     # Green
    RGBColor(0, 0, 255),     # Blue
    RGBColor(75, 0, 130),    # Indigo
    RGBColor(148, 0, 211)    # Violet
]

# Convert RGBColor to hex string for PDF
def rgb_to_hex(rgb):
    return '#%02x%02x%02x' % (rgb.rgb[0], rgb.rgb[1], rgb.rgb[2])

# ----- Create Word File -----
doc = Document()
doc.add_heading("🌈 Weekly Hair Routine 🌈", level=1)

for i, (day, routine) in enumerate(days):
    p = doc.add_paragraph()
    run = p.add_run(day)
    run.bold = True
    run.font.size = Pt(14)
    run.font.color.rgb = colors_rgb[i]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(routine)
    doc.add_paragraph("------------------------------")

doc.save("Hair_Routine.docx")

# ----- Create PDF File -----
styles = getSampleStyleSheet()
style_normal = styles["Normal"]

pdf = SimpleDocTemplate("Hair_Routine.pdf")
elements = []

elements.append(Paragraph("<b><font size=16>🌈 Weekly Hair Routine 🌈</font></b>", styles["Title"]))
elements.append(Spacer(1, 12))

table_data = []
for i, (day, routine) in enumerate(days):
    color_hex = rgb_to_hex(colors_rgb[i])
    table_data.append([
        Paragraph(f"<b><font color='{color_hex}'>{day}</font></b>", style_normal),
        Paragraph(routine, style_normal)
    ])

table = Table(table_data, colWidths=[120, 300])
table.setStyle(TableStyle([
    ("BOX", (0,0), (-1,-1), 2, colors.black),
    ("INNERGRID", (0,0), (-1,-1), 0.5, colors.black),
    ("VALIGN", (0,0), (-1,-1), "TOP")
]))
elements.append(table)

pdf.build(elements)

# Download links
from google.colab import files
files.download("Hair_Routine.docx")
files.download("Hair_Routine.pdf")

