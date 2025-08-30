from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

BODY_FONT = "Times New Roman"

prs = Presentation()
prs.slide_width = Inches(13.33)
prs.slide_height = Inches(7.5)

def add_bg(slide, path):
    """Add background image if it exists"""
    if path and os.path.exists(path):
        slide.shapes.add_picture(path, 0, 0, width=prs.slide_width, height=prs.slide_height)

def add_body(slide, text, x=0.9, y=2.0, w=11.6, h=4.6, font_size=24, color=(0,0,0), align=PP_ALIGN.LEFT):
    """Add body text"""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.clear()
    for i, line in enumerate(text.split("\n")):
        p = tf.add_paragraph() if i > 0 else tf.paragraphs[0]
        p.text = line
        p.alignment = align
        p.font.name = BODY_FONT
        p.font.size = Pt(font_size)
        p.font.color.rgb = RGBColor(*color)
        p.line_spacing = 1.25
    return box

def add_image(slide, path, x_in, y_in, w_in=None, h_in=None):
    """Add image if it exists"""
    if path and os.path.exists(path):
        if w_in and h_in:
            return slide.shapes.add_picture(path, Inches(x_in), Inches(y_in), width=Inches(w_in), height=Inches(h_in))
        elif w_in:
            return slide.shapes.add_picture(path, Inches(x_in), Inches(y_in), width=Inches(w_in))
        elif h_in:
            return slide.shapes.add_picture(path, Inches(x_in), Inches(y_in), height=Inches(h_in))
        else:
            return slide.shapes.add_picture(path, Inches(x_in), Inches(y_in))
        
        
# Slide 1
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg1.jpg")

box = slide.shapes.add_textbox(Inches(8.0), Inches(1.5), Inches(4.8), Inches(5.0))
tf = box.text_frame
tf.clear()

p = tf.paragraphs[0]
run1 = p.add_run()
run1.text = "The Rise and \nFall of \nTheranos"
run1.font.name = "Cooper Black"    
run1.font.size = Pt(54)              
run1.font.bold = True
run1.font.color.rgb = RGBColor(0, 0, 0)

p = tf.add_paragraph()
p.text = ""  

p2 = tf.add_paragraph()
run2 = p2.add_run()
run2.text = "Tanishq Sujan\nMicrosoft PowerPynt"
run2.font.name = "Script MT Bold"
run2.font.size = Pt(30)
run2.font.bold = True
run2.font.color.rgb = RGBColor(0, 0, 139)


# Slide 2
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg2.jpg")

title_box = slide.shapes.add_textbox(Inches(4.28), Inches(0.8), Inches(6.0), Inches(1.5))
tf = title_box.text_frame
tf.clear()

p = tf.paragraphs[0]
p.text = "ABOUT THERANOS"
p.alignment = PP_ALIGN.LEFT
p.font.name = "Congenial Black"
p.font.size = Pt(44)
p.font.bold = True
p.font.color.rgb = RGBColor(0, 0, 0)

add_image(
    slide,
    "images/logo.jpg",
    x_in=1.5, y_in=3.0, w_in=4.0
)

RIGHT_X = 6.5
RIGHT_W = 6.5
INDENT  = 0.35
FONT_SZ = 26

items = [
    {"y": 2.0, "lines": ["Founded in 2003 by Elizabeth Holmes"]},
    {"y": 2.6, "lines": ["Promised to revolutionize blood", "testing"]},
    {"y": 3.6, "lines": ["Claimed hundreds of tests from a finger prick"]},
    {"y": 4.6, "lines": ["Raised $700M+ and reached a $9B valuation"]},
    {"y": 5.6, "lines": ["Large partnerships with Walgreens", "& Safeway"]},
]

for item in items:
    y = item["y"]

    dot_box = slide.shapes.add_textbox(Inches(RIGHT_X), Inches(y), Inches(0.2), Inches(0.5))
    dot_tf = dot_box.text_frame
    dot_tf.clear()
    dot_p = dot_tf.paragraphs[0]
    dot_p.text = "•"
    dot_p.font.name = BODY_FONT
    dot_p.font.size = Pt(FONT_SZ)
    dot_p.font.color.rgb = RGBColor(0, 0, 0)

    txt_box = slide.shapes.add_textbox(
        Inches(RIGHT_X + INDENT), Inches(y), Inches(RIGHT_W - INDENT), Inches(1.2)
    )
    txt_tf = txt_box.text_frame
    txt_tf.word_wrap = True
    txt_tf.clear()
    for i, line in enumerate(item["lines"]):
        tp = txt_tf.add_paragraph() if i else txt_tf.paragraphs[0]
        tp.text = line
        tp.font.name = BODY_FONT
        tp.font.size = Pt(FONT_SZ)
        tp.font.color.rgb = RGBColor(0, 0, 0)
        tp.space_after = Pt(0)
        

# Slide 3
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg3.jpg")

box = slide.shapes.add_textbox(Inches(0.6), Inches(0.8), Inches(6.0), Inches(1.2))
tf = box.text_frame
tf.clear()
p = tf.paragraphs[0]
p.text = "MEET THE FOUNDER"
p.alignment = PP_ALIGN.LEFT   
p.font.name = "Corbel"
p.font.size = Pt(48)
p.font.bold = True
p.font.color.rgb = RGBColor(0, 0, 0)

founder_text = (
    "• Elizabeth Holmes dropped out of\n Stanford at 19\n"
    "• Inspired by Steve Jobs — adopted\n black turtlenecks\n"
    "• Built an image as a visionary\n woman in tech\n"
    "• Became the youngest self-made\n female billionaire"
)
add_body(slide, founder_text, x=0.9, y=1.9, w=7.2, h=4.8)


# Slide 4
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg4.jpg")

title_box = slide.shapes.add_textbox(Inches(-0.8), Inches(2.69), Inches(5.5), Inches(3.0))
tf = title_box.text_frame
tf.clear()

p1 = tf.paragraphs[0]
p1.text = "THE"
p1.alignment = PP_ALIGN.CENTER
p1.font.name = "Amasis MT Pro Black"
p1.font.size = Pt(38)
p1.font.bold = True
p1.font.color.rgb = RGBColor(255, 255, 255)
p1.space_after = Pt(0)

p2 = tf.add_paragraph()
p2.text = "GRAND"
p2.alignment = PP_ALIGN.CENTER
p2.font.name = "Amasis MT Pro Black"
p2.font.size = Pt(38)
p2.font.bold = True
p2.font.color.rgb = RGBColor(255, 255, 255)

p3 = tf.add_paragraph()
p3.text = "VISION"
p3.alignment = PP_ALIGN.CENTER
p3.font.name = "Amasis MT Pro Black"
p3.font.size = Pt(38)
p3.font.bold = True
p3.font.color.rgb = RGBColor(255, 255, 255)

arrow = slide.shapes.add_shape(
    MSO_SHAPE.DOWN_ARROW,
    Inches(6.5), Inches(1.2), Inches(5.5), Inches(2.0)
)
arrow.fill.solid()
arrow.fill.fore_color.rgb = RGBColor(237, 125, 49)   
arrow.line.color.rgb = RGBColor(237, 125, 49)

tf_arrow = arrow.text_frame
tf_arrow.clear()
p_arrow = tf_arrow.paragraphs[0]
p_arrow.text = "Theranos aimed to decentralize\nblood diagnostics."
p_arrow.alignment = PP_ALIGN.CENTER
p_arrow.font.name = "Times New Roman"
p_arrow.font.size = Pt(25)
p_arrow.font.color.rgb = RGBColor(255, 255, 255)

rect = slide.shapes.add_shape(
    MSO_SHAPE.RECTANGLE,
    Inches(6.5), Inches(3.7), Inches(5.5), Inches(2.2)
)
rect.fill.solid()
rect.fill.fore_color.rgb = RGBColor(112, 173, 71)   
rect.line.color.rgb = RGBColor(255, 255, 255)

tf_rect = rect.text_frame
tf_rect.clear()
p_rect = tf_rect.paragraphs[0]
p_rect.text = ("Its vision: patients could test at home or in Walgreens, "
               "detecting diseases early and affordably powered by "
               "AI and miniaturized labs.")
p_rect.alignment = PP_ALIGN.CENTER
p_rect.font.name = "Times New Roman"
p_rect.font.size = Pt(25)
p_rect.font.color.rgb = RGBColor(255, 255, 255)


# Slide 5
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg5.jpg")

title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.6), Inches(6.0), Inches(2.0))
tf = title_box.text_frame
tf.clear()

p = tf.paragraphs[0]
p.text = "THE EDISON"
p.alignment = PP_ALIGN.LEFT
p.font.name = "Aptos Black"
p.font.size = Pt(44)
p.font.bold = True
p.font.color.rgb = RGBColor(0, 0, 0)

p2 = tf.add_paragraph()
p2.text = "DEVICE"
p2.alignment = PP_ALIGN.LEFT
p2.font.name = "Aptos Black"
p2.font.size = Pt(44)
p2.font.bold = True
p2.font.color.rgb = RGBColor(0, 0, 0)

edison_text = (
    "• Supposed to run 200+ tests on a\n drop of blood\n"
    "• Promised speed, accuracy, low\n cost\n"
    "• In reality, results were often\n inaccurate\n"
    "• Most tests secretly ran on 3rd-\nparty machines"
)
add_body(slide, edison_text, x=0.9, y=2.6, w=7.6, h=4.6)  


# Slide 6
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg6,13.jpg")

title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.8), Inches(6.0), Inches(1.5))
tf = title_box.text_frame
tf.clear()

p = tf.paragraphs[0]
p.text = "RISE TO FAME"
p.alignment = PP_ALIGN.LEFT
p.font.name = "Corbel"
p.font.size = Pt(44)
p.font.bold = True
p.font.color.rgb = RGBColor(255, 255, 255)   

rise_text = (
    "• Holmes was praised as a female Steve Jobs\n"
    "• Featured on Forbes, Time, and Fortune\n covers\n"
    "• Raised funds from high-profile investors\n"
    "• Appointed powerful board: Kissinger,\n Mattis, Schultz"
)
add_body(slide, rise_text, x=0.9, y=2.5, w=7.6, h=4.6, font_size=26, color=(255,255,255))


# Slide 7
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg7.jpg")

title_box = slide.shapes.add_textbox(Inches(0.58), Inches(2.75), Inches(5.5), Inches(3.0))
tf = title_box.text_frame
tf.clear()

p1 = tf.paragraphs[0]
p1.text = "THE CRACKS"
p1.alignment = PP_ALIGN.LEFT
p1.font.name = "Corbel"
p1.font.size = Pt(37)
p1.font.bold = True
p1.font.color.rgb = RGBColor(0, 0, 0)
p1.space_after = Pt(0)

p2 = tf.add_paragraph()
p2.text = "BEGIN TO"
p2.alignment = PP_ALIGN.LEFT
p2.font.name = "Corbel"
p2.font.size = Pt(37)
p2.font.bold = True
p2.font.color.rgb = RGBColor(0, 0, 0)

p3 = tf.add_paragraph()
p3.text = "SHOW"
p3.alignment = PP_ALIGN.LEFT
p3.font.name = "Corbel"
p3.font.size = Pt(37)
p3.font.bold = True
p3.font.color.rgb = RGBColor(0, 0, 0)

cracks_text = (
    "• Employees raised concerns internally\n"
    "• Test results conflicted with hospital labs\n"
    "• Walgreens and Safeway began to question data\n"
    "• Intense internal secrecy and pressure"
)
add_body(slide, cracks_text, x=5.5, y=2.5, w=8.0, h=4.6, font_size=26, color=(255,255,255))


# Slide 8
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg8.jpg")

title_box = slide.shapes.add_textbox(Inches(3.5), Inches(0.8), Inches(6.0), Inches(1.5))
tf = title_box.text_frame
tf.clear()

p = tf.paragraphs[0]
p.text = "WHISTLEBLOWERS SPEAK UP"
p.alignment = PP_ALIGN.CENTER
p.font.name = "Corbel"
p.font.size = Pt(48)
p.font.bold = True
p.font.color.rgb = RGBColor(0, 0, 0)

whistle_text = (
    "• Tyler Shultz and Erika Cheung raised alarms\n"
    "• John Carreyrou (WSJ) launched an investigation\n"
    "• Article in 2015 exposed fraudulent practices\n"
    "• Theranos began to unravel publicly"
)
add_body(slide, whistle_text, x=2.3, y=2.0, w=7.6, h=4.6, font_size=30)


# Slide 9
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg9.jpg")

title_box = slide.shapes.add_textbox(Inches(-0.7), Inches(2.65), Inches(5.5), Inches(3.0))
tf = title_box.text_frame
tf.clear()

for word in ["WHAT", "WENT", "WRONG"]:
    p = tf.add_paragraph() if tf.paragraphs else tf.paragraphs[0]
    p.text = word
    p.alignment = PP_ALIGN.RIGHT
    p.font.name = "Aptos Black"
    p.font.size = Pt(34)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

box = slide.shapes.add_textbox(Inches(5.5), Inches(1.29), Inches(7.6), Inches(8.6))
tf = box.text_frame
tf.word_wrap = True
tf.clear()

def add_paragraph(text, bold=False):
    p = tf.add_paragraph() if tf.text else tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    run.font.name = "Times New Roman"
    run.font.size = Pt(20)
    run.font.color.rgb = RGBColor(255, 255, 255)
    run.font.bold = bold
    return p

add_paragraph("Technology Failures", bold=True)
add_paragraph("• Edison device couldn’t deliver accurate results")
add_paragraph("• Finger-prick blood samples were unstable")
add_paragraph("• Machine required larger samples than claimed")

tf.add_paragraph().text = ""

add_paragraph("Scientific & Ethical Failures", bold=True)
add_paragraph("• No peer-reviewed publications")
add_paragraph("• Refused external validation")
add_paragraph("• Misled doctors and patients with false results")

tf.add_paragraph().text = ""

add_paragraph("Business & Leadership Failures", bold=True)
add_paragraph("• Misled investors and partners (Walgreens, Safeway)")
add_paragraph("• Created Toxic culture: fear, surveillance, NDAs")
add_paragraph("• Prioritized secrecy and valuation above truth")


# Slide 10
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg10.jpg")

title_box = slide.shapes.add_textbox(Inches(9.6), Inches(2.5), Inches(5.5), Inches(3.0))
tf = title_box.text_frame
tf.clear()

p1 = tf.paragraphs[0]
p1.text = "KEY"
p1.alignment = PP_ALIGN.LEFT
p1.font.name = "Corbel"
p1.font.size = Pt(38)
p1.font.bold = True
p1.font.color.rgb = RGBColor(255, 255, 255)
p1.space_after = Pt(0)

p2 = tf.add_paragraph()
p2.text = "MISTAKES"
p2.alignment = PP_ALIGN.LEFT
p2.font.name = "Corbel"
p2.font.size = Pt(38)
p2.font.bold = True
p2.font.color.rgb = RGBColor(255, 255, 255)

p3 = tf.add_paragraph()
p3.text = "BY"
p3.alignment = PP_ALIGN.LEFT
p3.font.name = "Corbel"
p3.font.size = Pt(38)
p3.font.bold = True
p3.font.color.rgb = RGBColor(255, 255, 255)

p4 = tf.add_paragraph()
p4.text = "THERANOS"
p4.alignment = PP_ALIGN.LEFT
p4.font.name = "Corbel"
p4.font.size = Pt(38)
p4.font.bold = True
p4.font.color.rgb = RGBColor(255, 255, 255)

mistakes = (
    "• Overpromised unproven technology\n"
    "• Avoided scientific and regulatory\n checks\n"
    "• Misled patients, doctors, and investors\n"
    "• Built a toxic culture of fear and silence\n"
    "• Prioritized valuation over truth and safety"
)
add_body(slide, mistakes, x=0.7, y=2.14, w=7.6, h=4.6, color=(255,255,255), font_size=27)


# Slide 11
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg11.jpg")

title_box = slide.shapes.add_textbox(Inches(0.95), Inches(2.9), Inches(5.5), Inches(3.0))
tf = title_box.text_frame
tf.clear()

p1 = tf.paragraphs[0]
p1.text = "LEGAL AND"
p1.alignment = PP_ALIGN.LEFT
p1.font.name = "Corbel"
p1.font.size = Pt(34)
p1.font.bold = True
p1.font.color.rgb = RGBColor(0, 0, 0)
p1.space_after = Pt(0)

p2 = tf.add_paragraph()
p2.text = "REGULATORY"
p2.alignment = PP_ALIGN.LEFT
p2.font.name = "Corbel"
p2.font.size = Pt(34)
p2.font.bold = True
p2.font.color.rgb = RGBColor(0, 0, 0)

p3 = tf.add_paragraph()
p3.text = "FALLOUT"
p3.alignment = PP_ALIGN.LEFT
p3.font.name = "Corbel"
p3.font.size = Pt(34)
p3.font.bold = True
p3.font.color.rgb = RGBColor(0, 0, 0)

fallout = (
    "• CMS revoked Theranos’ lab license\n"
    "• Walgreens terminated partnership\n"
    "• SEC charged Holmes & Balwani with\n fraud\n"
    "• Lawsuits from investors and patients"
)
add_body(slide, fallout, x=5.0, y=2.3, w=7.6, h=4.6, font_size= 26)


# Slide 12
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg12.jpg")

title_box = slide.shapes.add_textbox(Inches(3.7), Inches(0.8), Inches(6.0), Inches(1.5))
tf = title_box.text_frame
tf.clear()

p = tf.paragraphs[0]
p.text = "VERDICT AND SENTENCING"
p.alignment = PP_ALIGN.CENTER
p.font.name = "Corbel"
p.font.size = Pt(48)
p.font.bold = True
p.font.color.rgb = RGBColor(0, 0, 0)

points = [
    "Holmes found guilty on 4 counts of fraud (2022)",
    "Sentenced to 11 years and 3 months in prison",
    "Balwani sentenced to 13 years",
    "Case became symbolic of startup dishonesty"
]

x, y, w, h = Inches(2.81), Inches(2.3), Inches(7.8), Inches(0.9)

for i, text in enumerate(points):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, x, y + Inches(i*1.0), w, h
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(0, 153, 255)  
    shape.line.color.rgb = RGBColor(255, 255, 255)       
    
    tf = shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = "• " + text
    p.font.name = "Times New Roman"
    p.font.size = Pt(26)
    p.font.color.rgb = RGBColor(255, 255, 255)  
    p.alignment = PP_ALIGN.LEFT
    

# Slide 13
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg6,13.jpg")

title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.8), Inches(6.0), Inches(1.5))
tf = title_box.text_frame
tf.clear()

p = tf.paragraphs[0]
p.text = "PUBLIC AND INDUSTRY"
p.alignment = PP_ALIGN.LEFT
p.font.name = "Corbel"
p.font.size = Pt(44)
p.font.bold = True
p.font.color.rgb = RGBColor(255, 255, 255)

p1 = tf.add_paragraph()
p1.text = "REACTIONS"
p1.alignment = PP_ALIGN.LEFT
p1.font.name = "Corbel"
p1.font.size = Pt(44)
p1.font.bold = True
p1.font.color.rgb = RGBColor(255, 255, 255)


reactions = (
    "• Sparked debate on VC funding without due\n diligence\n"
    "• Raised concerns on hype-driven media culture\n"
    "• Exposed gaps in health tech regulation\n"
    "• Inspired documentaries and books (e.g. 'Bad\n Blood')"
)
add_body(slide, reactions, x=0.9, y=3.0, w=7.6, h=4.6, font_size=26, color=(255,255,255))


# Slide 14
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg14.jpg")

title_box = slide.shapes.add_textbox(Inches(0.8), Inches(3.0), Inches(5.5), Inches(3.0))
tf = title_box.text_frame
tf.clear()

p0 = tf.paragraphs[0]
p0.text = "LESSONS"
p0.alignment = PP_ALIGN.LEFT
p0.font.name = "Corbel"
p0.font.size = Pt(40)
p0.font.bold = True
p0.font.color.rgb = RGBColor(255, 255, 255)

p1 = tf.add_paragraph()
p1.text = "LEARNED"
p1.alignment = PP_ALIGN.LEFT
p1.font.name = "Corbel"
p1.font.size = Pt(40)
p1.font.bold = True
p1.font.color.rgb = RGBColor(255, 255, 255)

def add_point_with_icon(slide, text, y_pos, icon_path=None):
    rect_left = Inches(5.5)
    rect_top = Inches(y_pos)
    rect_width = Inches(6.5)
    rect_height = Inches(0.9)

    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        rect_left, rect_top, rect_width, rect_height
    )
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(211, 211, 211)  
    shape.line.color.rgb = RGBColor(211, 211, 211)

    tf = shape.text_frame
    tf.clear()
    tf.margin_left = Inches(1.0)   
    tf.margin_top = Inches(0.15)
    tf.margin_right = Inches(0.2)
    tf.margin_bottom = Inches(0.1)

    p = tf.paragraphs[0]
    p.text = text
    p.alignment = PP_ALIGN.LEFT
    p.font.name = "Times New Roman"
    p.font.size = Pt(22)
    p.font.color.rgb = RGBColor(0, 0, 0)

    if icon_path and os.path.exists(icon_path):
        slide.shapes.add_picture(
            icon_path,
            rect_left + Inches(0.2),   
            rect_top + Inches(0.1),    
            Inches(0.7), Inches(0.7)   
        )

add_point_with_icon(slide, "Innovation must be backed by evidence", y_pos=1.6, icon_path="images/icon1.jpg")
add_point_with_icon(slide, "Transparency builds trust", y_pos=2.8, icon_path="images/icon2.jpg")
add_point_with_icon(slide, "Ethics cannot be sacrificed for valuation", y_pos=4.0, icon_path="images/icon3.jpg")
add_point_with_icon(slide, "Scientific claims demand validation", y_pos=5.2, icon_path="images/icon4.jpg")


# Slide 15
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, "images/bg15.jpg")

title_box = slide.shapes.add_textbox(Inches(5.5), Inches(3.0), Inches(5.5), Inches(3.0))
tf = title_box.text_frame
tf.clear()

p = tf.paragraphs[0]
p.text = "THANK YOU"
p.alignment = PP_ALIGN.LEFT
p.font.name = "Brush Script MT"
p.font.size = Pt(85)
p.font.bold = True
p.font.color.rgb = RGBColor(0, 0, 0)

prs.save("PowerPynt_submission.pptx")
print("Generated: Theranos.pptx")


