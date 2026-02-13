from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.chart import XL_CHART_TYPE
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.33), Inches(7.5)
slide = prs.slides.add_slide(prs.slide_layouts[6]) # Blank layout

# 1. Background
background = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
background.fill.solid()
background.fill.fore_color.rgb = RGBColor(248, 249, 250)
background.line.fill.background()

# 2. Strategic Headline
title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(12), Inches(1))
p = title_box.text_frame.add_paragraph()
p.text = "Scaling Nightly Batch Efficiency with Zero Business Cost"
p.font.size, p.font.bold, p.font.color.rgb = Pt(36), True, RGBColor(33, 37, 41)

# 3. Chart: Timeline Readiness
chart_data = CategoryChartData()
chart_data.categories = ['Sep 2025', 'Current (Dec-Jan)']
chart_data.add_series('Mins past Midnight', (117, 85)) 

x, y, cx, cy = Inches(0.5), Inches(2.2), Inches(5.5), Inches(4)
graphic_frame = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, x, y, cx, cy, chart_data)
chart = graphic_frame.chart
chart.has_legend = False
chart.value_axis.visible = False

# Label Bars with Clock Times
labels = ["1:57 AM", "1:25 AM"]
for i, point in enumerate(chart.plots[0].series[0].points):
    point.has_data_label = True
    point.data_label.text_frame.text = labels[i]
    point.data_label.font.size, point.data_label.font.bold = Pt(18), True

# 4. Progress Arrow (Showing the 32-minute gain)
# Drawing an arrow from the top of Bar 1 to Bar 2
arrow = slide.shapes.add_shape(MSO_SHAPE.BENT_ARROW, Inches(2.4), Inches(3.2), Inches(1.8), Inches(0.6))
arrow.fill.solid()
arrow.fill.fore_color.rgb = RGBColor(40, 167, 69) # Professional Green
arrow.rotation = 10 # Slight tilt for dynamic look

gain_label = slide.shapes.add_textbox(Inches(2.6), Inches(2.7), Inches(1.5), Inches(0.5))
gp = gain_label.text_frame.add_paragraph()
gp.text = "-32 MINS"
gp.font.size, gp.font.bold, gp.font.color.rgb = Pt(16), True, RGBColor(40, 167, 69)

# 5. Business Benefits Grid
def add_benefit(left, top, title, desc, icon):
    # Tile Container
    tile = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, Inches(3.1), Inches(2.1))
    tile.fill.solid()
    tile.fill.fore_color.rgb = RGBColor(255, 255, 255)
    tile.line.color.rgb = RGBColor(222, 226, 230)
    
    # Text Content
    txt = slide.shapes.add_textbox(left + Inches(0.2), top + Inches(0.2), Inches(2.7), Inches(1.7))
    tf = txt.text_frame
    tf.word_wrap = True
    
    h = tf.add_paragraph()
    h.text = f"[{icon}] {title}"
    h.font.size, h.font.bold, h.font.color.rgb = Pt(15), True, RGBColor(0, 123, 255)
    
    b = tf.add_paragraph()
    b.text = f"\n{desc}"
    b.font.size, b.font.color.rgb = Pt(11), RGBColor(73, 80, 87)

# Grid Layout for Benefits
add_benefit(Inches(6.5), Inches(2.2), "Earlier Dialer", "File availability accelerated by 32 minutes daily.", "FILE")
add_benefit(Inches(9.8), Inches(2.2), "Operational Readiness", "Immediate start for dialer teams at 1:25 AM.", "CHECK")
add_benefit(Inches(6.5), Inches(4.5), "Service Performance", "Stronger adherence to nightly SLA targets.", "CHART")
add_benefit(Inches(9.8), Inches(4.5), "Zero Cost", "Full optimization delivered via existing ETL logic.", "DOLLAR")

# 6. Footer Conclusion
footer = slide.shapes.add_textbox(Inches(0.5), Inches(6.8), Inches(12), Inches(0.5))
fp = footer.text_frame.add_paragraph()
fp.text = "Strategic performance gains achieved through Non-DTCF ETL session optimization."
fp.font.size, fp.font.italic, fp.font.color.rgb = Pt(12), True, RGBColor(108, 117, 125)

prs.save("Strategic_Batch_Efficiency.pptx")