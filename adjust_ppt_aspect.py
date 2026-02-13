from pptx import Presentation
from pptx.util import Inches
from pptx.enum.text import MSO_AUTO_SIZE

# Load your existing presentation
prs = Presentation('Q3_Executive_Kanban_v2.pptx')

# 1. Define Old and New Widths
# Default 4:3 width is 10 inches; 16:9 is 13.33 inches
old_width = prs.slide_width
new_width = Inches(13.33)
scaling_factor = new_width / old_width

# 2. Update Slide Size
prs.slide_width = new_width
prs.slide_height = Inches(7.5) # Standard 16:9 height

# 3. Iterate and Rescale Every Shape
for slide in prs.slides:
    for shape in slide.shapes:
        # Scale the horizontal position (left) and the width
        shape.left = int(shape.left * scaling_factor)
        shape.width = int(shape.width * scaling_factor)
        
        # 4. Fit text and increase font size
        if shape.has_text_frame:
            text_frame = shape.text_frame
            # Instructs PowerPoint to grow text to fill the newly widened shape
            text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE 
            for paragraph in text_frame.paragraphs:
                for run in paragraph.runs:
                    if run.font.size:
                        # Proportionally increase font size (e.g., by 20%)
                        run.font.size = int(run.font.size * 1.2)

# Save the updated presentation
prs.save('full_width_16_9.pptx')