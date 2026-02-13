from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

def create_executive_kanban():
    prs = Presentation()
    
    # --- SET 16:9 ASPECT RATIO ---
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)
    
    full_data = [
        {"Area": "Technology Incident", "Item": "Publish Retrospective; integrate into tech roadmap", "Dept": "Tech Ops", "Owner": "Vinay/Team", "Comments": "Learnings shared 29-Oct.", "Status": "Completed"},
        {"Area": "Web Pipeline", "Item": "Implement enhancements for high-maturity opportunities", "Dept": "Digital", "Owner": "HCA Client Mgr", "Comments": "Aligned with Kia/HCA stakeholders.", "Status": "Completed"},
        {"Area": "Dealer Portal", "Item": "Execute and validate Kia Portal Demo", "Dept": "IT Apps", "Owner": "Business/IT", "Comments": "Demo successfully delivered 30-Oct.", "Status": "Completed"},
        {"Area": "Project Governance", "Item": "Establish TRB for Salesforce cross-project reviews", "Dept": "Governance", "Owner": "Sarath/Vinay", "Comments": "Eliminating duplication/technical debt.", "Status": "In-Progress"},
        {"Area": "SLA Optimization", "Item": "1:25 AM file delivery for Dialer team head-start", "Dept": "IT Apps", "Owner": "TBD", "Comments": "Created 95-min buffer for 3 AM start.", "Status": "Completed"},
        {"Area": "Conga Contract", "Item": "Finalize Conga contract to prevent CCAP sprint delays", "Dept": "IT App Mgmt", "Owner": "Jegan/Sarath/Vinay", "Comments": "Issue addressed and closed.", "Status": "Completed"},
        {"Area": "Salesforce Org", "Item": "Review proposal to consolidate data/objects into new org", "Dept": "Salesforce", "Owner": "Jeannie/Jason", "Comments": "Optimizing for support and debt reduction.", "Status": "Upcoming"},
        {"Area": "Skill Gaps", "Item": "Address offshore/onshore coordination & training", "Dept": "Salesforce", "Owner": "VM/Jeannie", "Comments": "Onboarding/governance improvements implemented.", "Status": "Completed"},
        {"Area": "Funding Process", "Item": "Propose block funding for resource timing gaps", "Dept": "Digital", "Owner": "Digital Team", "Comments": "Alleviates resources being held unnecessarily.", "Status": "Upcoming"},
        {"Area": "Risk Mgmt", "Item": "Ensure Infosys-identified risks are addressed for QBR", "Dept": "Hyundai/Infosys", "Owner": "Jeannie/VM", "Comments": "Coordinate status with Digital team owners.", "Status": "Upcoming"}
    ]

    # Adjusted X positions and Widths for 13.33" total width
    lanes = {
        "Completed": {"x": 0.5, "color": RGBColor(40, 167, 69)},   
        "In-Progress": {"x": 4.75, "color": RGBColor(255, 193, 7)}, 
        "Upcoming": {"x": 9.0, "color": RGBColor(108, 117, 125)}   
    }
    lane_width = 3.8  # Increased width for 16:9

    chunks = [full_data[i:i + 5] for i in range(0, len(full_data), 5)]

    for i, data_set in enumerate(chunks):
        slide = prs.slides.add_slide(prs.slide_layouts[6]) 
        
        # Title updated for width
        title = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(12), Inches(0.5))
        title.text_frame.text = f"Q3 Action Item Resolution Dashboard (Part {i+1})"
        title.text_frame.paragraphs[0].font.size, title.text_frame.paragraphs[0].font.bold = Pt(24), True

        for lane_name, config in lanes.items():
            header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(config["x"]), Inches(0.8), Inches(lane_width), Inches(0.4))
            header.fill.solid()
            header.fill.fore_color.rgb = config["color"]
            header.line.width = Pt(0)
            tf = header.text_frame
            tf.text = f"● {lane_name.upper()}"
            tf.paragraphs[0].font.size, tf.paragraphs[0].font.bold = Pt(12), True
            tf.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)

        y_offsets = {"Completed": 1.3, "In-Progress": 1.3, "Upcoming": 1.3}

        for item in data_set:
            status = item["Status"]
            left, top = Inches(lanes[status]["x"]), Inches(y_offsets[status])
            width, height = Inches(lane_width), Inches(1.4) # Slightly shorter cards to fit 16:9 height
            
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
            card.fill.solid()
            card.fill.fore_color.rgb = RGBColor(253, 253, 253)
            card.line.color.rgb, card.line.width = lanes[status]["color"], Pt(1.5)

            txt_box = slide.shapes.add_textbox(left + Inches(0.1), top + Inches(0.1), width - Inches(0.2), height - Inches(0.2))
            tf = txt_box.text_frame
            tf.word_wrap = True
            
            p1 = tf.paragraphs[0]
            p1.text = f"📋 {item['Area']}"
            p1.font.bold, p1.font.size = True, Pt(11)

            p2 = tf.add_paragraph()
            p2.text = item['Item']
            p2.font.size = Pt(10)

            p3 = tf.add_paragraph()
            p3.text = f"👥 {item['Owner']}"
            p3.font.size, p3.font.italic = Pt(9), True

            p4 = tf.add_paragraph()
            p4.text = f"🏢 {item['Dept']}"
            p4.font.size, p4.font.italic = Pt(9), True
            
            p5 = tf.add_paragraph()
            p5.text = f"💡 Note: {item['Comments']}"
            p5.font.size, p5.font.color.rgb = Pt(9), RGBColor(100, 100, 100)

            y_offsets[status] += 1.6 # Adjusted spacing for widescreen vertical limit

    prs.save("Q3_Executive_Kanban_16-9.pptx")

create_executive_kanban()