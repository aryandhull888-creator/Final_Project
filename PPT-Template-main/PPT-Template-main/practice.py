import pptx
import os


ppt=pptx.Presentation(os.path.join(os.path.dirname(__file__),'Practice_Template.pptx'))

def list_text_boxes(ppt, slide_num):
    slide = ppt.slides[slide_num-1]
    text_boxes = []
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text:
            text_boxes.append(shape.text)
    return text_boxes

print(list_text_boxes(ppt, 0))  # List text boxes in the first slide

for idx, text in enumerate(list_text_boxes(ppt, 1), 1):
     print(f"Text Box {idx}: {text}")

def update_text_of_textbox(ppt, slide, text_box_id, new_text):
    slide = ppt.slides[(slide - 1)]
    count = 0
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text:
            count += 1
            if count == text_box_id:
                text_frame = shape.text_frame
                first_paragraph = text_frame.paragraphs[0]
                first_run = first_paragraph.runs[0] if first_paragraph.runs else first_paragraph.add_run()
                # Preserve formatting of the first run
                font = first_run.font
                font_name = font.name
                font_size = font.size
                font_bold = font.bold
                font_italic = font.italic
                font_underline = font.underline
                font_color = font.color.rgb
                # Clear existing text and apply new text with preserved formatting
                text_frame.clear()  # Clears all text and formatting
                new_run = text_frame.paragraphs[0].add_run()  # New run in first paragraph
                new_run.text = new_text
                # Reapply formatting
                new_run.font.name = font_name
                new_run.font.size = font_size
                new_run.font.bold = font_bold
                new_run.font.italic = font_italic
                new_run.font.underline = font_underline
                new_run.font.color.rgb = font_color
                return
            
# update_text_of_textbox(ppt, 1, 2, "OpenText AI")

def add_textbox_to_slide(ppt, slide_num, left, top, width, height, text):
    slide = ppt.slides[slide_num - 1]
    left = pptx.util.Inches(left)
    top = pptx.util.Inches(top)
    width = pptx.util.Inches(width)
    height = pptx.util.Inches(height)
    textbox = slide.shapes.add_textbox(left, top, width, height)
    text_frame = textbox.text_frame
    text_frame.text = text

# add_textbox_to_slide(ppt, 1, 1, 1, 4, 1, "This is a new TextBox")  # Add a new TextBox to the first slide

def delete_textbox_from_slide(ppt, slide_num, text_box_id):
    slide = ppt.slides[slide_num - 1]
    count = 0
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text:
            count += 1
            if count == text_box_id:
                sp = shape._element
                sp.getparent().remove(sp)
                return
            
# delete_textbox_from_slide(ppt, 1, 4)  # Delete the newly added TextBox

def retrieve_data_from_textbox(ppt, slide_num, text_box_id):
    slide = ppt.slides[slide_num - 1]
    count = 0
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text:
            count += 1
            if count == text_box_id:
                return shape.text
    return None

print(retrieve_data_from_textbox(ppt, 1, 4))  # Retrieve text from the newly added TextBox

def save_presentation(ppt, file_path):
    ppt.save(file_path)


