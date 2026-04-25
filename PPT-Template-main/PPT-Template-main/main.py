from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
import os
import argparse

def modify_ppt_template(template_path, output_path, slide_data, image_pos=None, image_size=None):
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template file not found: {template_path}")

    prs = Presentation(template_path)

    for i, data in enumerate(slide_data):
        if i >= len(prs.slides):
            slide_layout = prs.slide_layouts[1]
            slide = prs.slides.add_slide(slide_layout)
        else:
            slide = prs.slides[i]

        for shape in slide.shapes:
            if shape.has_text_frame:
                for key, value in data.items():
                    placeholder = f"{{{key}}}"
                    if placeholder in shape.text:
                        shape.text = shape.text.replace(placeholder, str(value))

        if "image" in data and os.path.exists(data["image"]):
            left = Inches(image_pos[0]) if image_pos else Inches(5)
            top = Inches(image_pos[1]) if image_pos else Inches(1.5)
            width = Inches(image_size[0]) if image_size else Inches(3)
            height = Inches(image_size[1]) if image_size else None
            slide.shapes.add_picture(data["image"], left, top, width=width, height=height)

    prs.save(output_path)
    print(f"✅ Modified presentation saved as: {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Modify a PowerPoint template using input data.")
    parser.add_argument("-t", "--template", type=str, help="Path to PPTX template")
    parser.add_argument("-o", "--output", type=str, help="Path to save modified presentation")
    parser.add_argument("--image-pos", nargs=2, type=float, metavar=("LEFT", "TOP"), help="Image position in inches (left top)")
    parser.add_argument("--image-size", nargs=2, type=float, metavar=("WIDTH", "HEIGHT"), help="Image size in inches (width height)")
    args = parser.parse_args()

    # Prompt for template and output path if not provided
    template_path = args.template or input("Enter the path to the PPTX template file: ").strip()
    output_path = args.output or input("Enter the path to save the modified presentation: ").strip()

    slides = [
        {
            "title": "Project Report",
            "subtitle": "Generated Automatically",
            "author": "Aryan Dhull",
            "image": "logo.png"
        },
        {
            "heading": "Key Highlights",
            "point1": "Automates PowerPoint editing",
            "point2": "Supports text and image updates",
            "point3": "Saves time for report generation"
        }
    ]

    modify_ppt_template(
        template_path,
        output_path,
        slides,
        image_pos=args.image_pos,
        image_size=args.image_size
    )