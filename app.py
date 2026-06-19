import streamlit as st
import re
from pptx import Presentation
from pptx.util import Inches
from io import BytesIO

st.set_page_config(page_title="JS to PPT", layout="wide")

st.title("JavaScript → PowerPoint")

uploaded = st.file_uploader(
    "Upload JavaScript File",
    type=["js"]
)

js_code = ""

if uploaded:
    js_code = uploaded.read().decode("utf-8")

js_code = st.text_area(
    "JavaScript Code",
    value=js_code,
    height=400
)

def create_ppt(code):

    prs = Presentation()

    # Title Slide
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = "JavaScript Analysis"
    slide.placeholders[1].text = "Generated from uploaded code"

    # Overview
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Overview"

    functions = re.findall(
        r'function\s+([a-zA-Z0-9_]+)',
        code
    )

    classes = re.findall(
        r'class\s+([a-zA-Z0-9_]+)',
        code
    )

    imports = re.findall(
        r'import\s+(.*?)\s+from',
        code
    )

    overview = slide.placeholders[1]
    overview.text = (
        f"Functions: {len(functions)}\n"
        f"Classes: {len(classes)}\n"
        f"Imports: {len(imports)}"
    )

    # Functions Slide
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Functions"

    tf = slide.placeholders[1].text_frame

    if functions:
        tf.text = "\n".join(functions)
    else:
        tf.text = "No functions detected"

    # Classes Slide
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Classes"

    tf = slide.placeholders[1].text_frame

    if classes:
        tf.text = "\n".join(classes)
    else:
        tf.text = "No classes detected"

    # Code Slides
    lines = code.split("\n")

    chunk_size = 20

    for i in range(0, len(lines), chunk_size):

        slide = prs.slides.add_slide(
            prs.slide_layouts[5]
        )

        title = slide.shapes.add_textbox(
            Inches(0.2),
            Inches(0.2),
            Inches(5),
            Inches(0.4)
        )

        title.text = f"Code Part {i//chunk_size + 1}"

        textbox = slide.shapes.add_textbox(
            Inches(0.2),
            Inches(0.7),
            Inches(9),
            Inches(5)
        )

        textbox.text = "\n".join(
            lines[i:i+chunk_size]
        )

    output = BytesIO()
    prs.save(output)
    output.seek(0)

    return output

if st.button("Generate PPT"):

    if not js_code.strip():
        st.error("Please enter JavaScript code")
    else:

        ppt = create_ppt(js_code)

        st.download_button(
            "Download PPTX",
            ppt,
            file_name="javascript_analysis.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )
