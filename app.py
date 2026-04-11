import streamlit as st
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from io import BytesIO

def apply_slide_branding(slide, title_shape, body_shape):
    # Brand Colors
    warm_pink = RGBColor(0xFA, 0xED, 0xED)
    terra_cotta = RGBColor(0xDB, 0x8A, 0x74)
    charcoal = RGBColor(0x3A, 0x38, 0x36)
    
    # 1. Background Fill
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = warm_pink
    
    # 2. Add an accent top bar (like a clean modern outline)
    top_bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 
        Inches(0), Inches(0), Inches(13.333), Inches(0.15)
    )
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = terra_cotta
    top_bar.line.fill.background()
    
    # 3. Add an elegant accent line below the title
    if title_shape:
        line = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            title_shape.left, title_shape.top + title_shape.height - Inches(0.2), 
            Inches(1.5), Inches(0.05)
        )
        line.fill.solid()
        line.fill.fore_color.rgb = terra_cotta
        line.line.fill.background()
        
        # Color the title text
        for p in title_shape.text_frame.paragraphs:
            p.font.color.rgb = terra_cotta

    # 4. Color body text charcoal
    if body_shape:
        for p in body_shape.text_frame.paragraphs:
            p.font.color.rgb = charcoal


def create_presentation(script_text):
    prs = Presentation()
    
    # Set widescreen 16:9 ratio for modern presentations
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Simple parsing: Split by double newlines for slides
    slides_content = script_text.split('\n\n')
    
    for content in slides_content:
        lines = content.split('\n')
        
        # Skip leading empty lines
        start_idx = 0
        while start_idx < len(lines) and not lines[start_idx].strip():
            start_idx += 1
            
        if start_idx >= len(lines):
            continue
            
        title = lines[start_idx].strip()
        bullets = lines[start_idx+1:]
        
        # Add a slide with title and content layout
        slide_layout = prs.slide_layouts[1] 
        slide = prs.slides.add_slide(slide_layout)
        
        title_shape = slide.shapes.title
        body_shape = slide.placeholders[1] if len(slide.placeholders) > 1 else None
        
        if title_shape:
            title_shape.text = title
        
        # Add text to the body
        if body_shape:
            tf = body_shape.text_frame
            
            # Enable auto-resize to fit shape dimensions and avoid overflow
            tf.word_wrap = True
            tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
            
            first_bullet_added = False
            for original_bullet in bullets:
                if not original_bullet.strip():
                    continue
                
                leading_spaces = len(original_bullet) - len(original_bullet.lstrip(' '))
                leading_tabs = len(original_bullet) - len(original_bullet.lstrip('\t'))
                
                if leading_tabs > 0:
                    level = min(leading_tabs, 8)
                else:
                    level = min(leading_spaces // 2, 8)
                
                bullet_text = original_bullet.strip('-* \t')
                
                if not bullet_text:
                    continue
                
                if not first_bullet_added:
                    tf.text = bullet_text
                    tf.paragraphs[0].level = level
                    first_bullet_added = True
                else:
                    p = tf.add_paragraph()
                    p.text = bullet_text
                    p.level = level

        # Apply branding to the slide
        apply_slide_branding(slide, title_shape, body_shape)
                
    return prs

st.set_page_config(page_title="Script to Slides Converter", page_icon="📽️", layout="centered")

# Custom CSS for Jalal Coaching Identity
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Montserrat:wght@400;600;700&family=Lato:wght@400;700&display=swap');

    /* Global App Background & Font Settings */
    .stApp {
        background-color: #FAEDED !important;
        font-family: 'Montserrat', sans-serif !important;
        color: #3A3836 !important;
    }
    
    /* Headers */
    h1, h2, h3, h4, h5, h6 {
        color: #DB8A74 !important;
        font-family: 'Lato', sans-serif !important;
        font-weight: 700 !important;
    }

    /* Elegant Main Content Wrapper */
    [data-testid="stAppViewBlockContainer"] {
        background-color: #FFFFFF !important;
        border-radius: 20px !important;
        padding: 3rem 4rem !important;
        box-shadow: 0 10px 40px rgba(219, 138, 116, 0.15) !important;
        border-top: 8px solid #DB8A74 !important;
        margin-top: 3rem !important;
        margin-bottom: 3rem !important;
    }

    /* Fix header background to be transparent so it blends */
    [data-testid="stHeader"] {
        background-color: transparent !important;
    }

    /* Buttons styling - rounded format */
    [data-testid="baseButton-secondary"] {
        background-color: #DB8A74 !important;
        color: white !important;
        border-radius: 50px !important;
        padding: 0.6rem 2rem !important;
        border: none !important;
        font-weight: 600 !important;
        box-shadow: 0 4px 15px rgba(219, 138, 116, 0.4);
        transition: all 0.3s ease;
    }
    [data-testid="baseButton-secondary"]:hover {
        background-color: #B38370 !important;
        transform: translateY(-2px);
    }
    
    /* Input Boxes/Text areas with organic radius */
    .stTextArea textarea {
        border-radius: 15px !important;
        border: 1px solid #DB8A74 !important;
        background-color: #FAEDED !important;
        color: #3A3836 !important;
        padding: 1rem !important;
    }
    .stTextArea textarea:focus {
        box-shadow: 0 0 8px rgba(219, 138, 116, 0.6) !important;
    }
    
    /* Ensure markdown and regular text display correct color */
    .stMarkdown, .stText, p, li {
        color: #3A3836 !important;
    }
</style>
""", unsafe_allow_html=True)

st.title("📽️ Script to Presentation")
st.write("Convert your scripts to beautifully formatted PowerPoint slides.")

st.markdown("""
### Formatting instructions:
- Separate each slide using an **empty line** (double enter).
- The **first line** of each block will be the Slide Title.
- **Subsequent lines** will be the Bullet Points.
""")

input_method = st.radio("Choose input method:", ("Paste Text", "Upload File (.txt)"))

script_text = ""

if input_method == "Paste Text":
    script_text = st.text_area(
        "Paste your script here:", 
        height=300, 
        placeholder="Introduction Slide\nWelcome to the presentation\nToday we discuss AI\n\nHow AI works\nMachine Learning basics\nNeural Networks"
    )
else:
    uploaded_file = st.file_uploader("Upload script (.txt)", type=['txt'])
    if uploaded_file is not None:
        script_text = uploaded_file.getvalue().decode("utf-8")
        st.text_area("Preview (read-only):", script_text, height=300, disabled=True)

if st.button("Generate Slides 🚀", type="primary"):
    if script_text.strip():
        with st.spinner("Generating presentation..."):
            try:
                prs = create_presentation(script_text)
                
                # Save presentation to a BytesIO object
                binary_output = BytesIO()
                prs.save(binary_output)
                binary_output.seek(0)
                
                st.success("Presentation generated successfully!")
                
                st.download_button(
                    label="📥 Download Presentation (.pptx)",
                    data=binary_output,
                    file_name="presentation.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )
            except Exception as e:
                st.error(f"An error occurred: {e}")
    else:
        st.warning("Please provide a script before generating slides.")
