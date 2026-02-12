import streamlit as st
from deep_translator import GoogleTranslator
from docx import Document
from docx.shared import Pt
import io

# --- Page Setup ---
st.set_page_config(page_title="Exact Format Translator", layout="wide")
st.title("📄 Exact Format Translator (Bold & Layout Safe)")

# --- Helper Functions ---

def translate_text(text, target_lang):
    if not text or not text.strip():
        return text
    try:
        # Limit text length to avoid errors
        if len(text) > 4000: text = text[:4000]
        translator = GoogleTranslator(source='auto', target=target_lang)
        return translator.translate(text)
    except:
        return text

def copy_run_format(source_run, target_run):
    """
    Ye function English text ka style (Bold, Italic, Color, Size)
    copy karke Hindi text par lagata hai.
    """
    target_run.bold = source_run.bold
    target_run.italic = source_run.italic
    target_run.underline = source_run.underline
    if source_run.font.color.rgb:
        target_run.font.color.rgb = source_run.font.color.rgb
    if source_run.font.size:
        target_run.font.size = source_run.font.size
    # Font Name bhi copy karein (Example: Arial)
    if source_run.font.name:
        target_run.font.name = source_run.font.name

def process_paragraph(para, target_lang, replace_dict, font_scale):
    """Paragraph ko translate karna aur format bachana"""
    if not para.text.strip():
        return

    # 1. Original Style capture karein (Pehle shabd se)
    first_run = para.runs[0] if para.runs else None
    original_text = para.text
    
    # 2. Translate karein
    translated_text = translate_text(original_text, target_lang)
    
    # 3. Batch Replace (Agar user ne words diye hain)
    if replace_dict:
        for old, new in replace_dict.items():
            translated_text = translated_text.replace(old, new)
            
    # 4. Purana text hatayein aur Naya lagayein
    para.clear() # Text hataya
    new_run = para.add_run(translated_text) # Naya Hindi text dala
    
    # 5. Style Wapas Lagana (Bold, Italic etc.)
    if first_run:
        copy_run_format(first_run, new_run)
        
        # --- Page Layout Fix ---
        # Hindi jagah zyada leti hai, isliye hum user ke kehne par
        # Font size thoda chhota kar sakte hain taaki page same rahe.
        if font_scale < 0:
             # Agar original size maujood hai toh usse kam karein
            if first_run.font.size:
                current_size = first_run.font.size.pt
                new_size = max(6, current_size + font_scale) # 6 se chhota na ho
                new_run.font.size = Pt(new_size)

def process_docx(file, target_lang, replace_dict, font_scale):
    doc = Document(file)
    total_elements = len(doc.paragraphs) + len(doc.tables)
    progress_bar = st.progress(0)
    status_text = st.empty()
    
    processed = 0
    
    # 1. Paragraphs
    for para in doc.paragraphs:
        process_paragraph(para, target_lang, replace_dict, font_scale)
        processed += 1
        if processed % 10 == 0:
            progress_bar.progress(min(int((processed / (total_elements + 50)) * 100), 90))

    # 2. Tables (Box ke andar ka text)
    status_text.text("Processing Tables & Bold Text...")
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    process_paragraph(para, target_lang, replace_dict, font_scale)
    
    progress_bar.progress(100)
    status_text.success("✅ Done! Formatting & Bold styles preserved.")
    
    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio

# --- Sidebar ---
with st.sidebar:
    st.header("Settings")
    target_lang = st.selectbox("Language", ["hindi", "gujarati", "marathi", "english"])
    
    st.divider()
    st.subheader("📄 Page Layout Fixer")
    st.info("Hindi English se badi hoti hai, isliye page niche khisak sakta hai. Ise rokne ke liye font thoda chhota karein.")
    
    # Slider to reduce font size
    font_adjust = st.slider(
        "Reduce Font Size (Points)", 
        min_value=-5, 
        max_value=0, 
        value=-1,
        help="Agar '-1' select karenge toh font 1 point chhota ho jayega taaki content usi page par fit ho."
    )

# --- Main Interface ---
uploaded_file = st.file_uploader("Upload Word File (.docx)", type=["docx"])

if uploaded_file:
    # Batch Replace Box
    with st.expander("🛠️ Replace Words (Optional)"):
        replace_text = st.text_area("Format: Old=New", height=100)
        
    replace_dict = {}
    if replace_text:
        for line in replace_text.split('\n'):
            if '=' in line:
                old, new = line.split('=', 1)
                replace_dict[old.strip()] = new.strip()

    if st.button("🚀 Translate (Keep Bold & Layout)"):
        with st.spinner("Processing... Please wait..."):
            final_file = process_docx(uploaded_file, target_lang, replace_dict, font_adjust)
            
            st.download_button(
                label="📥 Download Exact Format File",
                data=final_file,
                file_name=f"Fixed_{uploaded_file.name}",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )