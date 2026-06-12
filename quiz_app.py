import streamlit as st
import datetime
import requests
import time
import io
import re
import html
import mimetypes
import os
import google.generativeai as genai
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from docx import Document
from docx.shared import Pt, RGBColor

# Explicitly register MIME types to resolve Windows-specific registry mapping issues
mimetypes.add_type("application/vnd.openxmlformats-officedocument.wordprocessingml.document", ".docx")
mimetypes.add_type("application/pdf", ".pdf")

# =========================
# 🎨 Global Styling
st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@400;600;800;900&family=Inter:wght@300;400;500;600;700&display=swap');

    /* Main App Background & Font Override */
    .stApp {
        background: radial-gradient(circle at 15% 20%, rgba(99, 102, 241, 0.15) 0%, transparent 45%), 
                    radial-gradient(circle at 85% 80%, rgba(244, 63, 94, 0.12) 0%, transparent 45%), 
                    #0b0f19;
        font-family: 'Inter', sans-serif !important;
        color: #f1f5f9 !important;
    }

    /* Header/Sidebar Background */
    section[data-testid="stSidebar"] {
        background-color: rgba(15, 23, 42, 0.95) !important;
        border-right: 1px solid rgba(255, 255, 255, 0.08) !important;
    }

    /* Typography styles */
    h1, h2, h3 {
        font-family: 'Outfit', sans-serif !important;
        font-weight: 800 !important;
        color: #ffffff !important;
        letter-spacing: -0.5px;
    }

    .main-title {
        font-family: 'Outfit', sans-serif !important;
        font-size: 46px !important;
        font-weight: 900 !important;
        background: linear-gradient(135deg, #a5b4fc 0%, #f43f5e 100%);
        -webkit-background-clip: text !important;
        -webkit-text-fill-color: transparent !important;
        text-align: center !important;
        margin-bottom: 5px !important;
        letter-spacing: -1px;
        animation: fadeInDown 0.8s ease;
    }

    .sub-title {
        font-family: 'Inter', sans-serif !important;
        font-size: 18px !important;
        color: #94a3b8 !important;
        text-align: center !important;
        margin-bottom: 30px !important;
        font-weight: 400 !important;
        animation: fadeInUp 0.8s ease;
    }

    /* Labels */
    div[data-testid="stTextInput"] label,
    div[data-testid="stSelectbox"] label,
    div[data-testid="stSlider"] label,
    div[data-testid="stTextArea"] label {
        color: #e2e8f0 !important;
        font-family: 'Outfit', sans-serif !important;
        font-size: 16px !important;
        font-weight: 600 !important;
        margin-bottom: 8px !important;
        letter-spacing: 0.5px;
    }

    /* Form Input fields (inputs, selectboxes, textareas) */
    div[data-testid="stTextInput"] input {
        background-color: rgba(15, 23, 42, 0.6) !important;
        border: 1px solid rgba(255, 255, 255, 0.1) !important;
        color: #f1f5f9 !important;
        border-radius: 12px !important;
        font-size: 16px !important;
        padding: 12px 16px !important;
        transition: all 0.3s ease !important;
    }
    div[data-testid="stTextInput"] input:focus {
        border-color: #6366f1 !important;
        box-shadow: 0 0 0 2px rgba(99, 102, 241, 0.25) !important;
    }

    /* Styling Streamlit selectbox */
    div[data-testid="stSelectbox"] > div {
        border-radius: 12px !important;
    }
    div[data-testid="stSelectbox"] [data-baseweb="select"] {
        background-color: rgba(15, 23, 42, 0.6) !important;
        border: 1px solid rgba(255, 255, 255, 0.1) !important;
        border-radius: 12px !important;
        color: #f1f5f9 !important;
    }

    /* Styling Slider */
    div[data-testid="stSlider"] {
        padding-top: 10px !important;
        padding-bottom: 10px !important;
    }
    div[data-testid="stSlider"] [data-testid="stThumbValue"] {
        color: #ffffff !important;
        background-color: #6366f1 !important;
        font-family: 'Outfit', sans-serif !important;
        font-weight: 700 !important;
        font-size: 14px !important;
        border-radius: 6px !important;
        padding: 2px 6px !important;
    }
    div[data-testid="stSlider"] [role="slider"] {
        background-color: #6366f1 !important;
        border: 2px solid #ffffff !important;
        box-shadow: 0 0 10px rgba(99, 102, 241, 0.5) !important;
    }
    div[data-testid="stSlider"] div[role="presentation"] > div {
        background-color: rgba(255, 255, 255, 0.1) !important;
    }
    div[data-testid="stSlider"] [data-testid="stSliderTickBar"] + div > div > div {
        background: linear-gradient(90deg, #6366f1 0%, #f43f5e 100%) !important;
    }

    /* Styling Text Area */
    div[data-testid="stTextArea"] textarea {
        background-color: #f8fafc !important;
        border: 2px solid #6366f1 !important;
        color: #111827 !important;
        font-family: 'Consolas', 'Courier New', Courier, monospace !important;
        font-size: 17px !important;
        font-weight: 550 !important;
        border-radius: 12px !important;
        padding: 18px !important;
        line-height: 1.6 !important;
        box-shadow: inset 0 2px 10px rgba(0, 0, 0, 0.15) !important;
    }

    /* Buttons Styling */
    div.stButton > button,
    div.stDownloadButton > button {
        font-family: 'Outfit', sans-serif !important;
        font-size: 16px !important;
        font-weight: 700 !important;
        border-radius: 12px !important;
        padding: 12px 24px !important;
        background: linear-gradient(135deg, #6366f1 0%, #f43f5e 100%) !important;
        color: #ffffff !important;
        border: none !important;
        box-shadow: 0 4px 20px rgba(99, 102, 241, 0.35) !important;
        width: 100% !important;
        transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1) !important;
    }

    div.stButton > button:hover,
    div.stDownloadButton > button:hover {
        transform: translateY(-2px) !important;
        box-shadow: 0 6px 24px rgba(99, 102, 241, 0.55) !important;
        color: #ffffff !important;
    }

    div.stButton > button:active,
    div.stDownloadButton > button:active {
        transform: translateY(1px) !important;
    }

    /* Logout Sidebar Button styling */
    section[data-testid="stSidebar"] div.stButton > button {
        background: rgba(244, 63, 94, 0.1) !important;
        color: #f43f5e !important;
        border: 1px solid rgba(244, 63, 94, 0.3) !important;
        box-shadow: none !important;
        width: 100% !important;
        padding: 8px 16px !important;
    }
    section[data-testid="stSidebar"] div.stButton > button:hover {
        background: rgba(244, 63, 94, 0.25) !important;
        border-color: #f43f5e !important;
        color: #ffffff !important;
        transform: none !important;
    }

    /* Custom History Card UI in sidebar */
    .history-card {
        background: rgba(255, 255, 255, 0.03) !important;
        border-left: 3px solid #6366f1 !important;
        border-radius: 8px !important;
        padding: 12px !important;
        margin-bottom: 12px !important;
        transition: all 0.3s ease;
    }
    .history-card:hover {
        background: rgba(255, 255, 255, 0.06) !important;
        transform: translateX(2px);
    }
    .history-card-title {
        font-weight: 700 !important;
        color: #f1f5f9 !important;
        font-size: 14px !important;
        margin-bottom: 4px !important;
    }
    .history-card-meta {
        color: #94a3b8 !important;
        font-size: 11px !important;
        margin-bottom: 2px !important;
    }

    /* Alerts styling */
    div[data-testid="stAlert"] {
        background-color: rgba(244, 63, 94, 0.1) !important;
        color: #f43f5e !important;
        border: 1px solid rgba(244, 63, 94, 0.2) !important;
        border-radius: 12px !important;
    }
    div[data-testid="stAlert"] p {
        color: #fca5a5 !important;
        font-size: 15px !important;
    }

    /* Success logs */
    div[data-testid="stNotification"] {
        background-color: rgba(16, 185, 129, 0.1) !important;
        color: #10b981 !important;
        border: 1px solid rgba(16, 185, 129, 0.2) !important;
        border-radius: 12px !important;
    }

    /* Animations */
    @keyframes fadeInDown {
        from {
            opacity: 0;
            transform: translateY(-20px);
        }
        to {
            opacity: 1;
            transform: translateY(0);
        }
    }
    @keyframes fadeInUp {
        from {
            opacity: 0;
            transform: translateY(20px);
        }
        to {
            opacity: 1;
            transform: translateY(0);
        }
    }
    </style>
""", unsafe_allow_html=True)

# 🎓 Function to generate quiz using Google Gemini API
def generate_quiz(topic, num_questions, q_type, api_key):
    genai.configure(api_key=api_key)
    prompt = f"""
    Generate {num_questions} {q_type} quiz questions on the topic "{topic}".
    Provide correct answers too.
    """
    model = genai.GenerativeModel("gemini-3.5-flash")
    response = model.generate_content(prompt)
    return response.text

# 🎓 Function to generate quiz using Hugging Face Serverless API
def generate_quiz_hf(topic, num_questions, q_type, hf_token):
    API_URL = "https://router.huggingface.co/v1/chat/completions"
    headers = {
        "Content-Type": "application/json"
    }
    if hf_token:
        headers["Authorization"] = f"Bearer {hf_token}"
    
    payload = {
        "model": "Qwen/Qwen2.5-72B-Instruct",
        "messages": [
            {"role": "system", "content": "You are a professional quiz maker. Create quizzes matching the instructions exactly. output markdown formatting."},
            {"role": "user", "content": f"Generate {num_questions} {q_type} quiz questions on the topic \"{topic}\". Provide correct answers too."}
        ],
        "max_tokens": 1500,
        "temperature": 0.7
    }
    
    # Retry loop to handle model loading states gracefully
    for attempt in range(5):
        try:
            response = requests.post(API_URL, headers=headers, json=payload)
            if response.status_code == 200:
                result = response.json()
                if "choices" in result and len(result["choices"]) > 0:
                    return result["choices"][0]["message"].get("content", "")
                return str(result)
            elif response.status_code == 503: # Model loading
                err_data = response.json()
                wait_time = err_data.get("estimated_time", 20.0)
                # Sleep briefly and retry
                time.sleep(min(wait_time, 5))
                continue
            else:
                raise Exception(f"Hugging Face API Error ({response.status_code}): {response.text}")
        except requests.exceptions.ConnectionError as ce:
            if attempt == 4:
                raise ce
            time.sleep(2)
            
    raise Exception("Model is taking too long to load on Hugging Face. Please try again in a moment.")

# 📄 Function to convert Markdown quiz to high-contrast PDF
def create_quiz_pdf(topic, text_content):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=letter,
        rightMargin=54,
        leftMargin=54,
        topMargin=54,
        bottomMargin=54
    )
    
    styles = getSampleStyleSheet()
    
    # Custom heading and body styles matching the premium brand
    title_style = ParagraphStyle(
        name='QuizDocTitle',
        parent=styles['Heading1'],
        fontName='Helvetica-Bold',
        fontSize=22,
        leading=26,
        textColor=colors.HexColor('#6366f1'),
        spaceAfter=6,
        keepWithNext=True
    )
    
    meta_style = ParagraphStyle(
        name='QuizDocMeta',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=10,
        leading=14,
        textColor=colors.HexColor('#64748b'),
        spaceAfter=20,
        keepWithNext=True
    )
    
    heading1_style = ParagraphStyle(
        name='QuizDocH1',
        parent=styles['Heading1'],
        fontName='Helvetica-Bold',
        fontSize=16,
        leading=20,
        textColor=colors.HexColor('#0f172a'),
        spaceBefore=14,
        spaceAfter=8,
        keepWithNext=True
    )
    
    heading2_style = ParagraphStyle(
        name='QuizDocH2',
        parent=styles['Heading2'],
        fontName='Helvetica-Bold',
        fontSize=13,
        leading=17,
        textColor=colors.HexColor('#1e293b'),
        spaceBefore=12,
        spaceAfter=6,
        keepWithNext=True
    )
    
    heading3_style = ParagraphStyle(
        name='QuizDocH3',
        parent=styles['Heading3'],
        fontName='Helvetica-Bold',
        fontSize=11,
        leading=15,
        textColor=colors.HexColor('#334155'),
        spaceBefore=10,
        spaceAfter=6,
        keepWithNext=True
    )

    quiz_body_style = ParagraphStyle(
        name='QuizDocBody',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=10,
        leading=14,
        textColor=colors.HexColor('#1e293b'),
        spaceAfter=4
    )
    
    story = []
    
    # Title & Metadata
    story.append(Paragraph(f"AI-Generated Quiz: {topic}", title_style))
    story.append(Paragraph(f"Generated via AI on {datetime.datetime.now().strftime('%B %d, %Y')}", meta_style))
    story.append(Spacer(1, 10))
    
    def format_text_to_html(text):
        # Escape XML characters to avoid PDF compilation errors
        escaped = html.escape(text)
        # Convert **bold** markdown to <b>bold</b> HTML tag
        bold_converted = re.sub(r'\*\*(.*?)\*\*', r'<b>\1</b>', escaped)
        # Convert *italic* markdown to <i>italic</i> HTML tag
        italic_converted = re.sub(r'\*(.*?)\*', r'<i>\1</i>', bold_converted)
        return italic_converted

    lines = text_content.split('\n')
    for line in lines:
        stripped = line.strip()
        if not stripped:
            story.append(Spacer(1, 8))
            continue
        
        if stripped.startswith('###'):
            line_text = stripped[3:].strip()
            style = heading3_style
        elif stripped.startswith('##'):
            line_text = stripped[2:].strip()
            style = heading2_style
        elif stripped.startswith('#'):
            line_text = stripped[1:].strip()
            style = heading1_style
        else:
            line_text = line # Preserve indentation spaces for options
            style = quiz_body_style
            
        formatted_line = format_text_to_html(line_text)
        # Replace leading spaces with non-breaking spaces for choices formatting
        leading_spaces = len(line_text) - len(line_text.lstrip())
        if leading_spaces > 0:
            formatted_line = "&nbsp;" * leading_spaces + formatted_line.lstrip()
            
        story.append(Paragraph(formatted_line, style))
        
    doc.build(story)
    buffer.seek(0)
    return buffer

# 📄 Function to convert Markdown quiz to styled DOCX Word Document
def create_quiz_docx(topic, text_content):
    doc = Document()
    
    # Title
    title_p = doc.add_paragraph()
    title_run = title_p.add_run(f"AI-Generated Quiz: {topic}")
    title_run.font.name = 'Arial'
    title_run.font.size = Pt(20)
    title_run.font.bold = True
    title_run.font.color.rgb = RGBColor(99, 102, 241) # Hex #6366f1
    title_p.paragraph_format.space_after = Pt(6)
    
    # Metadata
    meta_p = doc.add_paragraph()
    meta_run = meta_p.add_run(f"Generated via AI on {datetime.datetime.now().strftime('%B %d, %Y')}")
    meta_run.font.name = 'Arial'
    meta_run.font.size = Pt(10)
    meta_run.font.color.rgb = RGBColor(100, 116, 139) # Hex #64748b
    meta_p.paragraph_format.space_after = Pt(24)
    
    # Parse lines to formatting
    lines = text_content.split('\n')
    for line in lines:
        stripped = line.strip()
        if not stripped:
            doc.add_paragraph().paragraph_format.space_after = Pt(6)
            continue
            
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        
        # Check headings
        if stripped.startswith('###'):
            line_text = stripped[3:].strip()
            run = p.add_run(line_text)
            run.font.name = 'Arial'
            run.font.size = Pt(12)
            run.font.bold = True
            run.font.color.rgb = RGBColor(51, 65, 85) # Hex #334155
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(6)
        elif stripped.startswith('##'):
            line_text = stripped[2:].strip()
            run = p.add_run(line_text)
            run.font.name = 'Arial'
            run.font.size = Pt(14)
            run.font.bold = True
            run.font.color.rgb = RGBColor(30, 41, 59) # Hex #1e293b
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(6)
        elif stripped.startswith('#'):
            line_text = stripped[1:].strip()
            run = p.add_run(line_text)
            run.font.name = 'Arial'
            run.font.size = Pt(16)
            run.font.bold = True
            run.font.color.rgb = RGBColor(15, 23, 42) # Hex #0f172a
            p.paragraph_format.space_before = Pt(14)
            p.paragraph_format.space_after = Pt(8)
        else:
            # Check leading space to keep indentation
            leading_spaces = len(line) - len(line.lstrip())
            p.paragraph_format.left_indent = Pt(leading_spaces * 4) # Basic indentation
            
            # Simple bold parsing: split by **
            parts = line.split('**')
            for idx, part in enumerate(parts):
                run = p.add_run(part)
                run.font.name = 'Arial'
                run.font.size = Pt(10.5)
                if idx % 2 == 1:
                    run.font.bold = True
                    
    # Save to BytesIO
    # Save to BytesIO
    file_stream = io.BytesIO()
    doc.save(file_stream)
    file_stream.seek(0)
    return file_stream

# =========================
# 🔑 Simple Username Login
if "user" not in st.session_state:
    st.markdown('<div class="main-title">✨ Quiz Portal</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-title">Sign in to generate customized AI-powered quizzes</div>', unsafe_allow_html=True)

    username = st.text_input("", placeholder="Type your name here...")

    if st.button("Login"):
        if username.strip():
            st.session_state["user"] = username.strip()
            st.session_state["history"] = []
            st.rerun()
        else:
            st.error("⚠️ Please enter a valid name.")

# =========================
# 👤 Main App after login
else:
    st.sidebar.success(f"Welcome {st.session_state['user']} 🎉")
    if st.sidebar.button("Logout"):
        st.session_state.clear()
        st.rerun()

    st.sidebar.markdown("---")
    st.sidebar.subheader("🤖 AI Model Settings")
    
    # Toggle model engine
    ai_engine = st.sidebar.selectbox(
        "Select AI Engine",
        ["Hugging Face (Free & Keyless)", "Google Gemini"],
        index=0
    )
    
    if ai_engine == "Hugging Face (Free & Keyless)":
        # Text input for custom HF Token
        user_token = st.sidebar.text_input(
            "Enter Hugging Face Token (Optional)",
            value=st.session_state.get("hf_token", ""),
            type="password",
            placeholder="Optional (leaves keyless)"
        )
        if user_token != st.session_state.get("hf_token", ""):
            st.session_state["hf_token"] = user_token.strip()
            
        st.sidebar.markdown(
            "[🔑 Get a Free Hugging Face Token](https://huggingface.co/settings/tokens)",
            unsafe_allow_html=True
        )
        
        # Load Hugging Face Token fallbacks (st.secrets -> os.environ -> hardcoded user token)
        sidebar_token = st.session_state.get("hf_token", "").strip()
        secrets_token = ""
        try:
            secrets_token = st.secrets.get("HF_TOKEN", "")
            if secrets_token is None:
                secrets_token = ""
        except Exception:
            pass
            
        env_token = os.environ.get("HF_TOKEN", "")
        default_token = "" # Pre-configured token
        
        hf_token_to_use = (
            sidebar_token if sidebar_token else 
            (secrets_token if secrets_token else 
             (env_token if env_token else default_token))
        )
        
    else:
        # Text input for custom Gemini API key
        user_key = st.sidebar.text_input(
            "Enter Gemini API Key (Optional)",
            value=st.session_state.get("api_key", ""),
            type="password",
            placeholder="Optional (uses fallback)"
        )
        if user_key != st.session_state.get("api_key", ""):
            st.session_state["api_key"] = user_key.strip()
            
        st.sidebar.markdown(
            "[🔑 Get a Free Gemini API Key](https://aistudio.google.com/)",
            unsafe_allow_html=True
        )
        
        # Load Gemini API Key fallbacks (st.secrets -> os.environ -> default developer key)
        sidebar_key = st.session_state.get("api_key", "").strip()
        secrets_key = ""
        try:
            secrets_key = st.secrets.get("GEMINI_API_KEY", "")
            if secrets_key is None:
                secrets_key = ""
        except Exception:
            pass
            
        env_key = os.environ.get("GEMINI_API_KEY", "")
        default_key = "" # Fallback developer key
        
        gemini_key_to_use = (
            sidebar_key if sidebar_key else 
            (secrets_key if secrets_key else 
             (env_key if env_key else default_key))
        )

    # Big title with color
    st.markdown('<div class="main-title">🎓 AI Quiz Generator</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-title">Generate quizzes on any topic using Google Gemini or Hugging Face AI</div>', unsafe_allow_html=True)

    topic = st.text_input("Enter a topic (e.g., Photosynthesis, Python Basics):")
    num_q = st.slider("Number of Questions", 3, 10, 5)
    q_type = st.selectbox("Question Type", ["MCQ", "Short Answer", "Mixed"])

    # Generate button
    if st.button("Generate Quiz"):
        if not topic.strip():
            st.error("⚠️ Please enter a topic.")
        else:
            with st.spinner(f"Generating quiz via {ai_engine}..."):
                try:
                    if ai_engine == "Hugging Face (Free & Keyless)":
                        quiz = generate_quiz_hf(topic, num_q, q_type, hf_token_to_use)
                    else:
                        quiz = generate_quiz(topic, num_q, q_type, gemini_key_to_use)
                        
                    st.session_state["generated_quiz"] = quiz
                    st.session_state["generated_topic"] = topic
                    
                    # Pre-generate export files in memory (BytesIO) to prevent Streamlit download rerun mismatch issues
                    st.session_state["generated_pdf"] = create_quiz_pdf(topic, quiz)
                    st.session_state["generated_docx"] = create_quiz_docx(topic, quiz)

                    # Log activity
                    st.session_state["history"].append({
                        "user": st.session_state["user"],
                        "topic": topic,
                        "questions": num_q,
                        "type": q_type,
                        "timestamp": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    })
                    st.rerun()

                except Exception as e:
                    # Provide user-friendly instructions on model API errors
                    error_msg = str(e)
                    is_network_err = (
                        "connection" in error_msg.lower() or 
                        "resolution" in error_msg.lower() or 
                        "getaddrinfo" in error_msg.lower() or
                        "unreachable" in error_msg.lower() or
                        "max retries exceeded" in error_msg.lower()
                    )
                    
                    if is_network_err:
                        st.error("⚠️ **Network Connection Error / API Unreachable**\n\nThe application failed to connect to the AI model servers. Please check your internet connection or firewall settings, and try again.")
                    elif "unauthorized" in error_msg.lower() or "invalid" in error_msg.lower() or "401" in error_msg.lower() or "403" in error_msg.lower():
                        if ai_engine == "Hugging Face (Free & Keyless)":
                            st.error("⚠️ **Hugging Face Token Error / Rate Limit Reached!**\n\nPlease enter a valid Hugging Face Token in the sidebar to continue generating quizzes.")
                        else:
                            st.error("⚠️ **Invalid Gemini API Key / Quota Exhausted!**\n\nPlease enter a valid Gemini API Key in the sidebar or get a free key from Google AI Studio to continue.")
                    elif "503" in error_msg.lower():
                        st.error("⚠️ **AI Service Currently Loading**\n\nThe model is spinning up on the server. Please wait a minute and try again.")
                    else:
                        st.error(f"Error: {e}")

    # Render generated quiz and download options if a quiz has been generated
    if st.session_state.get("generated_quiz"):
        st.subheader("📘 Generated Quiz")
        st.text_area("Quiz", st.session_state["generated_quiz"], height=400)
        
        st.subheader("💾 Export Quiz")
        export_format = st.selectbox("Select Export Format", ["PDF (.pdf)", "Word Document (.docx)"])
        
        try:
            raw_topic = st.session_state["generated_topic"]
            # Format filename to Title Case, strip out bad chars, replace whitespace with underscore
            clean_topic = re.sub(r'[^a-zA-Z0-9\s_]', '', raw_topic).strip()
            clean_topic = clean_topic.title() # Ensure Title Case for proper naming
            clean_topic = re.sub(r'\s+', '_', clean_topic)
            filename_base = f"Quiz_{clean_topic}" if clean_topic else "Quiz"
            
            if export_format == "PDF (.pdf)":
                buffer_data = st.session_state.get("generated_pdf")
                if buffer_data:
                    buffer_data.seek(0)
                    file_data = buffer_data.getvalue()
                    file_size = len(file_data)
                else:
                    file_data = None
                    file_size = 0
                filename = f"{filename_base}.pdf"
                mime_type = "application/octet-stream"
            else:
                buffer_data = st.session_state.get("generated_docx")
                if buffer_data:
                    buffer_data.seek(0)
                    file_data = buffer_data.getvalue()
                    file_size = len(file_data)
                else:
                    file_data = None
                    file_size = 0
                filename = f"{filename_base}.docx"
                mime_type = "application/octet-stream"
                
            if file_data:
                # Display the generated file size in the app for debugging
                st.info(f"📁 Generated File Size: {file_size} bytes")
                st.download_button(
                    label="📥 Download Quiz",
                    data=file_data,
                    file_name=filename,
                    mime=mime_type
                )
            else:
                st.warning("⚠️ Export data not available. Please generate the quiz again.")
        except Exception as e:
            st.error(f"Failed to generate export file: {e}")

    st.sidebar.subheader("📜 Your Activity History")
    if st.session_state["history"]:
        for entry in st.session_state["history"]:
            st.sidebar.markdown(f"""
                <div class="history-card">
                    <div class="history-card-title">✨ {entry['topic']}</div>
                    <div class="history-card-meta">{entry['questions']} {entry['type']} Qs</div>
                    <div class="history-card-meta">📅 {entry['timestamp']}</div>
                </div>
            """, unsafe_allow_html=True)
    else:
        st.sidebar.write("No activity yet.")