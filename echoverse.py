import streamlit as st
import io
import base64
from datetime import datetime
import re
import random
from gtts import gTTS
import tempfile
import os
import docx
import json
import hashlib
from googletrans import Translator
try:
    from pptx import Presentation
    PPTX_AVAILABLE = True
except ImportError:
    PPTX_AVAILABLE = False

# Set page configuration
st.set_page_config(
    page_title="EchoVerse - AI Audiobook Creator",
    page_icon="🎧",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for styling
st.markdown("""
<style>
    /* Main background gradient */
    .stApp {
        background: linear-gradient(135deg, #f5f7fa 0%, #c3cfe2 100%);
    }
    
    /* Headers with gradient text */
    .main-header {
        font-size: 3.5rem;
        text-align: center;
        margin-bottom: 1.5rem;
        font-weight: 800;
        background: linear-gradient(45deg, #1f77b4, #ff7f0e, #2ca02c);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        text-shadow: 0px 4px 10px rgba(0,0,0,0.1);
    }
    
    .sub-header {
        font-size: 1.8rem;
        margin-bottom: 1.2rem;
        font-weight: 700;
        color: #1f77b4;
    }
    
    /* Description text */
    .description {
        font-size: 1.2rem;
        color: #2c3e50;
        margin-bottom: 2.5rem;
        line-height: 1.7;
        text-align: center;
        padding: 0 10%;
    }
    
    /* Cards with modern styling */
    .text-comparison {
        border: none;
        border-radius: 1rem;
        padding: 1.5rem;
        margin-bottom: 2rem;
        background: rgba(255, 255, 255, 0.9);
        box-shadow: 0 10px 30px rgba(0, 0, 0, 0.1);
        backdrop-filter: blur(10px);
    }
    
    .original-text {
        background: linear-gradient(135deg, #e3f2fd 0%, #bbdefb 100%);
        padding: 1.5rem;
        border-radius: 0.8rem;
        margin-bottom: 1.5rem;
        border-left: 5px solid #1f77b4;
        box-shadow: 0 5px 15px rgba(30, 119, 180, 0.2);
    }
    
    .rewritten-text {
        background: linear-gradient(135deg, #e8f5e9 0%, #c8e6c9 100%);
        padding: 1.5rem;
        border-radius: 0.8rem;
        border-left: 5px solid #2ca02c;
        box-shadow: 0 5px 15px rgba(44, 160, 44, 0.2);
    }
    
    .translated-text {
        background: linear-gradient(135deg, #fce4ec 0%, #f8bbd0 100%);
        padding: 1.5rem;
        border-radius: 0.8rem;
        margin-top: 1.5rem;
        border-left: 5px solid #d62728;
        box-shadow: 0 5px 15px rgba(214, 39, 40, 0.2);
    }
    
    /* Audio container with gradient */
    .audio-container {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        padding: 2rem;
        border-radius: 1rem;
        margin-top: 2rem;
        color: white;
        box-shadow: 0 15px 35px rgba(118, 75, 162, 0.3);
    }
    
    /* File uploader styling */
    .file-uploader {
        background: rgba(255, 255, 255, 0.9);
        padding: 1.5rem;
        border-radius: 1rem;
        border: 2px dashed #1f77b4;
        margin-bottom: 1.5rem;
        transition: all 0.3s ease;
    }
    
    .file-uploader:hover {
        background: rgba(255, 255, 255, 1);
        border-color: #ff7f0e;
        transform: translateY(-3px);
    }
    
    /* Language badges */
    .language-badge {
        display: inline-block;
        padding: 0.4rem 0.8rem;
        border-radius: 2rem;
        background: linear-gradient(45deg, #4CAF50, #2E8B57);
        color: white;
        font-size: 0.9rem;
        margin-left: 0.5rem;
        font-weight: bold;
        box-shadow: 0 4px 10px rgba(76, 175, 80, 0.3);
    }
    
    /* Alert boxes */
    .warning-box {
        background: linear-gradient(135deg, #fff3cd 0%, #ffeaa7 100%);
        border: none;
        border-radius: 0.8rem;
        padding: 1.2rem;
        margin-bottom: 1.5rem;
        color: #856404;
        box-shadow: 0 5px 15px rgba(255, 227, 205, 0.3);
        border-left: 5px solid #ffc107;
    }
    
    .info-box {
        background: linear-gradient(135deg, #d1ecf1 0%, #bee5eb 100%);
        border: none;
        border-radius: 0.8rem;
        padding: 1.2rem;
        margin-bottom: 1.5rem;
        color: #0c5460;
        box-shadow: 0 5px 15px rgba(209, 236, 241, 0.3);
        border-left: 5px solid #17a2b8;
    }
    
    .success-box {
        background: linear-gradient(135deg, #d4edda 0%, #c3e6cb 100%);
        border: none;
        border-radius: 0.8rem;
        padding: 1.2rem;
        margin-bottom: 1.5rem;
        color: #155724;
        box-shadow: 0 5px 15px rgba(212, 237, 218, 0.3);
        border-left: 5px solid #28a745;
    }
    
    /* Button styling */
    .stButton > button {
        background: linear-gradient(45deg, #1f77b4, #ff7f0e);
        color: white;
        border: none;
        padding: 0.8rem 1.8rem;
        border-radius: 2rem;
        font-weight: bold;
        transition: all 0.3s ease;
        box-shadow: 0 5px 15px rgba(31, 119, 180, 0.4);
    }
    
    .stButton > button:hover {
        transform: translateY(-3px);
        box-shadow: 0 8px 20px rgba(31, 119, 180, 0.6);
        background: linear-gradient(45deg, #ff7f0e, #1f77b4);
    }
    
    /* Secondary button */
    .stButton > button[kind="secondary"] {
        background: linear-gradient(45deg, #6c757d, #495057);
        box-shadow: 0 5px 15px rgba(108, 117, 125, 0.4);
    }
    
    .stButton > button[kind="secondary"]:hover {
        box-shadow: 0 8px 20px rgba(108, 117, 125, 0.6);
        background: linear-gradient(45deg, #495057, #6c757d);
    }
    
    /* Project cards */
    .project-card {
        background: rgba(255, 255, 255, 0.95);
        border-radius: 1rem;
        padding: 1.5rem;
        margin-bottom: 1.5rem;
        box-shadow: 0 8px 25px rgba(0, 0, 0, 0.1);
        border-left: 5px solid #1f77b4;
        transition: all 0.3s ease;
    }
    
    .project-card:hover {
        transform: translateY(-5px);
        box-shadow: 0 12px 30px rgba(0, 0, 0, 0.15);
    }
    
    /* Login container */
    .login-container {
        max-width: 450px;
        margin: 3rem auto;
        padding: 2.5rem;
        background: rgba(255, 255, 255, 0.95);
        border-radius: 1.5rem;
        box-shadow: 0 20px 40px rgba(0, 0, 0, 0.15);
        backdrop-filter: blur(10px);
    }
    
    /* Tab styling */
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
    }
    
    .stTabs [data-baseweb="tab"] {
        height: 50px;
        white-space: pre-wrap;
        background: linear-gradient(135deg, #e9ecef 0%, #dee2e6 100%);
        border-radius: 1rem 1rem 0 0;
        gap: 8px;
        padding: 10px 20px;
        font-weight: 600;
    }
    
    .stTabs [aria-selected="true"] {
        background: linear-gradient(135deg, #1f77b4 0%, #ff7f0e 100%) !important;
        color: white !important;
    }
    
    /* Sidebar styling */
    .css-1d391kg {
        background: linear-gradient(135deg, #f8f9fa 0%, #e9ecef 100%);
    }
    
    /* Text area styling */
    .stTextArea textarea {
        border-radius: 0.8rem;
        border: 2px solid #dee2e6;
        transition: all 0.3s ease;
    }
    
    .stTextArea textarea:focus {
        border-color: #1f77b4;
        box-shadow: 0 0 0 0.2rem rgba(31, 119, 180, 0.25);
    }
    
    /* Select box styling */
    .stSelectbox div {
        border-radius: 0.8rem;
    }
    
    /* Animation for audio player */
    @keyframes pulse {
        0% { transform: scale(1); }
        50% { transform: scale(1.05); }
        100% { transform: scale(1); }
    }
    
    .audio-container {
        animation: pulse 2s infinite;
    }
    
    /* Custom scrollbar */
    ::-webkit-scrollbar {
        width: 8px;
    }
    
    ::-webkit-scrollbar-track {
        background: #f1f1f1;
        border-radius: 10px;
    }
    
    ::-webkit-scrollbar-thumb {
        background: linear-gradient(45deg, #1f77b4, #ff7f0e);
        border-radius: 10px;
    }
    
    ::-webkit-scrollbar-thumb:hover {
        background: linear-gradient(45deg, #ff7f0e, #1f77b4);
    }
</style>
""", unsafe_allow_html=True)

# Initialize translator
translator = Translator()

# User authentication functions
def initialize_users():
    if 'users' not in st.session_state:
        st.session_state.users = {}
    
    # Load users from file if exists
    try:
        if os.path.exists('users.json'):
            with open('users.json', 'r') as f:
                st.session_state.users = json.load(f)
    except:
        pass

def save_users():
    try:
        with open('users.json', 'w') as f:
            json.dump(st.session_state.users, f)
    except:
        pass

def hash_password(password):
    return hashlib.sha256(password.encode()).hexdigest()

def register_user(username, password):
    if username in st.session_state.users:
        return False
    st.session_state.users[username] = {
        'password_hash': hash_password(password),
        'projects': []
    }
    save_users()
    return True

def authenticate_user(username, password):
    if username in st.session_state.users:
        return st.session_state.users[username]['password_hash'] == hash_password(password)
    return False

def save_project(username, project_data):
    if username in st.session_state.users:
        project_id = datetime.now().strftime("%Y%m%d_%H%M%S")
        project_data['id'] = project_id
        project_data['created_at'] = datetime.now().isoformat()
        st.session_state.users[username]['projects'].append(project_data)
        
        # Keep only the last 10 projects
        if len(st.session_state.users[username]['projects']) > 10:
            st.session_state.users[username]['projects'] = st.session_state.users[username]['projects'][-10:]
        
        save_users()
        return project_id
    return None

def get_user_projects(username):
    if username in st.session_state.users:
        return st.session_state.users[username]['projects']
    return []

def delete_project(username, project_id):
    if username in st.session_state.users:
        st.session_state.users[username]['projects'] = [
            p for p in st.session_state.users[username]['projects'] if p['id'] != project_id
        ]
        save_users()
        return True
    return False

# Function to extract text from different file types
def extract_text_from_file(uploaded_file):
    text = ""
    file_type = uploaded_file.name.split('.')[-1].lower()
    
    try:
        if file_type == 'txt':
            text = str(uploaded_file.read(), "utf-8")
        elif file_type in ['doc', 'docx']:
            doc = docx.Document(io.BytesIO(uploaded_file.read()))
            text = "\n".join([paragraph.text for paragraph in doc.paragraphs])
        elif file_type in ['ppt', 'pptx'] and PPTX_AVAILABLE:
            prs = Presentation(io.BytesIO(uploaded_file.read()))
            text = ""
            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        text += shape.text + "\n"
        else:
            st.error(f"Unsupported file type: {file_type}")
            return None
    except Exception as e:
        st.error(f"Error reading file: {str(e)}")
        return None
    
    return text

# Function to translate text to target language
def translate_text(text, target_lang):
    try:
        if target_lang == "English (US)":
            return text, "en"
        
        # Map language names to language codes
        lang_map = {
            "Hindi": "hi",
            "Telugu": "te"
        }
        
        lang_code = lang_map[target_lang]
        
        # Translate the text
        translated = translator.translate(text, dest=lang_code)
        return translated.text, lang_code
        
    except Exception as e:
        st.error(f"Translation error: {str(e)}")
        return text, "en"  # Fallback to English

# Function to rewrite text with different tones
def rewrite_text(text, tone):
    if tone == "Neutral":
        return text
    
    elif tone == "Suspenseful":
        sentences = text.split('.')
        rewritten = []
        
        for sentence in sentences:
            if sentence.strip():
                if random.random() > 0.7:
                    sentence = "Little did they know, " + sentence.lower()
                if random.random() > 0.8 and len(sentence) > 20:
                    sentence = sentence + "... suddenly"
                if random.random() > 0.6:
                    sentence = sentence.replace(" quickly", " with bated breath")
                    sentence = sentence.replace(" immediately", " in the blink of an eye")
                
                rewritten.append(sentence)
        
        return '. '.join(rewritten)
    
    elif tone == "Inspiring":
        sentences = text.split('.')
        rewritten = []
        
        inspirational_phrases = [
            "Remarkably, ", "Against all odds, ", "In an inspiring turn of events, ",
            "With great determination, ", "Against the challenges, ", "In a truly uplifting way, "
        ]
        
        for sentence in sentences:
            if sentence.strip():
                if random.random() > 0.7:
                    sentence = random.choice(inspirational_phrases) + sentence.lower()
                if random.random() > 0.6:
                    sentence = sentence.replace(" good", " exceptional")
                    sentence = sentence.replace(" important", " crucial")
                    sentence = sentence.replace(" big", " monumental")
                
                rewritten.append(sentence)
        
        return '. '.join(rewritten)
    
    elif tone == "Humorous":
        sentences = text.split('.')
        rewritten = []
        
        funny_phrases = [
            "Hilariously, ", "In a comical twist, ", "You won't believe this, but ",
            "Funny enough, ", "As luck would have it, "
        ]
        
        for sentence in sentences:
            if sentence.strip():
                if random.random() > 0.6:
                    sentence = random.choice(funny_phrases) + sentence.lower()
                if random.random() > 0.5:
                    sentence = sentence.replace(" serious", " absurdly serious")
                    sentence = sentence.replace(" problem", " hilarious problem")
                    sentence = sentence.replace(" difficult", " laughably difficult")
                
                rewritten.append(sentence)
        
        return '. '.join(rewritten)
    
    elif tone == "Professional":
        sentences = text.split('.')
        rewritten = []
        
        professional_phrases = [
            "According to industry standards, ", "Based on comprehensive analysis, ",
            "From a strategic perspective, ", "In accordance with best practices, "
        ]
        
        for sentence in sentences:
            if sentence.strip():
                if random.random() > 0.5:
                    sentence = random.choice(professional_phrases) + sentence.lower()
                if random.random() > 0.6:
                    sentence = sentence.replace(" good", " optimal")
                    sentence = sentence.replace(" important", " mission-critical")
                    sentence = sentence.replace(" big", " significant")
                    sentence = sentence.replace(" help", " facilitate")
                
                rewritten.append(sentence)
        
        return '. '.join(rewritten)
    
    elif tone == "Dramatic":
        sentences = text.split('.')
        rewritten = []
        
        dramatic_phrases = [
            "In a stunning revelation, ", "With earth-shattering implications, ",
            "In a moment that would change everything, ", "Against all expectations, "
        ]
        
        for sentence in sentences:
            if sentence.strip():
                if random.random() > 0.7:
                    sentence = random.choice(dramatic_phrases) + sentence.lower()
                if random.random() > 0.6:
                    sentence = sentence.replace(" important", " critically important")
                    sentence = sentence.replace(" big", " monumental")
                    sentence = sentence.replace(" change", " transformative change")
                
                rewritten.append(sentence)
        
        return '. '.join(rewritten)
    
    return text

# Function to generate audio from text
def generate_audio(text, lang_code, filename="audio_output.mp3"):
    try:
        # Create a temporary file with a unique name
        temp_dir = tempfile.gettempdir()
        temp_file_path = os.path.join(temp_dir, f"echoverse_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.mp3")
        
        # Generate speech and save to temporary file
        tts = gTTS(text=text, lang=lang_code, slow=False)
        tts.save(temp_file_path)
        
        # Read the file data
        with open(temp_file_path, 'rb') as f:
            audio_data = f.read()
        
        # Clean up - try to delete the temporary file
        try:
            os.unlink(temp_file_path)
        except:
            pass  # Ignore errors when deleting temp file
        
        return audio_data
    except Exception as e:
        st.error(f"Error generating audio: {str(e)}")
        return None

# Function to create a download link
def create_download_link(data, filename, link_text):
    b64 = base64.b64encode(data).decode()
    href = f'<a href="data:application/octet-stream;base64,{b64}" download="{filename}">{link_text}</a>'
    return href

# Login/Register page
def show_auth_page():
    st.markdown('<h1 class="main-header">EchoVerse</h1>', unsafe_allow_html=True)
    st.markdown('<p class="description">Transform your text into expressive audiobooks with customizable tone and voice</p>', unsafe_allow_html=True)
    
    tab1, tab2 = st.tabs(["🔐 Login", "📝 Register"])
    
    with tab1:
        st.markdown('<div class="login-container">', unsafe_allow_html=True)
        st.subheader("Login to Your Account")
        with st.form("login_form"):
            username = st.text_input("👤 Username")
            password = st.text_input("🔒 Password", type="password")
            login_btn = st.form_submit_button("🚀 Login")
            
            if login_btn:
                if authenticate_user(username, password):
                    st.session_state.logged_in = True
                    st.session_state.username = username
                    st.success("Login successful!")
                    st.rerun()
                else:
                    st.error("Invalid username or password")
        st.markdown('</div>', unsafe_allow_html=True)
    
    with tab2:
        st.markdown('<div class="login-container">', unsafe_allow_html=True)
        st.subheader("Create a New Account")
        with st.form("register_form"):
            new_username = st.text_input("👤 Choose a Username")
            new_password = st.text_input("🔒 Choose a Password", type="password")
            confirm_password = st.text_input("🔒 Confirm Password", type="password")
            register_btn = st.form_submit_button("✨ Register")
            
            if register_btn:
                if new_password != confirm_password:
                    st.error("Passwords do not match")
                elif len(new_username) < 3:
                    st.error("Username must be at least 3 characters long")
                elif len(new_password) < 6:
                    st.error("Password must be at least 6 characters long")
                else:
                    if register_user(new_username, new_password):
                        st.success("Registration successful! Please login with your new account.")
                    else:
                        st.error("Username already exists")
        st.markdown('</div>', unsafe_allow_html=True)

# Main application
def main_app():
    # Initialize session state variables
    if 'original_text' not in st.session_state:
        st.session_state.original_text = ""
    if 'rewritten_text' not in st.session_state:
        st.session_state.rewritten_text = ""
    if 'translated_text' not in st.session_state:
        st.session_state.translated_text = ""
    if 'audio_data' not in st.session_state:
        st.session_state.audio_data = None
    if 'audio_filename' not in st.session_state:
        st.session_state.audio_filename = ""
    if 'selected_language' not in st.session_state:
        st.session_state.selected_language = "English (US)"
    
    # Header with logout button
    col1, col2, col3 = st.columns([5, 1, 1])
    with col1:
        st.markdown('<h1 class="main-header">EchoVerse</h1>', unsafe_allow_html=True)
    with col2:
        st.markdown(f'<div style="text-align: center; padding: 10px; background: linear-gradient(135deg, #1f77b4 0%, #ff7f0e 100%); color: white; border-radius: 50%; width: 50px; height: 50px; line-height: 30px; font-size: 24px;">👤</div>', unsafe_allow_html=True)
    with col3:
        if st.button("🚪 Logout", type="secondary"):
            st.session_state.logged_in = False
            st.session_state.username = None
            st.rerun()
    
    st.markdown(f'<p class="description">Welcome back, <strong>{st.session_state.username}</strong>! Transform your text into expressive audiobooks with customizable tones and languages.</p>', unsafe_allow_html=True)
    
    # Show saved projects
    st.markdown("### 📂 Your Saved Projects")
    projects = get_user_projects(st.session_state.username)
    
    if projects:
        for project in reversed(projects):  # Show newest first
            with st.expander(f"🎧 Project from {datetime.fromisoformat(project['created_at']).strftime('%Y-%m-%d %H:%M')}"):
                col1, col2 = st.columns([4, 1])
                with col1:
                    st.markdown(f"**Tone:** {project['tone']} | **Language:** {project['language']}")
                    st.progress(100)  # Visual indicator of completion
                with col2:
                    if st.button("🗑️ Delete", key=f"delete_{project['id']}"):
                        delete_project(st.session_state.username, project['id'])
                        st.rerun()
                
                if st.button("🔄 Load Project", key=f"load_{project['id']}"):
                    st.session_state.original_text = project['original_text']
                    st.session_state.rewritten_text = project['rewritten_text']
                    st.session_state.translated_text = project['translated_text']
                    st.session_state.selected_language = project['language']
                    st.success("Project loaded successfully! 🎉")
    else:
        st.info("You don't have any saved projects yet. Create one below! ✨")
    
    # Main content area
    col1, col2 = st.columns([1, 1])
    
    with col1:
        st.markdown("### 📝 Original Text")
        if st.session_state.original_text:
            st.markdown(f'<div class="original-text">{st.session_state.original_text}</div>', unsafe_allow_html=True)
        else:
            st.info("No text available. Please paste text or upload a file in the sidebar. 📄")
    
    with col2:
        st.markdown("### 🎚️ Tone Selection")
        tone = st.selectbox(
            "Select a tone for your content:",
            ["Neutral", "Suspenseful", "Inspiring", "Humorous", "Professional", "Dramatic"]
        )
        
        # Add tone descriptions
        tone_descriptions = {
            "Neutral": "Straightforward and factual",
            "Suspenseful": "Mysterious and thrilling",
            "Inspiring": "Motivational and uplifting",
            "Humorous": "Funny and entertaining",
            "Professional": "Formal and business-appropriate",
            "Dramatic": "Emotional and intense"
        }
        
        st.markdown(f'<div class="info-box">💡 <strong>{tone}:</strong> {tone_descriptions[tone]}</div>', unsafe_allow_html=True)
        
        st.markdown("### 🗣️ Voice Selection")
        voice = st.selectbox(
            "Select a language/voice:",
            ["English (US)", "Hindi", "Telugu"]
        )
        
        # Store selected language in session state
        st.session_state.selected_language = voice
        
        # Add language badges
        lang_badges = {
            "English (US)": "🇺🇸 English",
            "Hindi": "🇮🇳 Hindi",
            "Telugu": "🇮🇳 Telugu"
        }
        
        st.markdown(f'<div class="language-badge">{lang_badges[voice]}</div>', unsafe_allow_html=True)
        
        # Show info for Hindi and Telugu
        if voice in ["Hindi", "Telugu"]:
            st.markdown(f"""
            <div class="info-box">
                🌍 <strong>Note:</strong> Your English text will be automatically translated to {voice} for the audio.
            </div>
            """, unsafe_allow_html=True)
        
        if st.button("🎵 Generate Audiobook", type="primary") and st.session_state.original_text:
            with st.spinner("🔄 Adapting text tone, translating, and generating audio..."):
                # Rewrite text with selected tone
                st.session_state.rewritten_text = rewrite_text(st.session_state.original_text, tone)
                
                # Translate text if needed
                translated_text, lang_code = translate_text(st.session_state.rewritten_text, voice)
                st.session_state.translated_text = translated_text
                
                # Generate audio
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                filename = f"audiobook_{tone}_{voice.replace(' ', '_')}_{timestamp}.mp3"
                
                audio_data = generate_audio(translated_text, lang_code, filename)
                
                if audio_data:
                    st.session_state.audio_data = audio_data
                    st.session_state.audio_filename = filename
                    
                    # Save project
                    project_data = {
                        'original_text': st.session_state.original_text,
                        'rewritten_text': st.session_state.rewritten_text,
                        'translated_text': st.session_state.translated_text,
                        'tone': tone,
                        'language': voice,
                        'filename': filename
                    }
                    save_project(st.session_state.username, project_data)
                    
                    st.success("🎉 Audiobook generated and saved successfully!")
                else:
                    st.error("❌ Failed to generate audio. Please try again.")
    
    # Sidebar for input options
    with st.sidebar:
        st.markdown("## 📥 Input Options")
        
        input_method = st.radio(
            "Choose input method:",
            ["Paste text", "Upload file"]
        )
        
        if input_method == "Paste text":
            input_text = st.text_area("Paste your text here:", height=200)
            if input_text:
                st.session_state.original_text = input_text
        else:
            st.markdown('<div class="file-uploader">', unsafe_allow_html=True)
            uploaded_file = st.file_uploader(
                "Upload a file",
                type=['txt', 'docx', 'doc'],
                label_visibility="collapsed"
            )
            st.markdown('</div>', unsafe_allow_html=True)
            
            if uploaded_file is not None:
                with st.spinner("📖 Reading file..."):
                    extracted_text = extract_text_from_file(uploaded_file)
                    if extracted_text:
                        st.session_state.original_text = extracted_text
                        st.success(f"✅ File '{uploaded_file.name}' loaded successfully!")
    
    # Display rewritten text if available
    if st.session_state.rewritten_text:
        st.markdown("### ✨ Tone-Adapted Text")
        st.markdown(f'<div class="rewritten-text">{st.session_state.rewritten_text}</div>', unsafe_allow_html=True)
    
    # Display translated text if available and not English
    if st.session_state.translated_text and st.session_state.selected_language != "English (US)":
        st.markdown(f"### 🌍 Translated Text ({st.session_state.selected_language})")
        st.markdown(f'<div class="translated-text">{st.session_state.translated_text}</div>', unsafe_allow_html=True)
    
    # Display audio player if audio is available
    if st.session_state.audio_data:
        st.markdown("### 🔊 Audio Output")
        st.markdown('<div class="audio-container">', unsafe_allow_html=True)
        
        # Create a temporary file for audio playback with a unique name
        temp_dir = tempfile.gettempdir()
        playback_file_path = os.path.join(temp_dir, f"playback_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.mp3")
        
        try:
            with open(playback_file_path, 'wb') as f:
                f.write(st.session_state.audio_data)
            
            # Display audio player
            st.audio(playback_file_path, format="audio/mp3")
            
            # Clean up - try to delete the temporary file
            try:
                os.unlink(playback_file_path)
            except:
                pass  # Ignore errors when deleting temp file
            
        except Exception as e:
            st.error(f"❌ Error playing audio: {str(e)}")
        
        st.markdown('</div>', unsafe_allow_html=True)
        
        # Download link
        st.markdown("### 💾 Download Your Audiobook")
        st.markdown(create_download_link(
            st.session_state.audio_data,
            st.session_state.audio_filename,
            "⬇️ Download MP3"
        ), unsafe_allow_html=True)

# Main application
def main():
    # Initialize users
    initialize_users()
    
    # Check if user is logged in
    if 'logged_in' not in st.session_state:
        st.session_state.logged_in = False
    if 'username' not in st.session_state:
        st.session_state.username = None
    
    if st.session_state.logged_in:
        main_app()
    else:
        show_auth_page()

if __name__ == "__main__":
    main()