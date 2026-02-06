"""
Streamlit Chat with Documents Application
Uses OpenAI API to chat with uploaded documents (TXT, PDF, DOCX)
"""

import streamlit as st
from openai import OpenAI
import hashlib
from datetime import datetime
import PyPDF2
from docx import Document
import io
import os

# Page configuration
st.set_page_config(
    page_title="DocChat AI",
    page_icon="🤖",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Enhanced Custom CSS
st.markdown("""
<style>
    /* Import Google Font */
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

    /* Global Styles */
    .stApp {
        font-family: 'Inter', sans-serif;
    }

    /* Hide Streamlit branding */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}

    /* Main Header */
    .main-header {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 50%, #f093fb 100%);
        padding: 2rem 2.5rem;
        border-radius: 16px;
        color: white;
        margin-bottom: 1.5rem;
        box-shadow: 0 10px 40px rgba(102, 126, 234, 0.3);
        animation: fadeIn 0.5s ease-out;
    }

    .main-header h1 {
        margin: 0;
        font-size: 2.2rem;
        font-weight: 700;
        letter-spacing: -0.5px;
    }

    .main-header p {
        margin: 0.5rem 0 0 0;
        opacity: 0.9;
        font-size: 1.1rem;
    }

    /* Animations */
    @keyframes fadeIn {
        from { opacity: 0; transform: translateY(-10px); }
        to { opacity: 1; transform: translateY(0); }
    }

    @keyframes pulse {
        0%, 100% { opacity: 1; }
        50% { opacity: 0.5; }
    }

    /* Document Preview */
    .document-preview {
        background: linear-gradient(145deg, #f8f9fa 0%, #e9ecef 100%);
        padding: 1.25rem;
        border-radius: 12px;
        border-left: 5px solid #667eea;
        max-height: 280px;
        overflow-y: auto;
        font-family: 'Monaco', 'Menlo', monospace;
        font-size: 0.85rem;
        line-height: 1.6;
        box-shadow: inset 0 2px 4px rgba(0,0,0,0.06);
    }

    /* Sidebar Styling */
    .sidebar-section {
        background: linear-gradient(145deg, #ffffff 0%, #f8f9fa 100%);
        padding: 1.25rem;
        border-radius: 12px;
        margin-bottom: 1rem;
        border: 1px solid #e9ecef;
        box-shadow: 0 2px 8px rgba(0,0,0,0.04);
    }

    .sidebar-title {
        font-size: 0.9rem;
        font-weight: 600;
        color: #495057;
        margin-bottom: 0.75rem;
        display: flex;
        align-items: center;
        gap: 0.5rem;
    }

    /* Status Badge */
    .status-badge {
        display: inline-flex;
        align-items: center;
        gap: 0.4rem;
        padding: 0.4rem 0.8rem;
        border-radius: 20px;
        font-size: 0.8rem;
        font-weight: 500;
    }

    .status-success {
        background: linear-gradient(135deg, #d4edda 0%, #c3e6cb 100%);
        color: #155724;
        border: 1px solid #b1dfbb;
    }

    .status-warning {
        background: linear-gradient(135deg, #fff3cd 0%, #ffeeba 100%);
        color: #856404;
        border: 1px solid #ffc107;
    }

    /* Document Stats Card */
    .doc-stats {
        background: linear-gradient(135deg, #e8f4f8 0%, #d1ecf1 100%);
        padding: 1rem;
        border-radius: 10px;
        margin-top: 0.75rem;
        border: 1px solid #bee5eb;
    }

    .doc-stats-grid {
        display: grid;
        grid-template-columns: repeat(3, 1fr);
        gap: 0.5rem;
        text-align: center;
    }

    .stat-item {
        padding: 0.5rem;
    }

    .stat-value {
        font-size: 1.1rem;
        font-weight: 700;
        color: #0c5460;
    }

    .stat-label {
        font-size: 0.7rem;
        color: #6c757d;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }

    /* Context Cards */
    .context-card {
        background: linear-gradient(145deg, #ffffff 0%, #f8f9fa 100%);
        padding: 0.75rem 1rem;
        border-radius: 8px;
        margin: 0.5rem 0;
        border-left: 4px solid #667eea;
        display: flex;
        justify-content: space-between;
        align-items: center;
        transition: all 0.2s ease;
        box-shadow: 0 2px 4px rgba(0,0,0,0.04);
    }

    .context-card:hover {
        transform: translateX(4px);
        box-shadow: 0 4px 12px rgba(102, 126, 234, 0.15);
    }

    /* Chat Message Styling */
    [data-testid="stChatMessage"] {
        padding: 1rem 1.25rem;
        border-radius: 12px;
        margin-bottom: 0.75rem;
        animation: fadeIn 0.3s ease-out;
    }

    /* Info Cards */
    .info-card {
        background: linear-gradient(135deg, #f8f9fa 0%, #e9ecef 100%);
        padding: 1.5rem;
        border-radius: 12px;
        border: 1px solid #dee2e6;
        margin: 1rem 0;
    }

    .feature-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
        gap: 1rem;
        margin-top: 1rem;
    }

    .feature-item {
        background: white;
        padding: 1rem;
        border-radius: 8px;
        border: 1px solid #e9ecef;
        text-align: center;
        transition: all 0.2s ease;
    }

    .feature-item:hover {
        transform: translateY(-2px);
        box-shadow: 0 4px 12px rgba(0,0,0,0.1);
    }

    .feature-icon {
        font-size: 1.5rem;
        margin-bottom: 0.5rem;
    }

    .feature-title {
        font-weight: 600;
        color: #495057;
        font-size: 0.9rem;
    }

    /* Button Styling */
    .stButton > button {
        border-radius: 8px;
        font-weight: 500;
        transition: all 0.2s ease;
    }

    .stButton > button:hover {
        transform: translateY(-1px);
        box-shadow: 0 4px 12px rgba(0,0,0,0.15);
    }

    /* Input Styling */
    .stTextInput > div > div > input {
        border-radius: 8px;
    }

    /* Expander Styling */
    .streamlit-expanderHeader {
        font-weight: 600;
        font-size: 0.95rem;
    }

    /* Divider */
    .custom-divider {
        height: 2px;
        background: linear-gradient(90deg, transparent, #dee2e6, transparent);
        margin: 1.5rem 0;
        border: none;
    }

    /* Loading Animation */
    .loading-dot {
        animation: pulse 1.5s infinite;
    }
</style>
""", unsafe_allow_html=True)


@st.cache_data(show_spinner=False)
def process_pdf(file_content: bytes) -> str:
    """Extract text from PDF file."""
    try:
        pdf_file = io.BytesIO(file_content)
        pdf_reader = PyPDF2.PdfReader(pdf_file)
        text = ""
        for page in pdf_reader.pages:
            text += page.extract_text() + "\n"
        return text.strip()
    except Exception as e:
        return f"Error processing PDF: {str(e)}"


@st.cache_data(show_spinner=False)
def process_docx(file_content: bytes) -> str:
    """Extract text from DOCX file."""
    try:
        docx_file = io.BytesIO(file_content)
        doc = Document(docx_file)
        text = ""
        for paragraph in doc.paragraphs:
            text += paragraph.text + "\n"
        return text.strip()
    except Exception as e:
        return f"Error processing DOCX: {str(e)}"


@st.cache_data(show_spinner=False)
def process_document(file_content: bytes, filename: str) -> str:
    """Process and cache the uploaded document content based on file type."""
    file_extension = filename.lower().split('.')[-1]
    
    if file_extension == 'txt':
        return file_content.decode('utf-8')
    elif file_extension == 'pdf':
        return process_pdf(file_content)
    elif file_extension == 'docx':
        return process_docx(file_content)
    else:
        return "Unsupported file format"


@st.cache_data(show_spinner=False)
def get_document_hash(content: str) -> str:
    """Generate hash for document content for caching."""
    return hashlib.md5(content.encode()).hexdigest()[:8]


@st.cache_data(show_spinner="Processing document...", ttl=3600)
def chunk_document(content: str, chunk_size: int = 4000) -> list:
    """Split document into manageable chunks for context."""
    words = content.split()
    chunks = []
    current_chunk = []
    current_size = 0

    for word in words:
        current_chunk.append(word)
        current_size += len(word) + 1
        if current_size >= chunk_size:
            chunks.append(' '.join(current_chunk))
            current_chunk = []
            current_size = 0

    if current_chunk:
        chunks.append(' '.join(current_chunk))

    return chunks


def initialize_session_state():
    """Initialize all session state variables."""
    defaults = {
        "messages": [],
        "document_content": None,
        "document_name": None,
        "conversation_history": [],
        "saved_contexts": [],
        "api_key": os.environ.get("OPENAI_API_KEY", ""),
        "model": "gpt-4o-mini"
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


def save_current_context():
    """Save the current conversation context."""
    if st.session_state.messages:
        context = {
            "messages": st.session_state.messages.copy(),
            "document_name": st.session_state.document_name,
            "timestamp": datetime.now().strftime("%I:%M %p"),
            "msg_count": len(st.session_state.messages)
        }
        st.session_state.saved_contexts.append(context)
        return True
    return False


def restore_context(index: int):
    """Restore a previously saved context."""
    if 0 <= index < len(st.session_state.saved_contexts):
        context = st.session_state.saved_contexts[index]
        st.session_state.messages = context["messages"].copy()
        st.session_state.conversation_history = [
            msg for msg in context["messages"]
        ]
        return True
    return False


def delete_context(index: int):
    """Delete a saved context."""
    if 0 <= index < len(st.session_state.saved_contexts):
        st.session_state.saved_contexts.pop(index)
        return True
    return False


def get_openai_response(
    client: OpenAI,
    user_query: str,
    document_content: str,
    conversation_history: list,
    model: str
) -> str:
    """Get response from OpenAI API with document context using streaming."""

    max_doc_length = 12000
    if len(document_content) > max_doc_length:
        doc_context = document_content[:max_doc_length] + "\n\n[Document truncated for context limit...]"
    else:
        doc_context = document_content

    system_prompt = f"""You are a helpful assistant that answers questions based on the provided document.
Be concise, accurate, and always reference the document content.
If information is not in the document, clearly state that.
Format your responses with markdown when appropriate for better readability.

DOCUMENT CONTENT:
{doc_context}
"""

    messages = [{"role": "system", "content": system_prompt}]
    for msg in conversation_history[-6:]:
        messages.append({"role": msg["role"], "content": msg["content"]})
    messages.append({"role": "user", "content": user_query})

    try:
        response = client.chat.completions.create(
            model=model,
            messages=messages,
            max_tokens=1500,
            temperature=0.3,
            stream=True
        )

        response_text = ""
        for chunk in response:
            if chunk.choices[0].delta.content:
                response_text += chunk.choices[0].delta.content

        return response_text

    except Exception as e:
        return f"**Error:** {str(e)}"


def render_welcome_screen():
    """Render the welcome screen when no document is loaded."""
    st.markdown("""
    <div class="info-card">
        <h3 style="margin-top:0; color:#495057;">Welcome to DocChat AI</h3>
        <p style="color:#6c757d;">Upload a document (TXT, PDF, DOCX) and start asking questions powered by AI.</p>

        <div class="feature-grid">
            <div class="feature-item">
                <div class="feature-icon">📄</div>
                <div class="feature-title">Multiple Formats</div>
            </div>
            <div class="feature-item">
                <div class="feature-icon">💬</div>
                <div class="feature-title">Natural Chat</div>
            </div>
            <div class="feature-item">
                <div class="feature-icon">💾</div>
                <div class="feature-title">Save Context</div>
            </div>
            <div class="feature-item">
                <div class="feature-icon">⚡</div>
                <div class="feature-title">Fast Responses</div>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    with st.expander("📖 Quick Start Guide", expanded=True):
        col1, col2 = st.columns(2)
        with col1:
            st.markdown("""
            **Getting Started:**
            1. Enter your OpenAI API key
            2. Upload a document (.txt, .pdf, .docx)
            3. Start chatting!
            """)
        with col2:
            st.markdown("""
            **Pro Tips:**
            - Save contexts to revisit later
            - Use gpt-4o-mini for speed
            - Ask specific questions
            """)


def main():
    """Main application function."""
    initialize_session_state()

    # Sidebar
    with st.sidebar:
        st.markdown("""
        <div style="text-align:center; padding:1rem 0;">
            <h2 style="margin:0; background: linear-gradient(135deg, #667eea, #764ba2);
                       -webkit-background-clip: text; -webkit-text-fill-color: transparent;
                       font-size: 1.5rem;">🤖 DocChat AI</h2>
        </div>
        """, unsafe_allow_html=True)

        # API Configuration Section
        st.markdown('<div class="sidebar-section">', unsafe_allow_html=True)
        st.markdown('<div class="sidebar-title">🔑 API Configuration</div>', unsafe_allow_html=True)

        env_key = st.secrets.get("OPENAI_API_KEY", "") or os.environ.get("OPENAI_API_KEY", "")
        if env_key and not env_key.startswith("paste-your"):
            st.session_state.api_key = env_key
            st.markdown('<span class="status-badge status-success">✓ Key Loaded</span>', unsafe_allow_html=True)
        else:
            api_key = st.text_input(
                "OpenAI API Key",
                type="password",
                value=st.session_state.api_key,
                placeholder="sk-...",
                label_visibility="collapsed"
            )
            if api_key:
                st.session_state.api_key = api_key
                st.markdown('<span class="status-badge status-success">✓ Key Added</span>', unsafe_allow_html=True)
            else:
                st.markdown('<span class="status-badge status-warning">⚠ Required</span>', unsafe_allow_html=True)

        model = st.selectbox(
            "Model",
            ["gpt-4o-mini", "gpt-4o", "gpt-4-turbo", "gpt-3.5-turbo"],
            index=0,
            help="gpt-4o-mini: Fast & affordable | gpt-4o: Most capable"
        )
        st.session_state.model = model
        st.markdown('</div>', unsafe_allow_html=True)

        # Document Upload Section
        st.markdown('<div class="sidebar-section">', unsafe_allow_html=True)
        st.markdown('<div class="sidebar-title">📁 Document</div>', unsafe_allow_html=True)

        uploaded_file = st.file_uploader(
            "Upload",
            type=['txt', 'pdf', 'docx'],
            help="Supports .txt, .pdf, and .docx files",
            label_visibility="collapsed"
        )

        if uploaded_file:
            with st.spinner("Processing document..."):
                content = process_document(uploaded_file.getvalue(), uploaded_file.name)
                st.session_state.document_content = content
                st.session_state.document_name = uploaded_file.name

            doc_hash = get_document_hash(content)
            word_count = len(content.split())
            line_count = content.count('\n') + 1

            st.markdown(f"""
            <div class="doc-stats">
                <div style="font-weight:600; margin-bottom:0.5rem;">📄 {uploaded_file.name}</div>
                <div class="doc-stats-grid">
                    <div class="stat-item">
                        <div class="stat-value">{len(content):,}</div>
                        <div class="stat-label">Chars</div>
                    </div>
                    <div class="stat-item">
                        <div class="stat-value">{word_count:,}</div>
                        <div class="stat-label">Words</div>
                    </div>
                    <div class="stat-item">
                        <div class="stat-value">{line_count:,}</div>
                        <div class="stat-label">Lines</div>
                    </div>
                </div>
            </div>
            """, unsafe_allow_html=True)
        else:
            st.info("Drop a .txt, .pdf, or .docx file here")

        st.markdown('</div>', unsafe_allow_html=True)

        # Context Management Section
        st.markdown('<div class="sidebar-section">', unsafe_allow_html=True)
        st.markdown('<div class="sidebar-title">💾 Conversation History</div>', unsafe_allow_html=True)

        col1, col2 = st.columns(2)
        with col1:
            if st.button("💾 Save", use_container_width=True, type="primary"):
                if save_current_context():
                    st.toast("Context saved!", icon="✅")
                else:
                    st.toast("No messages to save", icon="⚠️")

        with col2:
            if st.button("🗑️ Clear", use_container_width=True):
                st.session_state.messages = []
                st.session_state.conversation_history = []
                st.rerun()

        if st.session_state.saved_contexts:
            st.markdown("---")
            st.caption(f"📚 {len(st.session_state.saved_contexts)} saved session(s)")

            for i, ctx in enumerate(reversed(st.session_state.saved_contexts)):
                idx = len(st.session_state.saved_contexts) - 1 - i
                col1, col2, col3 = st.columns([2, 1, 1])
                with col1:
                    st.caption(f"🕐 {ctx['timestamp']}")
                    st.caption(f"💬 {ctx['msg_count']} messages")
                with col2:
                    if st.button("↩️", key=f"restore_{idx}", help="Restore"):
                        restore_context(idx)
                        st.rerun()
                with col3:
                    if st.button("🗑️", key=f"delete_{idx}", help="Delete"):
                        delete_context(idx)
                        st.rerun()
                st.markdown("---")

        st.markdown('</div>', unsafe_allow_html=True)

    # Main Content Area
    st.markdown("""
    <div class="main-header">
        <h1>🤖 DocChat AI</h1>
        <p>Upload a document (TXT, PDF, DOCX) and chat with it using AI</p>
    </div>
    """, unsafe_allow_html=True)

    # Validation checks
    if not st.session_state.api_key:
        st.warning("⚠️ Please enter your OpenAI API key in the sidebar")
        col1, col2 = st.columns([2, 1])
        with col1:
            st.info("🔗 Get your API key at [platform.openai.com/api-keys](https://platform.openai.com/api-keys)")
        return

    if not st.session_state.document_content:
        render_welcome_screen()
        return

    # Initialize client
    client = OpenAI(api_key=st.session_state.api_key)

    # Document preview
    with st.expander(f"📄 Preview: {st.session_state.document_name}", expanded=False):
        preview = st.session_state.document_content[:2000]
        if len(st.session_state.document_content) > 2000:
            preview += "\n\n... [truncated for preview]"
        st.markdown(f'<div class="document-preview"><pre>{preview}</pre></div>', unsafe_allow_html=True)

    # Chat container
    chat_container = st.container()

    with chat_container:
        for message in st.session_state.messages:
            with st.chat_message(message["role"], avatar="🧑‍💻" if message["role"] == "user" else "🤖"):
                st.markdown(message["content"])

    # Chat input
    if prompt := st.chat_input("💬 Ask a question about your document..."):
        st.session_state.messages.append({"role": "user", "content": prompt})
        st.session_state.conversation_history.append({"role": "user", "content": prompt})

        with st.chat_message("user", avatar="🧑‍💻"):
            st.markdown(prompt)

        with st.chat_message("assistant", avatar="🤖"):
            with st.spinner("🤔 Analyzing document..."):
                response = get_openai_response(
                    client,
                    prompt,
                    st.session_state.document_content,
                    st.session_state.conversation_history,
                    st.session_state.model
                )
                st.markdown(response)

        st.session_state.messages.append({"role": "assistant", "content": response})
        st.session_state.conversation_history.append({"role": "assistant", "content": response})


if __name__ == "__main__":
    main()
