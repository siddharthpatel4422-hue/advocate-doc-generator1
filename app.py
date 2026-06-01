import streamlit as st
import docx2txt
from docx import Document
from docxtpl import DocxTemplate
import re
import json
import os
import shutil
from datetime import datetime
from io import BytesIO
import base64

# Page config
st.set_page_config(
    page_title="Advocate Document Generator",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS
st.markdown("""
<style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1e3a5f;
        text-align: center;
        margin-bottom: 5px;
    }
    .sub-header {
        font-size: 1.1rem;
        color: #555;
        text-align: center;
        margin-bottom: 25px;
    }
    .stButton>button {
        background-color: #1e3a5f;
        color: white;
        font-weight: bold;
        padding: 10px 24px;
        border-radius: 8px;
        border: none;
    }
    .stButton>button:hover {
        background-color: #2c5282;
        color: white;
    }
    .success-box {
        background-color: #d4edda;
        color: #155724;
        padding: 15px;
        border-radius: 8px;
        border-left: 5px solid #28a745;
        margin: 10px 0;
    }
    .info-box {
        background-color: #d1ecf1;
        color: #0c5460;
        padding: 15px;
        border-radius: 8px;
        border-left: 5px solid #17a2b8;
        margin: 10px 0;
    }
    .variable-tag {
        background-color: #e3f2fd;
        color: #1565c0;
        padding: 2px 8px;
        border-radius: 4px;
        font-family: monospace;
        font-size: 0.9em;
    }
    .sidebar-title {
        font-size: 1.3rem;
        font-weight: bold;
        color: #1e3a5f;
        margin-bottom: 15px;
    }
    .template-card {
        background-color: #f8f9fa;
        border: 1px solid #dee2e6;
        border-radius: 10px;
        padding: 15px;
        margin: 10px 0;
    }
    .step-box {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        color: white;
        padding: 20px;
        border-radius: 12px;
        margin: 10px 0;
    }
    .step-number {
        background: white;
        color: #667eea;
        width: 30px;
        height: 30px;
        border-radius: 50%;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        font-weight: bold;
        margin-right: 10px;
    }
    .share-box {
        background: linear-gradient(135deg, #11998e 0%, #38ef7d 100%);
        color: white;
        padding: 20px;
        border-radius: 12px;
        margin: 15px 0;
        text-align: center;
    }
    .share-url {
        background: rgba(255,255,255,0.2);
        padding: 10px 15px;
        border-radius: 8px;
        font-family: monospace;
        font-size: 1.1em;
        word-break: break-all;
    }
</style>
""", unsafe_allow_html=True)

# Initialize session state for cloud storage
if 'templates' not in st.session_state:
    st.session_state.templates = {}
if 'current_template' not in st.session_state:
    st.session_state.current_template = None
if 'detected_vars' not in st.session_state:
    st.session_state.detected_vars = []
if 'upload_success' not in st.session_state:
    st.session_state.upload_success = False
if 'template_files' not in st.session_state:
    st.session_state.template_files = {}  # Store file bytes in memory

def smart_detect_variables(text):
    """Intelligent variable detection from document text"""
    detected = []

    patterns = {
        "client_name": [
            r'(?:Shri|Smt|Mr\.|Mrs\.|Ms\.|Adv\.?|Advocate)\s+([A-Z][a-zA-Z\s]+?)(?=\n|,|\.|vs|petitioner|respondent|aged|son|daughter)',
            r'(?:petitioner|respondent|plaintiff|defendant|applicant|opponent)\s*(?:is|name|named)?\s*:?\s*([A-Z][a-zA-Z\s]+?)(?=\n|,|\.|aged|son)',
        ],
        "date": [
            r'\b(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})\b',
            r'\b(\d{1,2}\s+(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{4})\b',
        ],
        "case_number": [
            r'(?:Case\s+No|Case\s+Number|C\.?\s*No)\.?\s*:?\s*([A-Z/\d\s-]+?)(?=\n|,|\.)',
            r'(?:WP|CP|OS|CS|CC|CRL|FA|SA|MA|MC|RC|ST)\s*[/.]?\s*(\d{1,4}[/-]?\d{0,4}[/\-]?\d{0,4})',
        ],
        "amount": [
            r'(?:Rs\.?|INR|₹)\s*([\d,]+(?:\.\d{2})?)',
            r'(?:amount|sum|value)\s*(?:of|is)?\s*:?\s*Rs\.?\s*([\d,]+)',
        ],
        "court_name": [
            r'(?:before|in\s+the|honourable|hon\'ble)\s+([A-Z][a-zA-Z\s]+?(?:Court|Tribunal|Bench|Commission|Magistrate))',
        ],
        "address": [
            r'(?:residing\s+at|address|located\s+at)\s*:?\s*([A-Za-z0-9\s,.-]+?(?=\n|\.\s+[A-Z]|PIN|pincode))',
        ],
        "advocate_name": [
            r'(?:counsel|advocate|pleader)\s+(?:for|name)?\s*:?\s*([A-Z][a-zA-Z\s]+?)(?=\n|,|\.)',
        ],
        "phone": [
            r'(?:mobile|phone|contact)\s*:?\s*([\d\s-]{10,15})',
        ],
    }

    found_examples = {}
    for var_name, regex_list in patterns.items():
        for pattern in regex_list:
            matches = re.findall(pattern, text, re.IGNORECASE)
            if matches:
                if var_name not in found_examples:
                    found_examples[var_name] = []
                found_examples[var_name].extend(matches[:2])

    var_display_names = {
        "client_name": "Client / Party Name",
        "advocate_name": "Advocate Name",
        "date": "Date",
        "case_number": "Case Number",
        "amount": "Amount / Value",
        "court_name": "Court / Tribunal Name",
        "address": "Address",
        "phone": "Phone / Mobile",
        "opposite_party": "Opposite Party Name",
        "subject": "Subject / Matter",
    }

    for var_name, examples in found_examples.items():
        detected.append({
            "variable": var_name,
            "display_name": var_display_names.get(var_name, var_name.replace("_", " ").title()),
            "type": var_display_names.get(var_name, "Text"),
            "example": str(examples[0]).strip() if examples else "",
            "detected": True
        })

    common_vars = [
        ("client_name", "Client / Party Name"),
        ("advocate_name", "Advocate Name"),
        ("opposite_party", "Opposite Party Name"),
        ("date", "Date"),
        ("case_number", "Case Number"),
        ("court_name", "Court Name"),
        ("amount", "Amount / Claim Value"),
        ("address", "Address"),
        ("subject", "Subject / Matter"),
    ]

    existing = [d["variable"] for d in detected]
    for var_name, display in common_vars:
        if var_name not in existing:
            detected.append({
                "variable": var_name,
                "display_name": display,
                "type": display,
                "example": "",
                "detected": False
            })

    return detected

def prepare_template_bytes(file_bytes, variables):
    """Convert uploaded doc to a proper docxtpl template in memory"""
    # Save to temp file
    with open("temp_original.docx", "wb") as f:
        f.write(file_bytes)

    # Create template version
    doc = Document("temp_original.docx")

    # Replace example values with Jinja2 placeholders
    for var_info in variables:
        example = var_info.get("example", "")
        var_name = var_info["variable"]
        if example and len(example) > 2:
            for paragraph in doc.paragraphs:
                for run in paragraph.runs:
                    if example in run.text:
                        run.text = run.text.replace(example, f"{{{{{var_name}}}}}")
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            for run in paragraph.runs:
                                if example in run.text:
                                    run.text = run.text.replace(example, f"{{{{{var_name}}}}}")

    doc.save("temp_tpl.docx")

    with open("temp_tpl.docx", "rb") as f:
        tpl_bytes = f.read()

    # Cleanup
    os.remove("temp_original.docx")
    os.remove("temp_tpl.docx")

    return tpl_bytes

def create_template_from_upload(uploaded_file, template_name):
    """Process uploaded document and create template"""
    file_bytes = uploaded_file.getvalue()

    # Extract text for analysis
    with open("temp_analysis.docx", "wb") as f:
        f.write(file_bytes)
    text = docx2txt.process("temp_analysis.docx")
    os.remove("temp_analysis.docx")

    # Detect variables
    variables = smart_detect_variables(text)

    # Create template bytes
    tpl_bytes = prepare_template_bytes(file_bytes, variables)

    # Store in session state
    st.session_state.templates[template_name] = {
        "name": template_name,
        "variables": variables,
        "created": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    }
    st.session_state.template_files[template_name] = {
        "original": file_bytes,
        "template": tpl_bytes
    }

    return variables

def generate_document(template_name, values):
    """Generate document from template with filled values"""
    template_data = st.session_state.templates.get(template_name)
    if not template_data:
        return None, None

    tpl_bytes = st.session_state.template_files[template_name]["template"]

    # Save template bytes to temp file
    with open("temp_gen_tpl.docx", "wb") as f:
        f.write(tpl_bytes)

    try:
        doc = DocxTemplate("temp_gen_tpl.docx")
        doc.render(values)

        output_path = f"generated_{template_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
        doc.save(output_path)

        with open(output_path, "rb") as f:
            output_bytes = f.read()

        os.remove("temp_gen_tpl.docx")
        os.remove(output_path)

        return output_bytes, output_path
    except Exception as e:
        os.remove("temp_gen_tpl.docx")
        # Fallback
        return fallback_generate(template_name, values)

def fallback_generate(template_name, values):
    """Fallback generation using simple text replacement"""
    template_data = st.session_state.templates.get(template_name)
    if not template_data:
        return None, None

    original_bytes = st.session_state.template_files[template_name]["original"]

    with open("temp_fallback.docx", "wb") as f:
        f.write(original_bytes)

    doc = Document("temp_fallback.docx")

    for var_info in template_data["variables"]:
        var_name = var_info["variable"]
        example = var_info.get("example", "")
        actual_value = values.get(var_name, "")

        if example and actual_value:
            for paragraph in doc.paragraphs:
                for run in paragraph.runs:
                    if example in run.text:
                        run.text = run.text.replace(example, str(actual_value))
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            for run in paragraph.runs:
                                if example in run.text:
                                    run.text = run.text.replace(example, str(actual_value))

    output_path = f"generated_{template_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    doc.save(output_path)

    with open(output_path, "rb") as f:
        output_bytes = f.read()

    os.remove("temp_fallback.docx")
    os.remove(output_path)

    return output_bytes, output_path

# ==================== SIDEBAR ====================
with st.sidebar:
    st.markdown("<div class='sidebar-title'>⚖️ Menu</div>", unsafe_allow_html=True)

    st.markdown("**Quick Navigation**")
    page = st.radio("", ["🏠 Home", "📤 Upload Document", "✏️ Generate Document", "📋 My Templates", "🔗 Share App"], label_visibility="collapsed")

    st.markdown("---")
    st.markdown("**Saved Templates**")
    if st.session_state.templates:
        for name in st.session_state.templates:
            st.markdown(f"📄 {name}")
    else:
        st.caption("No templates yet")

    st.markdown("---")
    st.markdown("<div style='font-size:0.8em; color:#888;'>Advocate Document Generator v2.0<br>Cloud Ready</div>", unsafe_allow_html=True)

# ==================== HOME PAGE ====================
if page == "🏠 Home":
    st.markdown("<div class='main-header'>⚖️ Advocate Document Generator</div>", unsafe_allow_html=True)
    st.markdown("<div class='sub-header'>Upload your existing legal documents → Auto-detect fields → Generate new drafts instantly</div>", unsafe_allow_html=True)

    # Share banner
    st.markdown("""
    <div class='share-box'>
        <h3 style="margin:0 0 10px 0;">🌐 Shareable App</h3>
        <p style="margin:0; opacity:0.9;">This app runs in the cloud. Share the URL with your team, colleagues, or access from any device — iPhone, iPad, Android, or computer.</p>
    </div>
    """, unsafe_allow_html=True)

    col1, col2, col3 = st.columns(3)

    with col1:
        st.markdown("""
        <div class='step-box'>
            <span class='step-number'>1</span>
            <strong>Upload Document</strong><br>
            <span style='font-size:0.9em; opacity:0.9;'>Upload your existing Word document (.docx)</span>
        </div>
        """, unsafe_allow_html=True)

    with col2:
        st.markdown("""
        <div class='step-box' style='background: linear-gradient(135deg, #f093fb 0%, #f5576c 100%);'>
            <span class='step-number'>2</span>
            <strong>System Learns</strong><br>
            <span style='font-size:0.9em; opacity:0.9;'>Auto-detects names, dates, case numbers, amounts</span>
        </div>
        """, unsafe_allow_html=True)

    with col3:
        st.markdown("""
        <div class='step-box' style='background: linear-gradient(135deg, #4facfe 0%, #00f2fe 100%);'>
            <span class='step-number'>3</span>
            <strong>Generate Draft</strong><br>
            <span style='font-size:0.9em; opacity:0.9;'>Fill form & download ready-to-use document</span>
        </div>
        """, unsafe_allow_html=True)

    st.markdown("---")

    col1, col2 = st.columns([2, 1])

    with col1:
        st.markdown("### ✨ Features")
        st.markdown("""
        - **Smart Detection**: Automatically finds names, dates, case numbers, court names, amounts
        - **Template Library**: Save multiple document types (Vakalatnama, Petition, Notice, etc.)
        - **One-Click Generation**: Fill a form and get your document in seconds
        - **Preserves Formatting**: Keeps your original fonts, margins, and styling
        - **Custom Fields**: Add any additional fields you need
        - **Shareable**: Works on any device — iPhone, iPad, Android, Computer
        """)

    with col2:
        st.markdown("### 📊 Stats")
        total_templates = len(st.session_state.templates)
        st.metric("Saved Templates", total_templates)
        st.metric("Supported Formats", ".docx")
        st.info("💡 **Tip**: Start by uploading a Vakalatnama or Petition template")

    st.markdown("---")
    st.markdown("<div style='text-align:center;'>Ready to start? Select <strong>📤 Upload Document</strong> from the sidebar!</div>", unsafe_allow_html=True)

# ==================== UPLOAD PAGE ====================
elif page == "📤 Upload Document":
    st.markdown("<div class='main-header'>📤 Upload & Learn</div>", unsafe_allow_html=True)
    st.markdown("<div class='sub-header'>Upload an existing legal document. The system will analyze and detect all fillable fields.</div>", unsafe_allow_html=True)

    col1, col2 = st.columns([1, 1])

    with col1:
        st.markdown("### Step 1: Select Document")
        uploaded_file = st.file_uploader("Choose a Word document (.docx)", type=["docx"])

        st.markdown("### Step 2: Name Your Template")
        template_name = st.text_input(
            "Template Name", 
            placeholder="e.g., Vakalatnama, Civil Petition, Legal Notice",
            help="Give a clear name so you can identify it later"
        )

        if uploaded_file and template_name:
            if st.button("🔍 Analyze & Create Template", type="primary", use_container_width=True):
                with st.spinner("Analyzing document... Please wait"):
                    try:
                        variables = create_template_from_upload(uploaded_file, template_name)
                        st.session_state.current_template = template_name
                        st.session_state.detected_vars = variables
                        st.session_state.upload_success = True
                        st.success(f"✅ Template '{template_name}' created successfully!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error: {str(e)}")
        elif uploaded_file and not template_name:
            st.warning("⚠️ Please enter a template name")

    with col2:
        if st.session_state.upload_success and st.session_state.current_template:
            st.markdown("### ✅ Analysis Results")
            st.markdown(f"<div class='success-box'><strong>Template:</strong> {st.session_state.current_template}</div>", unsafe_allow_html=True)

            st.markdown("### Detected Fields")
            for var in st.session_state.detected_vars:
                status_icon = "🟢" if var.get("detected") else "⚪"
                status_text = "Auto-detected" if var.get("detected") else "Common field"

                st.markdown(f"""
                <div style="background:#f8f9fa; padding:10px; border-radius:6px; margin:5px 0; border-left: 3px solid {'#28a745' if var.get('detected') else '#6c757d'};">
                    <span class='variable-tag'>{{{var['variable']}}}</span> 
                    <span style="color:#555;">{var['display_name']}</span>
                    <span style="float:right; font-size:0.8em;">{status_icon} {status_text}</span>
                    {f"<br><span style='color:#888; font-size:0.85em;'>Found: {var['example']}</span>" if var.get('example') else ""}
                </div>
                """, unsafe_allow_html=True)

            st.markdown("---")
            st.info("💡 Now go to **✏️ Generate Document** to fill these fields and create a new draft!")
        else:
            st.markdown("### 📋 How It Works")
            st.markdown("""
            1. **Upload** your existing Word document
            2. **System scans** for:
               - Names (Shri, Smt, Advocate, Petitioner, etc.)
               - Dates (dd-mm-yyyy format)
               - Case Numbers (WP, CP, OS, CS, etc.)
               - Amounts (Rs. values)
               - Court Names
               - Addresses
            3. **Review** detected fields
            4. **Generate** new documents anytime
            """)

            st.markdown("### 📁 Supported Documents")
            st.markdown("""
            - Vakalatnama
            - Civil Petitions
            - Criminal Applications  
            - Legal Notices
            - Affidavits
            - Agreements
            - Any .docx format
            """)

# ==================== GENERATE PAGE ====================
elif page == "✏️ Generate Document":
    st.markdown("<div class='main-header'>✏️ Generate Document</div>", unsafe_allow_html=True)
    st.markdown("<div class='sub-header'>Fill in the details and generate your legal document instantly</div>", unsafe_allow_html=True)

    if not st.session_state.templates:
        st.warning("⚠️ No templates available. Please upload a document first in the 📤 Upload Document section.")
    else:
        template_names = list(st.session_state.templates.keys())

        selected = st.selectbox(
            "Select Template", 
            template_names,
            index=template_names.index(st.session_state.current_template) if st.session_state.current_template in template_names else 0
        )

        if selected != st.session_state.current_template:
            st.session_state.current_template = selected
            st.session_state.detected_vars = st.session_state.templates[selected]["variables"]
            st.rerun()

        template_data = st.session_state.templates[selected]
        variables = template_data["variables"]

        st.markdown(f"<div class='info-box'>Using template: <strong>{selected}</strong> with {len(variables)} fields</div>", unsafe_allow_html=True)

        st.markdown("---")
        st.markdown("### 📝 Fill Document Details")

        values = {}

        cols = st.columns(2)
        for i, var in enumerate(variables):
            with cols[i % 2]:
                var_name = var["variable"]
                display = var["display_name"]
                example = var.get("example", "")

                if "date" in var_name:
                    values[var_name] = st.date_input(
                        display,
                        value=datetime.now(),
                        key=f"gen_{var_name}",
                        format="DD-MM-YYYY"
                    ).strftime("%d-%m-%Y")
                elif "amount" in var_name or "sum" in var_name or "value" in var_name:
                    values[var_name] = st.text_input(
                        f"{display} (₹)",
                        value=example,
                        placeholder="e.g., 50,000",
                        key=f"gen_{var_name}"
                    )
                elif "address" in var_name:
                    values[var_name] = st.text_area(
                        display,
                        value=example,
                        placeholder=f"Enter {display.lower()}",
                        key=f"gen_{var_name}",
                        height=80
                    )
                else:
                    values[var_name] = st.text_input(
                        display,
                        value=example,
                        placeholder=f"Enter {display.lower()}",
                        key=f"gen_{var_name}"
                    )

        # Custom fields
        with st.expander("➕ Add Custom Fields (Optional)"):
            custom_count = st.number_input("Number of extra fields", 0, 5, 0, key="custom_count")
            for i in range(int(custom_count)):
                c1, c2 = st.columns(2)
                with c1:
                    ck = st.text_input(f"Field Name {i+1}", key=f"ck_{i}", placeholder="e.g., witness_name")
                with c2:
                    cv = st.text_input(f"Field Value {i+1}", key=f"cv_{i}")
                if ck and cv:
                    values[ck] = cv

        st.markdown("---")

        if st.button("🚀 Generate Document", type="primary", use_container_width=True):
            with st.spinner("Generating your document..."):
                output_bytes, output_name = generate_document(selected, values)

                if output_bytes:
                    st.success("✅ Document generated successfully!")

                    st.download_button(
                        label="📥 Download Generated Document (.docx)",
                        data=output_bytes,
                        file_name=f"{selected}_{datetime.now().strftime('%Y%m%d')}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True
                    )

                    st.markdown(f"<div class='success-box'>✅ File ready! Click download above to save <code>{selected}_{datetime.now().strftime('%Y%m%d')}.docx</code></div>", unsafe_allow_html=True)
                else:
                    st.error("❌ Failed to generate document. The template may need to be re-uploaded.")

# ==================== TEMPLATES PAGE ====================
elif page == "📋 My Templates":
    st.markdown("<div class='main-header'>📋 My Template Library</div>", unsafe_allow_html=True)
    st.markdown("<div class='sub-header'>Manage all your saved document templates</div>", unsafe_allow_html=True)

    if not st.session_state.templates:
        st.info("No templates saved yet. Upload your first document to get started!")
    else:
        for name, data in st.session_state.templates.items():
            with st.container():
                st.markdown(f"""
                <div class='template-card'>
                    <div style="display:flex; justify-content:space-between; align-items:center;">
                        <div>
                            <h4 style="margin:0; color:#1e3a5f;">📄 {name}</h4>
                            <span style="color:#666; font-size:0.9em;">Created: {data.get('created', 'Unknown')}</span>
                        </div>
                        <div style="text-align:right;">
                            <span style="background:#e3f2fd; color:#1565c0; padding:4px 12px; border-radius:12px; font-size:0.85em;">
                                {len(data.get('variables', []))} fields
                            </span>
                        </div>
                    </div>
                </div>
                """, unsafe_allow_html=True)

                with st.expander("View Fields"):
                    var_cols = st.columns(2)
                    for i, var in enumerate(data.get('variables', [])):
                        with var_cols[i % 2]:
                            st.markdown(f"- <span class='variable-tag'>{{{var['variable']}}}</span> {var.get('display_name', var['variable'])}", unsafe_allow_html=True)

                c1, c2 = st.columns([1, 4])
                with c1:
                    if st.button("Use This", key=f"use_tpl_{name}"):
                        st.session_state.current_template = name
                        st.session_state.detected_vars = data["variables"]
                        st.rerun()

                st.markdown("---")

# ==================== SHARE PAGE ====================
elif page == "🔗 Share App":
    st.markdown("<div class='main-header'>🔗 Share This App</div>", unsafe_allow_html=True)
    st.markdown("<div class='sub-header'>Share with your team, colleagues, or access from any device</div>", unsafe_allow_html=True)

    st.markdown("""
    <div class='share-box'>
        <h3 style="margin:0 0 15px 0;">🌐 Cloud-Ready & Shareable</h3>
        <p style="margin:0 0 15px 0; opacity:0.9;">This app is designed to run on Streamlit Cloud. Once deployed, anyone with the link can use it from any device.</p>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("### 📱 Works On Any Device")

    col1, col2, col3, col4 = st.columns(4)

    with col1:
        st.markdown("""
        <div style="text-align:center; padding:15px;">
            <div style="font-size:2.5em;">📱</div>
            <strong>iPhone</strong><br>
            <span style="color:#666; font-size:0.85em;">Safari / Chrome</span>
        </div>
        """, unsafe_allow_html=True)

    with col2:
        st.markdown("""
        <div style="text-align:center; padding:15px;">
            <div style="font-size:2.5em;">📲</div>
            <strong>Android</strong><br>
            <span style="color:#666; font-size:0.85em;">Chrome / Firefox</span>
        </div>
        """, unsafe_allow_html=True)

    with col3:
        st.markdown("""
        <div style="text-align:center; padding:15px;">
            <div style="font-size:2.5em;">💻</div>
            <strong>Computer</strong><br>
            <span style="color:#666; font-size:0.85em;">Any Browser</span>
        </div>
        """, unsafe_allow_html=True)

    with col4:
        st.markdown("""
        <div style="text-align:center; padding:15px;">
            <div style="font-size:2.5em;">📟</div>
            <strong>iPad / Tablet</strong><br>
            <span style="color:#666; font-size:0.85em;">Safari / Chrome</span>
        </div>
        """, unsafe_allow_html=True)

    st.markdown("---")
    st.markdown("### 🚀 How to Deploy & Share")

    with st.expander("Step 1: Create GitHub Repository", expanded=True):
        st.markdown("""
        1. Go to [github.com](https://github.com) and create a free account
        2. Click **"New Repository"**
        3. Name it `advocate-doc-generator`
        4. Make it **Public**
        5. Upload these 2 files:
           - `app.py` (the main application file)
           - `requirements.txt` (dependencies file)
        """)

    with st.expander("Step 2: Deploy on Streamlit Cloud (Free)"):
        st.markdown("""
        1. Go to [share.streamlit.io](https://share.streamlit.io)
        2. Sign in with your GitHub account
        3. Click **"New App"**
        4. Select your repository `advocate-doc-generator`
        5. Main file path: `app.py`
        6. Click **"Deploy"**
        7. Done! Your app gets a public URL like:
           `https://yourname-advocate-doc-generator.streamlit.app`
        """)

    with st.expander("Step 3: Share the Link"):
        st.markdown("""
        - Copy the URL from Streamlit Cloud
        - Share via WhatsApp, Email, or SMS
        - Anyone can open it on any device
        - No installation needed
        - Templates are saved per session (each user uploads their own)
        """)

    st.markdown("---")
    st.markdown("### 💡 Alternative: Run Locally & Share Network")

    st.markdown("""
    If you want to run on your office computer and share locally:

    ```bash
    # Run with network access
    streamlit run app.py --server.address 0.0.0.0 --server.port 8501
    ```

    Then on any device on the same WiFi, open:
    ```
    http://YOUR_COMPUTER_IP:8501
    ```

    Find your IP: Open Command Prompt → type `ipconfig` → look for IPv4 Address
    """)

# Footer
st.markdown("---")
st.markdown("<div style='text-align:center; color:#888; font-size:0.85em; padding:10px;'>⚖️ Advocate Document Generator | Built for Indian Legal Practice | v2.0 Cloud-Ready</div>", unsafe_allow_html=True)
