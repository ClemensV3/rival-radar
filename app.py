import streamlit as st
import google.generativeai as genai
import pandas as pd
import json
import io
import os
import re
import time
import html
import urllib.parse
import urllib.request
from email.utils import parsedate_to_datetime
import altair as alt
import feedparser
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE

st.set_page_config(page_title="RivalRadar", layout="wide")

# ==============================================================================
# STYLING & HEADER
# ==============================================================================
st.markdown("""
<style>
    html, body, [class*="st-"] {
        font-size: 1.05rem;
    }

    @keyframes sweep {
        0% { transform: rotate(0deg); }
        100% { transform: rotate(360deg); }
    }
    .header-link {
        text-decoration: none;
        display: block;
        cursor: pointer;
    }
    .radar-container {
        display: flex;
        justify-content: center;
        align-items: center;
        margin-bottom: 5px;
        transition: transform 0.2s ease-in-out;
    }
    .radar-container:hover {
        transform: scale(1.02);
    }
    .radar {
        position: relative;
        width: 56px;
        height: 56px;
        border-radius: 50%;
        border: 3px solid #E3000F;
        background: radial-gradient(circle, rgba(227,0,15,0.12) 0%, rgba(26,28,30,0) 70%);
        margin-right: 18px;
        overflow: hidden;
    }
    .radar::before {
        content: '';
        position: absolute;
        top: 50%;
        left: 50%;
        width: 28px;
        height: 3px;
        background-color: #E3000F;
        transform-origin: 0% 50%;
        animation: sweep 2s linear infinite;
    }
    .radar::after {
        content: '';
        position: absolute;
        top: 50%;
        left: 50%;
        transform: translate(-50%, -50%);
        width: 8px;
        height: 8px;
        background-color: #ffffff;
        border-radius: 50%;
    }
    .title-text {
        font-size: 4rem;
        font-weight: 900;
        letter-spacing: 3px;
        color: #ffffff;
        margin: 0;
        text-transform: uppercase;
        transition: color 0.3s;
    }
    .header-link:hover .title-text {
        color: #E3000F;
    }
    .subtitle-text {
        text-align: center;
        color: #E3000F;
        font-weight: 600;
        letter-spacing: 2px;
        margin-top: 6px;
        font-size: 1.2rem;
    }
    .stButton>button {
        font-weight: bold;
        text-transform: uppercase;
        letter-spacing: 1px;
        font-size: 1.05rem;
        padding: 0.7rem 1.4rem;
    }
    h3 {
        text-transform: uppercase;
        letter-spacing: 1px;
        border-bottom: 2px solid #E3000F;
        padding-bottom: 8px;
        margin-top: 20px;
    }
    div[data-testid="stAlert"] {
        background-color: rgba(227, 0, 15, 0.08) !important;
        border: 1px solid #E3000F !important;
        color: #ffffff !important;
    }
    div[data-testid="stAlert"] svg {
        fill: #E3000F !important;
    }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<a href="?" target="_self" class="header-link" title="Click to reset App">
    <div class="radar-container">
        <div class="radar"></div>
        <h1 class="title-text">RivalRadar</h1>
    </div>
</a>
""", unsafe_allow_html=True)
st.markdown("<h4 class='subtitle-text'>[ AI-POWERED COMPETITOR INTELLIGENCE SYSTEM ]</h4>", unsafe_allow_html=True)
st.markdown("---")

# ==============================================================================
# CONSTANTS & PARAMETERS
# ==============================================================================
MACHINE_TYPES = ["Tracked Excavator", "Wheeled Excavator", "Wheel Loader", "Mining Excavator"]

CATEGORIES = {
    "Tracked Excavator": [
        "SY10U", "SY16C", "SY18U", "SY18C", "SY19E", "SY20C", "SY26U", "SY26C",
        "SY35U", "SY35C", "SY50U", "SY60U", "SY60C", "SY75C", "SY80U", "SY95C",
        "SY135C", "SY155U", "SY215C", "SY235C", "SY265C", "SY305C", "SY365H",
        "SY390H", "SY500H", "SY750H", "SY980H"
    ],
    "Wheeled Excavator": [
        "SY155W", "SY175W", "7t Class (Custom)", "10t Class (Custom)"
    ],
    "Wheel Loader": [
        "SW305K", "SW405K"
    ],
    "Mining Excavator": [
        "SY2000H"
    ]
}

PARAMS = {
    "Tracked Excavator": [
        "Engine Make/Model", "Emission Standard", "Gross Power (kW)", "Net Power (kW)", "Max Torque (Nm)", "Displacement (L)", "Number of Cylinders",
        "Operating Weight (kg)", "Transport Weight (kg)", "Counterweight (kg)",
        "Breakout Force - Bucket (kN)", "Tearout Force - Stick (kN)", "Drawbar Pull / Traction Force (kN)", "Max Travel Speed H/L (km/h)", "Swing Speed (rpm)", "Gradeability (%)",
        "Main Pump Type", "Max Flow (l/min)", "System Pressure (bar)", "AUX 1 Flow (l/min)", "AUX 2 Flow (l/min)",
        "Boom Length (mm)", "Standard Stick Length (mm)", "Max Digging Depth (mm)", "Max Digging Reach on Ground (mm)", "Max Dump Height (mm)", "Tail Swing Radius (mm)", "Ground Clearance (mm)", "Track Gauge (mm)", "Track Shoe Width (mm)",
        "Fuel Tank (l)", "Hydraulic System (l)", "Engine Oil (l)", "DEF/AdBlue Tank (l)"
    ],
    "Wheeled Excavator": [
        "Engine Make/Model", "Emission Standard", "Gross Power (kW)", "Net Power (kW)", "Max Torque (Nm)",
        "Operating Weight with Blade (kg)", "Operating Weight with Outriggers (kg)",
        "Breakout Force (kN)", "Tearout Force (kN)", "Swing Speed (rpm)",
        "Transmission Type", "Travel Speed Creep (km/h)", "Travel Speed Low (km/h)", "Travel Speed High (km/h)", "Tire Size/Type", "Steering Radius (mm)", "Front Axle Oscillation Angle (°)",
        "Main Pump Max Flow (l/min)", "System Pressure (bar)", "AUX 1 Flow (l/min)",
        "Max Digging Depth (mm)", "Max Reach (mm)", "Max Dump Height (mm)", "Tail Swing Radius (mm)", "Wheelbase (mm)", "Overall Width (mm)",
        "Fuel Tank (l)", "Hydraulic Tank (l)", "DEF/AdBlue Tank (l)"
    ],
    "Wheel Loader": [
        "Engine Make/Model", "Emission Standard", "Gross Power (kW)", "Max Torque (Nm)", "Displacement (L)",
        "Operating Weight (kg)",
        "Rated Payload (kg)", "Static Tipping Load - Straight (kg)", "Static Tipping Load - Full Turn (kg)", "Bucket Breakout Force (kN)", "Standard Bucket Capacity Heaped (m3)",
        "Raise Time (s)", "Dump Time (s)", "Lower Time (s)", "Total Cycle Time (s)",
        "Transmission Type", "Gears Forward/Reverse", "Max Travel Speed Forward (km/h)", "Articulation Angle (°)", "Turning Radius outside tires (mm)", "Tire Size",
        "Linkage Type (Z-Bar / Parallel)", "Hinge Pin Height at Max Lift (mm)", "Dump Clearance at Max Lift (mm)", "Reach at Max Lift (mm)", "Overall Length (mm)", "Wheelbase (mm)", "Overall Width (mm)",
        "Fuel Tank (l)", "Hydraulic Tank (l)", "DEF/AdBlue Tank (l)"
    ],
    "Mining Excavator": [
        "Engine Make/Model", "Number of Engines", "Gross Power (kW)", "Electric Motor Power (kW)", "Displacement (L)", "Number of Cylinders",
        "Operating Weight - Backhoe (kg)", "Operating Weight - Face Shovel (kg)", "Counterweight (kg)",
        "Standard Bucket Capacity - Backhoe (m3)", "Standard Bucket Capacity - Face Shovel (m3)",
        "Breakout Force (kN)", "Tearout Force (kN)", "Swing Speed (rpm)", "Swing Torque (kNm)", "Traction Force (kN)",
        "Main Pumps Total Flow (l/min)", "System Pressure (bar)", "Swing Circuit Pressure (bar)",
        "Max Digging Depth (mm)", "Max Reach at Ground Level (mm)", "Max Dump Height (mm)", "Max Digging Height (mm)",
        "Track Gauge (mm)", "Track Shoe Width (mm)", "Overall Width (mm)", "Tail Swing Radius (mm)", "Ground Clearance (mm)", "Number of Track Rollers",
        "Fuel Tank (l)", "Hydraulic System (l)", "Cooling System (l)", "Engine Oil (l)"
    ]
}

DB_FILE = "machine_database.json"

# ==============================================================================
# DATABASE & GITHUB SYNC
# ==============================================================================
def load_db():
    if os.path.exists(DB_FILE):
        try:
            with open(DB_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}

def save_db(data, commit_msg="Auto-Sync: Database updated"):
    with open(DB_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4, ensure_ascii=False)

    if "GITHUB_TOKEN" in st.secrets and "GITHUB_REPO" in st.secrets:
        try:
            from github import Github
            g = Github(st.secrets["GITHUB_TOKEN"])
            repo = g.get_repo(st.secrets["GITHUB_REPO"])
            json_str = json.dumps(data, indent=4, ensure_ascii=False)
            try:
                contents = repo.get_contents(DB_FILE)
                repo.update_file(contents.path, commit_msg, json_str, contents.sha)
            except Exception:
                repo.create_file(DB_FILE, "Auto-Sync: Database created", json_str)
            return True, "Synced to GitHub"
        except Exception as e:
            return False, f"GitHub Sync Error: {e}"
    return True, "Saved locally"

if "db" not in st.session_state:
    st.session_state.db = load_db()

db = st.session_state.db

# ==============================================================================
# HELPER FUNCTIONS (MATH, DELTAS, RSS, AI)
# ==============================================================================
def extract_number(val):
    if isinstance(val, (int, float)) and not pd.isna(val):
        return float(val)
    if isinstance(val, str):
        clean = val.replace(" ", "")
        match = re.search(r"[-+]?\d*\.\d+|\d+", clean.replace(",", "."))
        if match:
            return float(match.group())
    return None

def compute_comparison_deltas(baseline_row, competitor_rows, metrics):
    """Pre-calculates exact percentage differences so Gemini never miscalculates."""
    summary_lines = []
    base_name = baseline_row.get("Machine", "Baseline")

    # Optional Power-to-Weight ratio check
    base_kw = extract_number(baseline_row.get("Net Power (kW)")) or extract_number(baseline_row.get("Gross Power (kW)"))
    base_wt = (
        extract_number(baseline_row.get("Operating Weight (kg)"))
        or extract_number(baseline_row.get("Operating Weight with Blade (kg)"))
        or extract_number(baseline_row.get("Operating Weight - Backhoe (kg)"))
    )
    if base_kw and base_wt and base_wt > 0:
        summary_lines.append(f"- {base_name} Power-to-Weight: {base_kw / (base_wt / 1000):.2f} kW/t")

    for comp in competitor_rows:
        comp_name = comp.get("Machine", "Competitor")
        comp_kw = extract_number(comp.get("Net Power (kW)")) or extract_number(comp.get("Gross Power (kW)"))
        comp_wt = (
            extract_number(comp.get("Operating Weight (kg)"))
            or extract_number(comp.get("Operating Weight with Blade (kg)"))
            or extract_number(comp.get("Operating Weight - Backhoe (kg)"))
        )
        if comp_kw and comp_wt and comp_wt > 0:
            summary_lines.append(f"- {comp_name} Power-to-Weight: {comp_kw / (comp_wt / 1000):.2f} kW/t")

        deltas = []
        for m in metrics:
            b_val = extract_number(baseline_row.get(m))
            c_val = extract_number(comp.get(m))
            if b_val is not None and c_val is not None and c_val != 0:
                pct = ((b_val - c_val) / abs(c_val)) * 100
                sign = "+" if pct >= 0 else ""
                deltas.append(f"{m}: {base_name} {b_val:g} vs {comp_name} {c_val:g} ({sign}{pct:.1f}%)")
            else:
                deltas.append(f"{m}: {base_name}='{baseline_row.get(m, '?')}' vs {comp_name}='{comp.get(m, '?')}'")
        summary_lines.append(f"\n### {base_name} vs. {comp_name}\n" + "\n".join(f"  * {d}" for d in deltas))

    return "\n".join(summary_lines)

def clean_html_text(raw_html):
    if not raw_html:
        return ""
    text = html.unescape(raw_html)
    text = re.sub(r"<[^>]+>", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text

@st.cache_data(ttl=1800, show_spinner=False)
def fetch_oem_news(selected_oem, oem_list, search_focus, market_region, timeframe_days, max_items=10):
    """Fetches, cleans, deduplicates, and sorts Google News RSS feeds reliably."""
    # Exclude stock market / investor noise
    noise_filter = "-stock -shares -dividend -earnings -nasdaq -nyse -aktie -dividende -quartalszahlen"

    focus_map = {
        "Excavator": '(excavator OR digger OR Bagger OR "mini excavator" OR "wheeled excavator" OR Mobilbagger)',
        "Wheel Loader": '("wheel loader" OR Radlader OR loader)',
        "Electrification / Zero Emission": '(electric OR battery OR hydrogen OR "zero emission" OR Elektro OR Akku)',
        "Corporate / Tech": '(launch OR reveal OR factory OR dealer OR technology OR telematics OR autonomous OR Neuheit)'
    }
    focus_clause = focus_map.get(search_focus, "")

    if market_region == "DACH / Europe (DE)":
        locale_params = "hl=de&gl=DE&ceid=DE:de"
    else:
        locale_params = "hl=en-US&gl=US&ceid=US:en"

    # Query in smaller batches if "All Competitors" to avoid Google RSS query-length drops
    target_groups = [oem_list[:4], oem_list[4:]] if selected_oem == "All Competitors" else [[selected_oem]]

    raw_entries = []
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
        "Accept": "application/rss+xml, application/xml, text/xml;q=0.9, */*;q=0.8"
    }

    for group in target_groups:
        oem_clause = "(" + " OR ".join([f'"{o}"' for o in group]) + ")"
        full_query = f"{oem_clause} {focus_clause} {noise_filter} when:{timeframe_days}d"
        url = f"https://news.google.com/rss/search?q={urllib.parse.quote(full_query)}&{locale_params}"

        try:
            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, timeout=10) as resp:
                xml_bytes = resp.read()
            parsed = feedparser.parse(xml_bytes)
            raw_entries.extend(parsed.entries)
        except Exception as e:
            print(f"RSS fetch warning for {group}: {e}")

    # Deduplicate & parse timestamps
    seen_titles = set()
    cleaned_items = []
    for entry in raw_entries:
        title = clean_html_text(getattr(entry, "title", ""))
        if not title:
            continue

        # Normalize title (strip trailing " - Source Name" for deduplication)
        base_title = re.sub(r"\s+-\s+[^-]+$", "", title).lower()
        norm_key = re.sub(r"[^a-z0-9äöüß]", "", base_title)[:65]
        if norm_key in seen_titles:
            continue
        seen_titles.add(norm_key)

        pub_str = getattr(entry, "published", "")
        try:
            pub_dt = parsedate_to_datetime(pub_str)
            pub_ts = pub_dt.timestamp()
            pub_display = pub_dt.strftime("%Y-%m-%d %H:%M")
        except Exception:
            pub_ts = 0
            pub_display = pub_str or "Recent"

        source_obj = getattr(entry, "source", None)
        source_name = getattr(source_obj, "title", "") if source_obj else ""
        snippet = clean_html_text(getattr(entry, "summary", ""))
        # Remove redundant title repetition inside Google News snippet
        if base_title and snippet.lower().startswith(base_title[:30]):
            snippet = ""

        cleaned_items.append({
            "title": title,
            "link": getattr(entry, "link", ""),
            "source": source_name,
            "published": pub_display,
            "timestamp": pub_ts,
            "snippet": snippet[:350]
        })

    # Sort newest first
    cleaned_items.sort(key=lambda x: x["timestamp"], reverse=True)
    return cleaned_items[:max_items]

def get_gemini_model(model_name, system_instruction=None, temperature=0.25, response_mime_type=None):
    gen_config = {"temperature": temperature}
    if response_mime_type:
        gen_config["response_mime_type"] = response_mime_type
    try:
        return genai.GenerativeModel(
            model_name=model_name,
            system_instruction=system_instruction,
            generation_config=gen_config
        )
    except TypeError:
        # Fallback for older google-generativeai versions
        return genai.GenerativeModel(model_name=model_name)

# ==============================================================================
# POWERPOINT GENERATORS
# ==============================================================================
def get_template_path():
    if os.path.exists("sany_template.pptx"):
        return "sany_template.pptx"
    for root, _, files in os.walk("."):
        for file in files:
            if "sany" in file.lower() and file.endswith(".pptx") and not file.startswith("._") and not file.startswith("."):
                return os.path.join(root, file)
    return None

def create_pitch_deck(baseline_name, competitor_names, ai_text, df_battle):
    template_path = get_template_path()
    if not template_path:
        prs = Presentation()
    else:
        try:
            prs = Presentation(template_path)
        except Exception:
            prs = Presentation()

    # Slide 1: Cover
    try:
        if len(prs.slides) > 0:
            slide1 = prs.slides[0]
            replaced_title = False
            for shape in slide1.shapes:
                if shape.has_text_frame and "XXX" in shape.text_frame.text:
                    shape.text_frame.text = shape.text_frame.text.replace(
                        "XXX", f"Tactical Product Comparison\n{baseline_name} vs. {', '.join(competitor_names)}"
                    )
                    replaced_title = True
                    break
            if not replaced_title:
                text_shapes_1 = [s for s in slide1.shapes if s.has_text_frame]
                text_shapes_1.sort(key=lambda s: s.width * s.height if s.width and s.height else 0, reverse=True)
                if text_shapes_1:
                    text_shapes_1[0].text_frame.text = f"Tactical Product Comparison\n{baseline_name} vs. {', '.join(competitor_names)}"
    except Exception:
        pass

    # Slide 2+: Specs Matrix (chunked to max 9 rows per slide so tables never overflow)
    try:
        table_layout = prs.slide_layouts[1] if len(prs.slide_layouts) > 1 else prs.slide_layouts[0]
        all_cols = list(df_battle.columns)
        machine_col = all_cols[0]
        metric_cols = all_cols[1:]
        chunk_size = 9
        metric_chunks = [metric_cols[i:i + chunk_size] for i in range(0, len(metric_cols), chunk_size)] or [[]]

        for chunk_idx, m_chunk in enumerate(metric_chunks):
            chunk_cols = [machine_col] + m_chunk
            table_slide = prs.slides.add_slide(table_layout)
            slide_id_list = prs.slides._sldIdLst
            new_slide_id = slide_id_list[-1]
            slide_id_list.remove(new_slide_id)
            slide_id_list.insert(1 + chunk_idx, new_slide_id)

            suffix = f" ({chunk_idx + 1}/{len(metric_chunks)})" if len(metric_chunks) > 1 else ""
            for shape in table_slide.shapes:
                if shape.has_text_frame and "XXXX" in shape.text_frame.text:
                    shape.text_frame.text = shape.text_frame.text.replace("XXXX", f"Technical Specifications Matrix{suffix}")
                elif shape.has_text_frame and "XXX" in shape.text_frame.text:
                    shape.text_frame.text = ""

            if table_slide.shapes.title and "Technical" not in table_slide.shapes.title.text:
                table_slide.shapes.title.text = f"Technical Specifications Matrix{suffix}"

            rows, cols = len(chunk_cols), len(df_battle) + 1
            left, top, width, height = Inches(0.5), Inches(1.7), Inches(9.0), Inches(0.38 * rows)
            shape = table_slide.shapes.add_table(rows, cols, left, top, width, height)
            table = shape.table

            table.columns[0].width = Inches(2.6)
            for i in range(1, cols):
                table.columns[i].width = Inches(6.4 / (cols - 1))

            for row_idx, col_name in enumerate(chunk_cols):
                cell = table.cell(row_idx, 0)
                cell.text = str(col_name)
                cell.text_frame.paragraphs[0].font.bold = True
                cell.text_frame.paragraphs[0].font.size = Pt(10)

            for m_idx, row_data in df_battle.iterrows():
                col_idx = m_idx + 1
                for r_idx, col_name in enumerate(chunk_cols):
                    cell = table.cell(r_idx, col_idx)
                    val = str(row_data[col_name])
                    if val in ("nan", "None", ""):
                        val = "-"
                    cell.text = val
                    cell.text_frame.paragraphs[0].font.size = Pt(10)
                    cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
                    if r_idx == 0:
                        cell.text_frame.paragraphs[0].font.bold = True
    except Exception:
        pass

    # Final Slide: AI Competitive Analysis
    if ai_text:
        try:
            target_idx = 1 + len(metric_chunks)
            if len(prs.slides) > target_idx:
                slide3 = prs.slides[target_idx]
            else:
                slide3 = prs.slides.add_slide(prs.slide_layouts[1] if len(prs.slide_layouts) > 1 else prs.slide_layouts[0])

            tf_content = None
            for shape in slide3.shapes:
                if shape.has_text_frame:
                    if "XXXX" in shape.text_frame.text:
                        shape.text_frame.text = shape.text_frame.text.replace("XXXX", "Competitive Analysis & Pitch")
                    elif "XXX" in shape.text_frame.text:
                        tf_content = shape.text_frame

            if not tf_content:
                text_shapes_3 = [s for s in slide3.shapes if s.has_text_frame and s != slide3.shapes.title]
                text_shapes_3.sort(key=lambda s: s.width * s.height if s.width and s.height else 0, reverse=True)
                if text_shapes_3:
                    tf_content = text_shapes_3[0].text_frame

            if slide3.shapes.title and "Competitive" not in slide3.shapes.title.text:
                slide3.shapes.title.text = "Competitive Analysis & Pitch"

            if tf_content:
                tf_content.text = ""
                tf_content.word_wrap = True
                try:
                    tf_content.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
                except Exception:
                    pass

                lines = ai_text.split("\n")
                first_paragraph = True
                for line in lines:
                    line = line.strip()
                    if not line or line.startswith("|") or line.startswith("---") or line.startswith("="):
                        continue
                    clean_line = line.replace("**", "").replace("### ", "").replace("## ", "")
                    p = tf_content.paragraphs[0] if first_paragraph else tf_content.add_paragraph()
                    first_paragraph = False
                    if clean_line.startswith("* ") or clean_line.startswith("- "):
                        p.text = clean_line[2:]
                        p.level, p.font.size = 1, Pt(13)
                    else:
                        p.text = clean_line
                        p.level, p.font.bold, p.font.size = 0, True, Pt(15)
        except Exception:
            pass

    ppt_stream = io.BytesIO()
    prs.save(ppt_stream)
    ppt_stream.seek(0)
    return ppt_stream

def create_video_intel_deck(target_machine, videos_data, exec_summary):
    template_path = get_template_path()
    if not template_path:
        prs = Presentation()
    else:
        try:
            prs = Presentation(template_path)
        except Exception:
            prs = Presentation()

    content_layout = prs.slide_layouts[1] if len(prs.slide_layouts) > 1 else prs.slide_layouts[0]

    while len(prs.slides) > 0:
        r_id = prs.slides._sldIdLst[0].rId
        prs.part.drop_rel(r_id)
        del prs.slides._sldIdLst[0]

    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    if slide.shapes.title:
        slide.shapes.title.text = "R&D Operator Feedback Report"
    if len(slide.placeholders) > 1:
        slide.placeholders[1].text = f"Target Machine: {target_machine.upper()}\nGlobal Field Insights"

    for vid in videos_data:
        slide = prs.slides.add_slide(content_layout)
        raw_t = vid.get("title", vid["link"])
        display_title = raw_t[:60] + "..." if len(raw_t) > 60 else raw_t
        if slide.shapes.title:
            slide.shapes.title.text = display_title

        tf = None
        for shape in slide.shapes:
            if shape.has_text_frame and shape != slide.shapes.title:
                tf = shape.text_frame
                break
        if not tf:
            txBox = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(5))
            tf = txBox.text_frame

        tf.text = f"Source/Link: {vid['link']}\n\n"
        tf.word_wrap = True
        try:
            tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        except Exception:
            pass

        p = tf.paragraphs[0]
        p.font.size = Pt(13)
        p.font.bold = True

        for line in vid["summary"].split("\n"):
            line = line.strip().replace("**", "").replace("### ", "").replace("## ", "").replace("# ", "")
            if line:
                p = tf.add_paragraph()
                if line.startswith("* ") or line.startswith("- "):
                    p.text = line[2:]
                    p.level = 1
                else:
                    p.text = line
                    p.level = 0
                p.font.size = Pt(14)

    slide = prs.slides.add_slide(content_layout)
    if slide.shapes.title:
        slide.shapes.title.text = "R&D Executive Summary"

    tf = None
    for shape in slide.shapes:
        if shape.has_text_frame and shape != slide.shapes.title:
            tf = shape.text_frame
            break
    if not tf:
        txBox = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(5))
        tf = txBox.text_frame

    tf.text = ""
    tf.word_wrap = True
    try:
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    except Exception:
        pass

    for line in exec_summary.split("\n"):
        line = line.strip().replace("**", "").replace("### ", "").replace("## ", "").replace("# ", "")
        if line:
            p = tf.add_paragraph()
            if line.startswith("* ") or line.startswith("- "):
                p.text = line[2:]
                p.level = 1
            else:
                p.text = line
                p.level = 0
            p.font.size = Pt(14)
            if "The Good" in line or "The Bad" in line:
                p.font.bold = True

    ppt_stream = io.BytesIO()
    prs.save(ppt_stream)
    ppt_stream.seek(0)
    return ppt_stream

# ==============================================================================
# SESSION STATE & SIDEBAR
# ==============================================================================
if "custom_params" not in st.session_state:
    st.session_state.custom_params = {mt: [] for mt in MACHINE_TYPES}

defaults_state = {
    "ai_analysis_cache": "",
    "video_intel_videos": [],
    "video_intel_summary": "",
    "video_intel_machine": "",
    "news_items": [],
    "news_briefing": "",
    "news_query_label": ""
}
for k, v in defaults_state.items():
    if k not in st.session_state:
        st.session_state[k] = v

st.sidebar.markdown("### NAVIGATION")
app_mode = st.sidebar.radio("Navigate to:", ["Scanner", "Database", "Product Comparison", "News Radar", "Video Intelligence"])
st.sidebar.markdown("---")

if "GEMINI_API_KEY" in st.secrets and st.secrets["GEMINI_API_KEY"]:
    api_key = st.secrets["GEMINI_API_KEY"]
    st.sidebar.success("API-Key active (Secrets)")
else:
    st.sidebar.markdown("### SYSTEM SETTINGS")
    api_key = st.sidebar.text_input("Gemini API Key (Manual)", type="password")

selected_model_name = "gemini-2.5-flash"
if api_key:
    genai.configure(api_key=api_key)
    st.sidebar.markdown("### AI MODEL")
    try:
        available_models = [
            m.name.replace("models/", "")
            for m in genai.list_models()
            if "generateContent" in m.supported_generation_methods
        ]
        if available_models:
            preferred_order = ["gemini-2.5-flash", "gemini-3.1-flash-lite", "gemini-2.5-pro", "gemini-2.0-flash"]
            default_idx = 0
            for pref in preferred_order:
                if pref in available_models:
                    default_idx = available_models.index(pref)
                    break
            selected_model_name = st.sidebar.selectbox("Active Model:", available_models, index=default_idx)
    except Exception:
        selected_model_name = st.sidebar.text_input("Manual Model Input:", value="gemini-2.5-flash")

st.sidebar.markdown("---")
st.sidebar.caption(f"Database: **{len(db)}** machines loaded")

# ==============================================================================
# MODE 1: SCANNER
# ==============================================================================
if app_mode == "Scanner":
    st.markdown("### UPLOAD DATASHEETS")
    selected_machine_type = st.radio("Configure AI Brain For:", MACHINE_TYPES, horizontal=True)

    current_categories = CATEGORIES[selected_machine_type]
    current_base_params = PARAMS[selected_machine_type]
    all_available_params = current_base_params + st.session_state.custom_params[selected_machine_type]

    with st.expander(f"CONFIGURE PARAMS ({selected_machine_type})", expanded=False):
        st.info(f"The system recognizes {len(all_available_params)} parameters for {selected_machine_type}.")
        new_param_input = st.text_input("Add custom parameter:", placeholder="e.g., Track width (mm)", key=f"new_param_{selected_machine_type}")
        if st.button("Save Parameter", use_container_width=True):
            if new_param_input and new_param_input.strip() not in all_available_params:
                st.session_state.custom_params[selected_machine_type].append(new_param_input.strip())
                st.rerun()

    uploaded_files = st.file_uploader("Drop brochures or datasheets here (PDF, PNG, JPG)", type=["pdf", "png", "jpg", "jpeg"], accept_multiple_files=True)

    machine_configs = {}
    if uploaded_files:
        if not api_key:
            st.error("ACCESS DENIED: Please provide a valid API Key.")
        else:
            for file in uploaded_files:
                sub_col1, sub_col2 = st.columns(2)
                with sub_col1:
                    m_name = st.text_input("Machine Name:", value=file.name.rsplit(".", 1)[0], key=f"name_{file.name}")
                with sub_col2:
                    m_cat = st.selectbox(f"Baseline Class ({selected_machine_type}):", options=current_categories, key=f"cat_{file.name}")
                machine_configs[file.name] = {"name": m_name, "category": m_cat}

    if st.button("INITIATE AI SCAN (EXTRACT ALL DATA)", type="primary", use_container_width=True):
        if not api_key:
            st.error("ACCESS DENIED: Please provide a valid API Key.")
        elif uploaded_files:
            progress_bar = st.progress(0)
            status_text = st.empty()
            scanned_count = 0

            sys_inst = (
                "You are a precision technical specification parser for heavy construction equipment. "
                "Extract exact numeric and technical values strictly from the provided datasheet. Never guess or hallucinate values."
            )
            model = get_gemini_model(selected_model_name, system_instruction=sys_inst, temperature=0.0, response_mime_type="application/json")

            for index, file in enumerate(uploaded_files):
                current_machine = machine_configs[file.name]["name"].strip()
                current_category = machine_configs[file.name]["category"]
                status_text.text(f"Scanning '{current_machine}' ({index + 1}/{len(uploaded_files)})...")

                file.seek(0)
                file_part = {"mime_type": file.type, "data": file.read()}
                prompt = (
                    f'Extract technical parameters for "{current_machine}" ({selected_machine_type}).\n'
                    f"Required JSON keys: {json.dumps(all_available_params)}\n"
                    f"Rules:\n"
                    f"1. Output a single valid JSON object with exact keys.\n"
                    f"2. If a spec is not stated in the document, set its value to \"?\".\n"
                    f"3. Convert imperial units (hp, lbs, ft/in, gpm, psi) to the metric unit shown in the key.\n"
                    f"4. Return numeric values cleanly with units only where needed (e.g., '121' for kW, '21900' for kg)."
                )

                try:
                    response = model.generate_content(contents=[file_part, prompt])
                    raw_text = response.text.strip()
                    raw_text = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_text)
                    extracted_json = json.loads(raw_text.strip())
                    extracted_json["Machine"] = current_machine
                    extracted_json["Category"] = current_category
                    extracted_json["Machine Type"] = selected_machine_type
                    db[f"{current_machine} ({current_category})"] = extracted_json
                    scanned_count += 1
                except Exception as e:
                    st.error(f"Scan failed for '{current_machine}'. Error: {e}")

                progress_bar.progress((index + 1) / len(uploaded_files))

            if scanned_count > 0:
                status_text.text("Syncing extracted machines to database & GitHub...")
                ok, msg = save_db(db, commit_msg=f"Auto-Sync: Added/updated {scanned_count} machine(s)")
                if ok:
                    st.success(f"Extraction complete ({scanned_count} machine(s)). {msg}.")
                else:
                    st.warning(f"Saved locally, but {msg}")
                time.sleep(1.5)
                st.rerun()

# ==============================================================================
# MODE 2: DATABASE
# ==============================================================================
elif app_mode == "Database":
    st.markdown("### MACHINE DATABASE (LIVE EDITOR)")
    if db:
        col_filter_type, col_filter_cat, col_delete = st.columns(3)
        all_types = sorted(list(set([v.get("Machine Type", "Tracked Excavator") for v in db.values()])))
        with col_filter_type:
            type_filter = st.selectbox("Filter by Machine Type:", ["All"] + all_types)
        with col_filter_cat:
            cat_options = ["All"]
            if type_filter != "All":
                cat_options += CATEGORIES.get(type_filter, [])
            else:
                for cats in CATEGORIES.values():
                    cat_options += cats
            cat_filter = st.selectbox("Filter by SANY Class:", cat_options)
        with col_delete:
            to_delete = st.selectbox("Remove faulty record:", options=["None"] + list(db.keys()))
            if st.button("DELETE RECORD", use_container_width=True):
                if to_delete != "None":
                    del db[to_delete]
                    save_db(db, commit_msg=f"Auto-Sync: Deleted {to_delete}")
                    st.rerun()

        st.markdown("---")
        df_lib = pd.DataFrame(list(db.values()))
        if "Category" in df_lib.columns:
            df_lib = df_lib.rename(columns={"Category": "Class"})
        if "Machine Type" not in df_lib.columns:
            df_lib["Machine Type"] = "Tracked Excavator"

        cols = ["Machine", "Machine Type", "Class"] + [c for c in df_lib.columns if c not in ["Machine", "Machine Type", "Class"]]
        df_lib = df_lib[cols]
        if type_filter != "All":
            df_lib = df_lib[df_lib["Machine Type"] == type_filter]
        if cat_filter != "All":
            df_lib = df_lib[df_lib["Class"] == cat_filter]

        edited_df = st.data_editor(df_lib, use_container_width=True, num_rows="dynamic")
        if st.button("SAVE DATABASE CHANGES", type="primary", use_container_width=True):
            new_db = {}
            for _, row in edited_df.iterrows():
                if pd.isna(row.get("Machine")) or not str(row.get("Machine")).strip():
                    continue
                cls_val = row["Class"] if "Class" in row and pd.notna(row["Class"]) else row.get("Category", "")
                new_key = f"{row['Machine']} ({cls_val})"
                row_dict = row.to_dict()
                if "Class" in row_dict:
                    row_dict["Category"] = row_dict.pop("Class")
                new_db[new_key] = {k: v for k, v in row_dict.items() if pd.notna(v)}
            ok, msg = save_db(new_db, commit_msg="Auto-Sync: Manual DB edit")
            db.clear()
            db.update(new_db)
            if ok:
                st.success(f"Database updated! {msg}.")
            else:
                st.warning(msg)
            time.sleep(1)
            st.rerun()

        st.markdown("---")
        excel_buffer_lib = io.BytesIO()
        with pd.ExcelWriter(excel_buffer_lib, engine="openpyxl") as writer:
            df_lib.to_excel(writer, index=False)
        st.download_button("DOWNLOAD DATABASE (.xlsx)", excel_buffer_lib.getvalue(), "RivalRadar_Database.xlsx", use_container_width=True)
    else:
        st.info("The database is currently empty. Upload datasheets in the Scanner tab first.")

# ==============================================================================
# MODE 3: PRODUCT COMPARISON
# ==============================================================================
elif app_mode == "Product Comparison":
    st.markdown("### PRODUCT COMPARISON (THE ARENA)")
    if not db:
        st.info("No data available yet.")
    else:
        arena_type = st.radio("Filter Arena By Machine Type:", MACHINE_TYPES, horizontal=True)
        filtered_db_keys = [k for k, v in db.items() if v.get("Machine Type", "Tracked Excavator") == arena_type]
        if not filtered_db_keys:
            st.warning(f"No machines found for '{arena_type}' in the database.")
        else:
            arena_col1, arena_col2 = st.columns(2)
            with arena_col1:
                baseline_sel = st.selectbox("Own Product (SANY Baseline):", options=filtered_db_keys)
            with arena_col2:
                competitors_sel = st.multiselect("Competitor Models:", options=[k for k in filtered_db_keys if k != baseline_sel])

            st.markdown("---")
            all_available_params = PARAMS[arena_type] + st.session_state.custom_params[arena_type]

            if arena_type == "Tracked Excavator":
                default_params = ["Operating Weight (kg)", "Net Power (kW)", "Max Digging Depth (mm)", "Breakout Force - Bucket (kN)", "AUX 1 Flow (l/min)"]
            elif arena_type == "Wheeled Excavator":
                default_params = ["Operating Weight with Blade (kg)", "Net Power (kW)", "Max Travel Speed High (km/h)", "Breakout Force (kN)", "Tail Swing Radius (mm)"]
            elif arena_type == "Mining Excavator":
                default_params = ["Operating Weight - Backhoe (kg)", "Gross Power (kW)", "Standard Bucket Capacity - Backhoe (m3)", "Breakout Force (kN)", "Max Digging Depth (mm)"]
            else:
                default_params = ["Operating Weight (kg)", "Rated Payload (kg)", "Static Tipping Load - Full Turn (kg)", "Standard Bucket Capacity Heaped (m3)", "Total Cycle Time (s)"]

            compare_params = st.multiselect(
                "Select parameters for Matrix & AI Analysis:",
                options=all_available_params,
                default=[p for p in default_params if p in all_available_params]
            )
            ai_persona = st.radio("Select AI Persona:", ["Sales Mode (Punchy, Strategic, ROI & Sales Focus)", "R&D Mode (Technical, Analytical, Engineering & Structure)"])
            c1, c2, c3 = st.columns(3)
            with c1:
                pwr_charts = st.checkbox("Visual Charts", value=True)
            with c2:
                pwr_ampel = st.checkbox("Strengths / Weaknesses", value=True)
            with c3:
                pwr_pitch = st.checkbox("Sales / Tech Arguments", value=True)

            if st.button("GENERATE COMPARISON", type="primary", use_container_width=True):
                if not competitors_sel or not compare_params:
                    st.warning("Please select at least one competitor and one parameter.")
                else:
                    baseline_row = db[baseline_sel]
                    competitor_rows = [db[k] for k in competitors_sel]
                    battle_data = [baseline_row] + competitor_rows
                    df_battle_full = pd.DataFrame(battle_data).drop(columns=["Category", "Machine Type", "Class"], errors="ignore")
                    df_battle_filtered = df_battle_full[["Machine"] + [p for p in compare_params if p in df_battle_full.columns]]
                    st.session_state.current_df_battle = df_battle_filtered

                    st.markdown("---")
                    st.write("### Raw Data Matrix (Filtered)")
                    st.dataframe(df_battle_filtered.set_index("Machine").T, use_container_width=True)

                    if pwr_charts:
                        st.markdown("---")
                        st.write("### Visual Performance Comparison")
                        chart_cols = st.columns(2)
                        col_idx = 0
                        for metric in compare_params:
                            if metric in df_battle_filtered.columns:
                                chart_data = [
                                    {"Machine": row["Machine"], metric: extract_number(row.get(metric))}
                                    for _, row in df_battle_filtered.iterrows()
                                    if extract_number(row.get(metric)) is not None
                                ]
                                if chart_data:
                                    chart = alt.Chart(pd.DataFrame(chart_data)).mark_bar().encode(
                                        x=alt.X("Machine", title=None, axis=alt.Axis(labelAngle=-35)),
                                        y=alt.Y(metric, title=None),
                                        color=alt.Color("Machine", legend=None),
                                        tooltip=["Machine", metric]
                                    ).properties(height=280, title=metric)
                                    with chart_cols[col_idx % 2]:
                                        st.altair_chart(chart, use_container_width=True)
                                    col_idx += 1

                    if pwr_ampel or pwr_pitch:
                        if not api_key:
                            st.error("API Key missing for AI Competitive Analysis.")
                        else:
                            st.markdown("---")
                            st.write("### AI Competitive Analysis")
                            with st.spinner("Computing exact spec deltas & generating briefing..."):
                                baseline_name = baseline_row["Machine"]
                                competitor_names = [r["Machine"] for r in competitor_rows]
                                exact_deltas = compute_comparison_deltas(baseline_row, competitor_rows, compare_params)

                                is_sales = "Sales" in ai_persona
                                sys_inst = (
                                    f"You are a {'Senior Sales Strategist' if is_sales else 'Principal R&D Construction Machinery Engineer'} at SANY Europe. "
                                    "Base every claim strictly on the pre-computed numerical deltas provided. Never invent specs. "
                                    "CRITICAL FORMAT RULE: Never use Markdown tables. Use plain section headers and short bullet points starting with '* ' so the text exports cleanly to PowerPoint."
                                )

                                prompt_parts = [
                                    f"Evaluate SANY baseline '{baseline_name}' against {', '.join(competitor_names)} ({arena_type}).",
                                    f"\nPre-Computed Technical Deltas:\n{exact_deltas}\n"
                                ]
                                if pwr_ampel:
                                    prompt_parts.append(
                                        "Section 1 - Technical Scorecard:\n"
                                        "List the decisive wins, ties, and deficits of SANY vs competitors with exact % figures as short bullets (* )."
                                    )
                                if pwr_pitch:
                                    if is_sales:
                                        prompt_parts.append(
                                            "Section 2 - Deal-Winning Field Arguments:\n"
                                            "Provide 3-5 punchy 1-sentence customer arguments highlighting productivity, hydraulic/attachment capability, or TCO advantages, plus how to counter competitor strengths."
                                        )
                                    else:
                                        prompt_parts.append(
                                            "Section 2 - R&D Engineering Takeaways:\n"
                                            "Provide 3-5 concise engineering observations (power-to-weight balance, hydraulic flow density, digging envelope trade-offs, counterweight/stability implications)."
                                        )

                                try:
                                    model = get_gemini_model(selected_model_name, system_instruction=sys_inst, temperature=0.2)
                                    response = model.generate_content("\n".join(prompt_parts))
                                    st.session_state.ai_analysis_cache = response.text
                                    st.markdown(response.text)
                                except Exception as e:
                                    st.error(f"AI Analysis failed: {e}")

            if st.session_state.get("ai_analysis_cache") and competitors_sel and "current_df_battle" in st.session_state:
                st.markdown("---")
                baseline_name = db[baseline_sel]["Machine"]
                ppt_file = create_pitch_deck(
                    baseline_name,
                    [db[k]["Machine"] for k in competitors_sel],
                    st.session_state.ai_analysis_cache,
                    st.session_state.current_df_battle
                )
                st.download_button(
                    "DOWNLOAD PITCH DECK (.pptx)",
                    data=ppt_file.getvalue(),
                    file_name=f"SANY_Pitch_{baseline_name}.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    use_container_width=True,
                    type="primary"
                )

# ==============================================================================
# MODE 4: NEWS RADAR (FIXED RSS + RICH AI INTELLIGENCE)
# ==============================================================================
elif app_mode == "News Radar":
    st.markdown("### 📡 OEM NEWS RADAR")
    oem_list = [
        "Caterpillar", "Komatsu", "Volvo Construction Equipment", "Liebherr",
        "Develon", "Yanmar", "Kubota", "Hitachi Construction Machinery", "Wacker Neuson", "Takeuchi"
    ]

    col1, col2, col3, col4 = st.columns([2, 1.5, 1.2, 1])
    with col1:
        selected_oem = st.selectbox("Target OEM:", ["All Competitors"] + oem_list)
    with col2:
        search_focus = st.selectbox("Focus Area:", ["Excavator", "Wheel Loader", "Electrification / Zero Emission", "Corporate / Tech"])
    with col3:
        market_region = st.selectbox("Region / Feed:", ["Global (EN)", "DACH / Europe (DE)"])
    with col4:
        timeframe_days = st.selectbox("Timeframe:", [7, 30, 90], index=1, format_func=lambda d: f"Last {d} days")

    button_text = "INITIATE RADAR SWEEP FOR ALL" if selected_oem == "All Competitors" else f"INITIATE RADAR SWEEP FOR {selected_oem.upper()}"
    if st.button(button_text, type="primary", use_container_width=True):
        if not api_key:
            st.error("ACCESS DENIED: Please provide a valid API Key to use the AI Briefing.")
        else:
            with st.spinner("Intercepting RSS feeds, filtering noise & generating intelligence briefing..."):
                limit = 12 if selected_oem == "All Competitors" else 7
                items = fetch_oem_news(selected_oem, oem_list, search_focus, market_region, timeframe_days, max_items=limit)

                if not items:
                    st.session_state.news_items = []
                    st.session_state.news_briefing = ""
                    st.warning("No recent equipment news found for this filter. Try expanding the timeframe to 90 days or switching Region.")
                else:
                    st.session_state.news_items = items
                    st.session_state.news_query_label = f"{selected_oem} | {search_focus} ({market_region}, {timeframe_days}d)"

                    feed_digest = []
                    for idx, item in enumerate(items, 1):
                        src = f" [{item['source']}]" if item["source"] else ""
                        snip = f"\n   Context: {item['snippet']}" if item["snippet"] else ""
                        feed_digest.append(f"{idx}. ({item['published']}){src} {item['title']}{snip}")

                    target_text = "key global/European construction equipment competitors" if selected_oem == "All Competitors" else f"competitor {selected_oem}"
                    sys_inst = (
                        "You are a Senior Competitive Intelligence & Product Strategy Analyst for SANY Europe. "
                        "Analyze real industry news signals and ignore generic financial/stock market noise. "
                        "Be concrete: name exact machine models, tonnage classes, drivetrains, and countries/regions mentioned in the feed."
                    )
                    briefing_prompt = (
                        f"Analyze these verified recent news signals about {target_text} (Focus: {search_focus}):\n\n"
                        + "\n".join(feed_digest)
                        + "\n\nProvide a crisp, structured Intelligence Briefing in English (no tables) with these 3 sections:\n"
                        "**1. Product & Technology Launches**\n"
                        "- Bullet points of concrete machine releases, spec updates, or electrification/tech moves (or state 'No major hardware launches in this window').\n"
                        "**2. Market, Dealer & Strategic Shifts**\n"
                        "- Bullet points of partnerships, factory/dealer expansions, or regulatory/EU moves.\n"
                        "**3. Actionable Takeaway for SANY Europe**\n"
                        "- 2 concrete sentences on what SANY Product Management / Sales should watch or counter."
                    )

                    try:
                        model = get_gemini_model(selected_model_name, system_instruction=sys_inst, temperature=0.2)
                        st.session_state.news_briefing = model.generate_content(briefing_prompt).text
                    except Exception as e:
                        st.session_state.news_briefing = f"AI Briefing failed: {e}"

    if st.session_state.get("news_items"):
        st.markdown("---")
        st.markdown(f"#### 🧠 AI STRATEGY BRIEFING — `{st.session_state.news_query_label}`")
        st.markdown(st.session_state.news_briefing)

        st.markdown("---")
        st.markdown(f"#### 📡 INTERCEPTED SIGNALS ({len(st.session_state.news_items)} UNIQUE ARTICLES)")
        for item in st.session_state.news_items:
            src_badge = f" • **{item['source']}**" if item["source"] else ""
            st.markdown(f"**[{item['title']}]({item['link']})**")
            st.caption(f"Published: {item['published']}{src_badge}")
            if item["snippet"]:
                st.write(item["snippet"])

# ==============================================================================
# MODE 5: VIDEO INTELLIGENCE
# ==============================================================================
elif app_mode == "Video Intelligence":
    st.markdown("### 🎬 VIDEO INTELLIGENCE (R&D OPERATOR SENTIMENT)")
    st.info("R&D Focus: Paste YouTube transcripts or operator walkaround notes to extract structured engineering feedback into a PowerPoint report.")

    target_machine = st.text_input("Target Machine / Competitor (e.g., CAT 320, Liebherr R 920, Wacker Neuson EW100):", placeholder="Enter machine model...")

    st.markdown("---")
    st.markdown("#### TRANSCRIPT PROCESSING & PPT GENERATION")
    num_videos = st.number_input("How many sources do you want to feed?", min_value=1, max_value=5, value=2)

    manual_inputs = []
    for i in range(num_videos):
        with st.expander(f"Data Feed - Source {i + 1}", expanded=True):
            v_title = st.text_input("Source Link or Channel/Title (appears on PPT slide)", placeholder="e.g. https://youtube.com/... or Bauforum24 Review", key=f"mtitle_{i}")
            v_text = st.text_area("Raw Transcript / Operator Notes", placeholder="Paste the transcript or field notes here...", height=160, key=f"mtext_{i}")
            manual_inputs.append({"title": v_title, "link": v_title, "text": v_text})

    if st.button("⚙️ GENERATE R&D PPT DECK", type="primary", use_container_width=True):
        if not api_key:
            st.error("ACCESS DENIED: Please provide a valid API Key.")
        elif not target_machine.strip():
            st.warning("Please enter a target machine model above.")
        else:
            valid_inputs = [m for m in manual_inputs if m["text"].strip()]
            if not valid_inputs:
                st.warning("Please provide at least one transcript or note.")
            else:
                status_placeholder = st.empty()
                progress_bar = st.progress(0)

                sys_inst = (
                    "You are a Principal R&D Construction Machinery Engineer extracting objective field feedback from operator reviews. "
                    "Focus strictly on hydraulics, controllability, power/cycle speed, cab ergonomics, visibility, maintenance access, and build quality. "
                    "Ignore YouTube intro/outro fluff and sponsor reads."
                )
                model = get_gemini_model(selected_model_name, system_instruction=sys_inst, temperature=0.2)

                videos_data = []
                full_transcripts_for_exec = ""

                for idx, source in enumerate(valid_inputs):
                    status_placeholder.info(f"Phase 1: Structuring R&D data for Source {idx + 1}/{len(valid_inputs)}...")
                    title = source["title"].strip() if source["title"].strip() else f"Field Source {idx + 1}"

                    prompt = (
                        f"Analyze this transcript/notes for the '{target_machine}'.\n"
                        f"Extract 4 to 5 concise, factual bullet points covering: hydraulics/controllability, cab/ergonomics, serviceability, and concrete pros/cons.\n"
                        f"Rules: English only. Start every bullet with '* '. NO markdown headers (#) or bold (**). Be specific.\n\n"
                        f"Raw Text:\n{source['text'][:50000]}"
                    )

                    try:
                        vid_summary = model.generate_content(prompt).text
                    except Exception as e:
                        vid_summary = f"* Error processing feed: {e}"

                    full_transcripts_for_exec += f"\n\nSource: {title}\n{vid_summary}"
                    videos_data.append({"title": title, "link": title, "summary": vid_summary})
                    progress_bar.progress((idx + 1) / (len(valid_inputs) + 1))

                status_placeholder.info("Phase 2: Synthesizing Global R&D Executive Summary...")
                exec_prompt = (
                    f"Synthesize all extracted field feedback regarding the {target_machine}:\n"
                    f"{full_transcripts_for_exec}\n\n"
                    "Format the output using these exact two section lines (English only, plain text, no ### or **):\n"
                    "Operator Praises (The Good):\n"
                    "* [factual strength]\n\n"
                    "Operator Complaints (The Bad):\n"
                    "* [factual weakness or design flaw]\n\n"
                    "Keep each bullet sharp, technical, and strictly grounded in the sources."
                )

                try:
                    exec_summary_text = model.generate_content(exec_prompt).text
                except Exception as e:
                    exec_summary_text = f"Error generating executive summary: {e}"

                progress_bar.progress(1.0)
                st.session_state.video_intel_videos = videos_data
                st.session_state.video_intel_summary = exec_summary_text
                st.session_state.video_intel_machine = target_machine.strip()
                status_placeholder.success("✅ R&D Analysis Complete! Pitch Deck is ready.")

    if st.session_state.get("video_intel_summary"):
        st.markdown("---")
        st.markdown("#### 🧠 R&D EXECUTIVE SUMMARY (PREVIEW)")
        st.markdown(st.session_state.video_intel_summary)

        st.markdown("---")
        st.markdown("#### 📥 DOWNLOAD R&D REPORT")
        ppt_file = create_video_intel_deck(
            st.session_state.video_intel_machine,
            st.session_state.video_intel_videos,
            st.session_state.video_intel_summary
        )
        st.download_button(
            label="DOWNLOAD R&D VIDEO INTEL DECK (.pptx)",
            data=ppt_file.getvalue(),
            file_name=f"SANY_RnD_Intel_{st.session_state.video_intel_machine.replace(' ', '_')}.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True,
            type="primary"
        )
