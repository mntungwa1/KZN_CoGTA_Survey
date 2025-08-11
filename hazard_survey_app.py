import streamlit as st
st.set_page_config(page_title="KZN Hazard Risk Assessment", layout="wide")
st.markdown("<style>div.block-container{padding-top: 1rem;}</style>", unsafe_allow_html=True)

import os, re, zipfile, smtplib, sys
from pathlib import Path
from datetime import datetime, date
from email.message import EmailMessage

import pandas as pd
import geopandas as gpd
import folium
try:
    from streamlit_folium import st_folium
except ImportError:
    st.error("Missing dependency: streamlit-folium. Install with 'pip install streamlit-folium'.")
    st.stop()

from shapely.geometry import Point

# =========================
# SAFE SECRET HELPERS
# =========================
def _secrets_dict():
    try:
        return dict(st.secrets)
    except Exception:
        return {}

_SECRETS = _secrets_dict()

def _s(key, default=""):
    """Secrets with env fallback; trims strings."""
    val = _SECRETS.get(key, os.getenv(key, default))
    if isinstance(val, str):
        return val.strip()
    return val if val is not None else default

# =========================
# CONFIG / STORAGE (SESSION-BASED)
# =========================
DEFAULT_WIN_BASE = Path(r"C:\temp\KZN")   # exact path as requested
DEFAULT_NIX_BASE = Path.cwd() / "kzn_data"

# Optional remote sources if you add URLs to secrets.toml
HAZARDS_URL  = _s("HAZARDS_URL", "")
WARDS_URL    = _s("WARDS_URL", "")

EMAIL_ADDRESS   = _s("EMAIL_ADDRESS", "")
EMAIL_PASSWORD  = _s("EMAIL_PASSWORD", "")
APP_PASSWORD    = _s("APP_PASSWORD", "kzn!23@")
ADMIN_PASSWORD  = _s("ADMIN_PASSWORD", "kzn!23&")
ADMIN_EMAILS    = list({_s("ADMIN_EMAIL", ""), EMAIL_ADDRESS, "dingaanm@gmail.com"} - {""})

LOGO_PATH = "Logo.png"
SRK_LOGO_PATH = "SRK_Logo.png"

EXCEL_PATH_NAME   = "RiskAssessmentTool.xlsm"
GEOJSON_PATH_NAME = "KZN_wards.geojson"

def resolve_base_dir():
    """Order of precedence: session override -> secrets.BASE_DIR -> env BASE_DIR -> OS default"""
    override = st.session_state.get("base_dir_override", "").strip()
    if override:
        return Path(override)

    base_dir_secret = _s("BASE_DIR", "")
    if base_dir_secret:
        return Path(base_dir_secret)

    base_dir_env = os.getenv("BASE_DIR", "").strip()
    if base_dir_env:
        return Path(base_dir_env)

    return DEFAULT_WIN_BASE if os.name == "nt" else DEFAULT_NIX_BASE

def ensure_dirs(path: Path):
    for p in (path, path / "Responses", path / "uploads"):
        p.mkdir(parents=True, exist_ok=True)

def test_write_permission(path: Path):
    try:
        ensure_dirs(path)
        testfile = path / ".write_test"
        with open(testfile, "w", encoding="utf-8") as f:
            f.write("ok")
        testfile.unlink(missing_ok=True)
        return True, ""
    except Exception as e:
        return False, str(e)

def set_storage(base_dir: Path):
    """Initialize session-based storage variables and write-check."""
    base_dir = Path(base_dir)
    ensure_dirs(base_dir)
    ok, err = test_write_permission(base_dir)

    st.session_state["BASE_DIR"]    = base_dir
    st.session_state["SAVE_DIR"]    = base_dir / "Responses"
    st.session_state["MASTER_CSV"]  = base_dir / "all_submissions.csv"
    st.session_state["UPLOADS_DIR"] = base_dir / "uploads"
    st.session_state["WRITE_OK"]    = ok
    st.session_state["WRITE_ERR"]   = err

# Initialize storage once
if "BASE_DIR" not in st.session_state:
    set_storage(resolve_base_dir())

# =========================
# DATA LOADERS (CACHED)
# =========================
@st.cache_resource(show_spinner=False)
def load_hazards_from_excel(path: Path):
    try:
        df = pd.read_excel(path, sheet_name="Hazard information", skiprows=1, engine="openpyxl")
        return df.iloc[:, 0].dropna().astype(str).tolist()
    except ImportError:
        st.error("Missing dependency: openpyxl. Install with `pip install openpyxl`.")
        raise
    except Exception as e:
        raise RuntimeError(f"Failed to read hazards from '{path}': {e}")

@st.cache_resource(show_spinner=False)
def load_ward_gdf(path: Path):
    gdf = gpd.read_file(path)
    if gdf.crs is None:
        gdf.set_crs(epsg=4326, inplace=True)
    else:
        gdf = gdf.to_crs(epsg=4326)
    try:
        gdf["__geom_display__"] = gdf.geometry.simplify(0.0015, preserve_topology=True)
    except Exception:
        gdf["__geom_display__"] = gdf.geometry
    _ = gdf.sindex
    return gdf

# =========================
# FILE SOURCE HELPERS
# =========================
def safe_filename(name):
    return re.sub(r'[^A-Za-z0-9_-]', '_', str(name or ""))

def hazards_source_ui():
    uploads_dir = st.session_state["UPLOADS_DIR"]
    excel_local = Path(EXCEL_PATH_NAME)

    if excel_local.exists():
        try:
            return load_hazards_from_excel(excel_local)
        except Exception as e:
            st.error(str(e))

    excel_dl = uploads_dir / EXCEL_PATH_NAME
    if excel_dl.exists():
        try:
            return load_hazards_from_excel(excel_dl)
        except Exception as e:
            st.error(str(e))

    if HAZARDS_URL:
        try:
            import requests  # optional
            r = requests.get(HAZARDS_URL, timeout=20)
            r.raise_for_status()
            excel_dl.write_bytes(r.content)
            return load_hazards_from_excel(excel_dl)
        except Exception as e:
            st.warning(f"Could not fetch hazards file from URL. {e}")

    st.warning("RiskAssessmentTool.xlsm not found. Upload an Excel with a 'Hazard information' sheet.")
    up = st.file_uploader("Upload hazards Excel", type=["xls", "xlsx", "xlsm"], key="hazards_up")
    if up:
        tmp = uploads_dir / safe_filename(EXCEL_PATH_NAME)
        tmp.write_bytes(up.read())
        try:
            return load_hazards_from_excel(tmp)
        except Exception as e:
            st.error(f"Could not parse uploaded file: {e}")
    return []

def wards_source_ui():
    uploads_dir = st.session_state["UPLOADS_DIR"]
    geo_local = Path(GEOJSON_PATH_NAME)

    if geo_local.exists():
        try:
            return load_ward_gdf(geo_local)
        except Exception as e:
            st.error(f"Failed to load wards from '{geo_local}': {e}")

    geo_dl = uploads_dir / GEOJSON_PATH_NAME
    if geo_dl.exists():
        try:
            return load_ward_gdf(geo_dl)
        except Exception as e:
            st.error(f"Failed to load wards from '{geo_dl}': {e}")

    if WARDS_URL:
        try:
            import requests  # optional
            r = requests.get(WARDS_URL, timeout=20)
            r.raise_for_status()
            geo_dl.write_bytes(r.content)
            return load_ward_gdf(geo_dl)
        except Exception as e:
            st.warning(f"Could not fetch wards GeoJSON from URL. {e}")

    st.warning("KZN_wards.geojson not found. Upload a GeoJSON of wards with a 'UID' field.")
    up = st.file_uploader("Upload wards GeoJSON", type=["geojson", "json"], key="geojson_up")
    if up:
        tmp = uploads_dir / safe_filename(GEOJSON_PATH_NAME)
        tmp.write_bytes(up.read())
        try:
            return load_ward_gdf(tmp)
        except Exception as e:
            st.error(f"Could not parse uploaded GeoJSON: {e}")
    return None

# ----------- Field mapping (your GeoJSON) -----------
FIELD_MAP_FIXED = {
    "uid": "UID",
    "ward_name": "NAMECODE",
    "ward_code": "GRID_ID",
    "local_muni": "MUNICNAME",
    "district": "DISTRICT_N",
}
def get_attr(row, fld):
    try:
        return row.get(fld)
    except Exception:
        try:
            return row[fld]
        except Exception:
            return None

# =========================
# PERFORMANCE HELPERS
# =========================
def apply_display_geometry(gdf, tol):
    gdf_out = gdf.copy()
    try:
        gdf_out["__geom_display__"] = gdf_out.geometry.simplify(float(tol), preserve_topology=True)
    except Exception:
        gdf_out["__geom_display__"] = gdf_out.geometry
    return gdf_out

def get_tooltip_fields(gdf, compact=False):
    base = [("UID", "UID"), ("NAMECODE", "Ward")]
    extra = [("GRID_ID", "Code"), ("MUNICNAME", "Local Municipality"), ("DISTRICT_N", "District")]
    candidates = base if compact else (base + extra)

    fields, aliases, seen = [], [], set()
    for col, label in candidates:
        if col in gdf.columns and col not in seen:
            fields.append(col)
            aliases.append(label + ":")
            seen.add(col)
    return fields, aliases

# =========================
# EMAIL
# =========================
def email_configured():
    return bool(EMAIL_ADDRESS and EMAIL_PASSWORD)

def send_email(subject, body, to_emails, attachments):
    if not email_configured():
        st.info("Email not configured (missing EMAIL_ADDRESS or EMAIL_PASSWORD). Skipping email send.")
        return
    try:
        msg = EmailMessage()
        msg["Subject"] = subject
        msg["From"] = EMAIL_ADDRESS
        msg["To"] = ", ".join(to_emails)
        msg.set_content(body)

        for fp in attachments or []:
            try:
                if fp and Path(fp).exists():
                    with open(fp, "rb") as f:
                        data = f.read()
                    msg.add_attachment(
                        data, maintype="application", subtype="octet-stream",
                        filename=Path(fp).name
                    )
            except Exception as e:
                st.warning(f"Could not attach {fp}: {e}")

        # SSL first
        try:
            with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as smtp:
                smtp.login(EMAIL_ADDRESS, EMAIL_PASSWORD)
                smtp.send_message(msg)
            st.success(f"Email sent to {to_emails}!")
            return
        except smtplib.SMTPAuthenticationError:
            pass

        # Fallback TLS
        with smtplib.SMTP("smtp.gmail.com", 587, timeout=30) as smtp:
            smtp.ehlo()
            smtp.starttls()
            smtp.login(EMAIL_ADDRESS, EMAIL_PASSWORD)
            smtp.send_message(msg)
        st.success(f"Email sent to {to_emails}! (TLS)")
    except smtplib.SMTPAuthenticationError as e2:
        st.error(
            "Gmail authentication failed. Use a Google App Password (with 2-Step Verification) "
            f"and ensure EMAIL_ADDRESS matches the account. Details: {e2}"
        )
    except Exception as e:
        st.error(f"Failed to send email: {e}")

# =========================
# SAVE RESPONSES
# =========================
def ensure_save_dir():
    base_dir = st.session_state["BASE_DIR"]
    ensure_dirs(base_dir)

def append_to_master_csv(df):
    ensure_save_dir()
    master_csv = st.session_state["MASTER_CSV"]
    df.to_csv(master_csv, mode="a", header=not master_csv.exists(), index=False, encoding="utf-8")

def save_responses(responses, name, ward_uid, email, date_filled,
                   district_municipality=None, local_municipality=None, extra_info=None, ward_name=None):
    ensure_save_dir()
    save_dir = st.session_state["SAVE_DIR"]

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base_filename = f"{safe_filename(ward_uid)}_{safe_filename(name)}_{timestamp}"
    csv_path = save_dir / f"{base_filename}.csv"
    pdf_path = save_dir / f"{base_filename}.pdf"
    docx_path = save_dir / f"{base_filename}.docx"

    df = pd.DataFrame(responses)
    for col in ["Hazard", "Question", "Response"]:
        if col not in df.columns:
            df[col] = ""

    df.insert(0, "Respondent Name", name)
    df.insert(1, "District Municipality", district_municipality)
    df.insert(2, "Local Municipality", local_municipality)
    df.insert(3, "UID", ward_uid)
    df.insert(4, "Ward Name", ward_name)
    df.insert(5, "Email", email)
    df.insert(6, "Extra Info", extra_info)
    df.insert(7, "Date", date_filled)
    df.to_csv(csv_path, index=False, encoding="utf-8")
    append_to_master_csv(df)

    # DOCX
    docx_created = True
    try:
        from docx import Document
        doc = Document()
        doc.add_heading("KZN Hazard Risk Assessment Survey", 0)
        meta = [
            ("Name", name),
            ("District Municipality", district_municipality),
            ("Local Municipality", local_municipality),
            ("UID", ward_uid),
            ("Ward Name", ward_name),
            ("Email", email),
            ("Extra Info", extra_info),
            ("Date", date_filled),
        ]
        for k, v in meta:
            doc.add_paragraph(f"{k}: {v}")
        for _, row in df.iterrows():
            doc.add_paragraph(f"Hazard: {row['Hazard']} | Question: {row['Question']} | Response: {row['Response']}")
        doc.save(str(docx_path))
    except Exception as e:
        st.warning(f"DOCX not created (python-docx missing or failed): {e}")
        docx_created = False
        docx_path = None

    # PDF (robust)
    pdf_created = True
    try:
        from fpdf import FPDF  # fpdf2

        def _soft_wrap_token(token: str, chunk: int = 40) -> str:
            """Insert spaces inside very long 'words' so fpdf can wrap them."""
            token = str(token or "")
            if len(token) <= chunk:
                return token
            return " ".join(token[i:i+chunk] for i in range(0, len(token), chunk))

        def _soft_wrap_text(s: str) -> str:
            s = str(s or "").replace("\t", " ")
            parts = s.split(" ")
            parts = [_soft_wrap_token(p, 40) if len(p) > 60 else p for p in parts]
            return " ".join(parts)

        pdf = FPDF()
        pdf.set_margins(12, 12, 12)
        pdf.set_auto_page_break(auto=True, margin=12)
        pdf.add_page()
        pdf.set_font("Arial", "B", 16)
        pdf.cell(0, 10, txt="KZN Hazard Risk Assessment Survey", ln=True, align="C")

        pdf.set_font("Arial", size=11)
        epw = pdf.w - pdf.l_margin - pdf.r_margin  # effective page width

        # Meta
        meta_lines = [
            f"Name: {name}",
            f"UID: {ward_uid}",
            f"Ward Name: {ward_name}",
            f"Email: {email}",
            f"Date: {date_filled}",
            f"District Municipality: {district_municipality}",
            f"Local Municipality: {local_municipality}",
            f"Extra Info: {extra_info}",
        ]
        for line in meta_lines:
            pdf.set_x(pdf.l_margin)
            line = _soft_wrap_text(line)
            pdf.multi_cell(epw, 8, txt=str(line or ""))

        pdf.ln(2)

        # Body
        for _, row in df.iterrows():
            hazard   = _soft_wrap_text(row.get("Hazard", ""))
            question = _soft_wrap_text(row.get("Question", ""))
            resp     = _soft_wrap_text(row.get("Response", ""))

            text = f"Hazard: {hazard} | Question: {question} | Response: {resp}"

            # Try; if width error, force-break long runs
            try:
                pdf.set_x(pdf.l_margin)
                pdf.multi_cell(epw, 7, txt=text)
            except Exception:
                safe_text = _soft_wrap_text(re.sub(r'(\S{30})', r'\1 ', str(text or "")))
                pdf.set_x(pdf.l_margin)
                pdf.multi_cell(epw, 7, txt=safe_text)

        pdf.output(str(pdf_path))

    except Exception as e:
        st.warning(f"PDF not created (fpdf/fpdf2 missing or failed): {e}")
        pdf_created = False
        pdf_path = None

    return csv_path, (docx_path if docx_created else None), (pdf_path if pdf_created else None)

def create_zip(local_municipality, files):
    save_dir = st.session_state["SAVE_DIR"]
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    zip_name = f"{safe_filename(local_municipality) or 'KZN'}_{timestamp}.zip"
    zip_path = save_dir / zip_name
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zipf:
        for file in files:
            try:
                if file and Path(file).exists():
                    zipf.write(file, Path(file).name)
            except Exception:
                pass
    return zip_path

# =========================
# QUESTIONS (radio flow + optional grid)
# =========================
questions_with_descriptions = {
    "Has this hazard occurred in the past?": [
        "0 - Has not occurred and has no chance of occurrence",
        "1 - Has not occurred but there is real potential for occurrence",
        "2 - Has occurred but only once",
        "3 - Has occurred but only a few times or rarely",
        "4 - Has occurred regularly or at least once a year",
        "5 - Occurs multiple times during a single year",
    ],
    "How is the trend changing?": [
        "0 - Unknown / Not applicable",
        "1 - Decreasing",
        "2 - Stable",
        "3 - Marginally increasing",
        "4 - Increasing",
        "5 - Increasing rapidly",
    ],
}
capacity_questions = [
    "Sufficient staff/human resources",
    "Experience and special knowledge",
    "Equipment availability",
    "Adequate funding/budget allocation",
    "Facilities and infrastructure for response",
    "Prevention and mitigation plans",
    "Response and recovery plans",
    "Community awareness and training programs",
    "Early warning systems in place",
    "Coordination with local authorities and partners",
]
capacity_options = ["Strongly Disagree", "Disagree", "Neutral", "Agree", "Strongly Agree"]

def build_hazard_questions(hazards_to_ask):
    """Original radio-only UI: keys are 'hazard_question' strings."""
    responses = []
    for hazard in hazards_to_ask:
        st.markdown(f"### {hazard}")
        for q, opts in questions_with_descriptions.items():
            response = st.radio(q, opts, key=f"{hazard}_{q}")
            responses.append({"Hazard": hazard, "Question": q, "Response": response})
        for cq in capacity_questions:
            response = st.radio(cq, capacity_options, key=f"{hazard}_{cq}")
            responses.append({"Hazard": hazard, "Question": cq, "Response": response})
        st.divider()
    return responses

# =========================
# MAP
# =========================
def display_map(gdf, compact_tooltip=False):
    # Use simplified geometry if present, and DROP original geometry to avoid JSON serialization of shapely objects
    gdf_display = gdf
    if "__geom_display__" in gdf.columns:
        try:
            gdf_display = gdf.set_geometry("__geom_display__", drop=True)
        except Exception:
            gdf_display = gdf

    # (Extra safety) remove any other accidental geometry-typed columns
    for col in list(gdf_display.columns):
        if col != gdf_display.geometry.name:
            try:
                if getattr(gdf_display[col].dtype, "name", "") == "geometry":
                    gdf_display = gdf_display.drop(columns=[col])
            except Exception:
                pass

    try:
        minx, miny, maxx, maxy = gdf_display.total_bounds
        center_lat = (miny + maxy) / 2.0
        center_lng = (minx + maxx) / 2.0
        start_zoom = 7
    except Exception:
        center_lat, center_lng, start_zoom = -28.6, 31.0, 7

    m = folium.Map(location=[center_lat, center_lng], zoom_start=start_zoom, tiles="OpenStreetMap", control_scale=True)

    fields, aliases = get_tooltip_fields(gdf_display, compact=compact_tooltip)
    gj = folium.GeoJson(
        data=gdf_display.__geo_interface__,
        style_function=lambda x: {"fillColor": "#3186cc", "color": "black", "weight": 1, "fillOpacity": 0.35},
        highlight_function=lambda x: {"fillColor": "#ffcc00", "color": "black", "weight": 2, "fillOpacity": 0.65},
        name="Wards",
        overlay=True,
        control=True,
        tooltip=folium.GeoJsonTooltip(fields=fields, aliases=aliases, sticky=True) if fields else None,
    )
    gj.add_to(m)
    folium.LayerControl(collapsed=True).add_to(m)
    return st_folium(m, height=700, width=1000)

def pick_feature_from_click(map_data, gdf):
    if not map_data or not map_data.get("last_clicked"):
        return None
    lng = map_data["last_clicked"].get("lng")
    lat = map_data["last_clicked"].get("lat")
    if lng is None or lat is None:
        return None
    pt = Point(lng, lat)
    try:
        sidx = gdf.sindex
        candidates = list(sidx.query(pt, predicate="intersects"))
        sub = gdf.iloc[candidates] if candidates else gdf
    except Exception:
        sub = gdf
    for _, row in sub.iterrows():
        geom = row.geometry
        if geom is not None and (geom.covers(pt) or geom.contains(pt)):
            return row
    return None

# =========================
# AUTH
# =========================
def password_protection():
    if "authenticated" not in st.session_state:
        st.session_state["authenticated"] = False
    password = st.text_input("Enter password to access the app:", type="password")
    if st.button("Login"):
        if password == APP_PASSWORD:
            st.session_state["authenticated"] = True
            st.success("Access granted. Please continue.")
            st.rerun()
        else:
            st.error("Incorrect password.")

# =========================
# STATE RESET
# =========================
def reset_form_state():
    keys_to_clear = [
        "name", "district_municipality", "local_municipality",
        "final_ward", "ward_name", "today", "user_email", "extra_info",
        "hazards_selected", "custom_hazard", "selected_ward",
        "files_saved", "active_tab",
    ]
    for k in keys_to_clear:
        st.session_state.pop(k, None)

def clear_all_state():
    st.session_state.clear()
    try:
        st.cache_data.clear()
    except Exception:
        pass
    st.rerun()

# =========================
# SURVEY FLOW
# =========================
def run_survey():
    st.title("KZN Hazard Risk Assessment Survey")

    # Storage banner & write-check
    base_dir = st.session_state["BASE_DIR"]
    write_ok = st.session_state["WRITE_OK"]
    write_err = st.session_state["WRITE_ERR"]

    st.info(f"Saving submissions to: **{base_dir}**")
    if not write_ok:
        st.error(f"Cannot write to {base_dir}. Error: {write_err}")
        st.stop()

    hazards = hazards_source_ui()
    gdf = wards_source_ui()
    if gdf is None:
        st.stop()

    field_map = FIELD_MAP_FIXED

    tol = st.session_state.get("simplify_tol", 0.0015)
    gdf_for_map = apply_display_geometry(gdf, tol)

    map_data = display_map(gdf_for_map, compact_tooltip=st.session_state.get("tooltip_compact", False))

    row = pick_feature_from_click(map_data, gdf)
    if row is not None:
        clicked_uid   = get_attr(row, field_map["uid"])
        clicked_name  = get_attr(row, field_map["ward_name"])
        clicked_lm    = get_attr(row, field_map["local_muni"])
        clicked_dist  = get_attr(row, field_map["district"])

        if clicked_uid:  st.session_state["selected_ward"] = clicked_uid
        if clicked_name: st.session_state["ward_name"] = clicked_name
        if clicked_lm:   st.session_state["local_municipality"] = clicked_lm
        if clicked_dist: st.session_state["district_municipality"] = clicked_dist

    ward_display = st.session_state.get("selected_ward", "")
    ward_name_display = st.session_state.get("ward_name", "")
    if ward_display:
        msg = f"Selected UID: {ward_display}"
        if ward_name_display:
            msg = f"{msg} | Ward: {ward_name_display}"
        st.success(msg)

    st.subheader("Select Applicable Hazards")
    selected = st.multiselect("Choose hazards:", hazards, key="hazards_selected")
    custom = st.text_input("Other hazard (optional)", key="custom_hazard") if st.checkbox("Add custom hazard") else ""

    if selected or custom:
        if "active_tab" not in st.session_state:
            st.session_state.active_tab = "Respondent Info"

        if st.session_state.active_tab == "Respondent Info":
            st.subheader("Respondent Info")
            st.session_state["name"] = st.text_input("Full Name", st.session_state.get("name", ""))
            st.session_state["district_municipality"] = st.text_input(
                "District Municipality", st.session_state.get("district_municipality", "")
            )
            st.session_state["local_municipality"] = st.text_input(
                "Local Municipality", st.session_state.get("local_municipality", "")
            )
            st.session_state["final_ward"] = ward_display or st.text_input(
                "UID (if not using map)", st.session_state.get("final_ward", "")
            )
            st.session_state["ward_name"] = st.text_input("Ward Name", st.session_state.get("ward_name", ""))
            st.session_state["today"] = st.date_input("Date", value=st.session_state.get("today", date.today()))
            st.session_state["user_email"] = st.text_input("Your Email (optional for receipt)", st.session_state.get("user_email", ""))
            st.session_state["extra_info"] = st.text_area("Any extra information to be added", st.session_state.get("extra_info", ""))

            cols = st.columns(3)
            if cols[0].button("Go to Hazard Risk Evaluation"):
                st.session_state.active_tab = "Hazard Risk Evaluation"
                st.rerun()
            if cols[2].button("Clear cache (refresh data)"):
                st.cache_data.clear()
                st.rerun()

        elif st.session_state.active_tab == "Hazard Risk Evaluation":
            st.subheader("Hazard Risk Evaluation")
            hazards_to_ask = selected + ([custom] if custom else [])

            # Optional grid (default is radio flow)
            use_grid = st.toggle(
                "Use compact table input (optional)",
                value=False,
                help="Tick to edit all answers in one table instead of radios."
            )

            with st.form("hazard_form"):
                responses_to_save = None

                if use_grid:
                    # Build seed table
                    rows = []
                    for hz in hazards_to_ask:
                        rows.append({
                            "Hazard": hz,
                            "Occurred": "",
                            "Trend": "",
                            "Staff": "",
                            "Experience": "",
                            "Equipment": "",
                            "Funding": "",
                            "Facilities": "",
                            "PreventionPlans": "",
                            "ResponsePlans": "",
                            "Awareness": "",
                            "EarlyWarning": "",
                            "Coordination": "",
                        })
                    df_in = pd.DataFrame(rows)

                    options_0to5 = [
                        "0 - Has not occurred and has no chance of occurrence",
                        "1 - Has not occurred but there is real potential for occurrence",
                        "2 - Has occurred but only once",
                        "3 - Has occurred but only a few times or rarely",
                        "4 - Has occurred regularly or at least once a year",
                        "5 - Occurs multiple times during a single year",
                    ]
                    trend_opts = [
                        "0 - Unknown / Not applicable",
                        "1 - Decreasing",
                        "2 - Stable",
                        "3 - Marginally increasing",
                        "4 - Increasing",
                        "5 - Increasing rapidly",
                    ]
                    likert = ["Strongly Disagree", "Disagree", "Neutral", "Agree", "Strongly Agree"]

                    cfg = {
                        "Occurred": st.column_config.SelectboxColumn(options=options_0to5, help="Has this hazard occurred in the past?"),
                        "Trend": st.column_config.SelectboxColumn(options=trend_opts, help="How is the trend changing?"),
                        "Staff": st.column_config.SelectboxColumn(options=likert),
                        "Experience": st.column_config.SelectboxColumn(options=likert),
                        "Equipment": st.column_config.SelectboxColumn(options=likert),
                        "Funding": st.column_config.SelectboxColumn(options=likert),
                        "Facilities": st.column_config.SelectboxColumn(options=likert),
                        "PreventionPlans": st.column_config.SelectboxColumn(options=likert),
                        "ResponsePlans": st.column_config.SelectboxColumn(options=likert),
                        "Awareness": st.column_config.SelectboxColumn(options=likert),
                        "EarlyWarning": st.column_config.SelectboxColumn(options=likert),
                        "Coordination": st.column_config.SelectboxColumn(options=likert),
                    }

                    edited = st.data_editor(
                        df_in, num_rows="fixed", use_container_width=True,
                        column_config=cfg, key="grid_editor"
                    )

                    col1, col2 = st.columns(2)
                    back = col1.form_submit_button("Back to Respondent Info")
                    submit = col2.form_submit_button("Submit Survey")

                    if back:
                        st.session_state.active_tab = "Respondent Info"
                        st.rerun()

                    if submit:
                        responses_to_save = []
                        for _, r in edited.iterrows():
                            # Convert grid rows back to the same structure used by radios
                            responses_to_save.append({"Hazard": r["Hazard"], "Question": "Has this hazard occurred in the past?", "Response": r["Occurred"]})
                            responses_to_save.append({"Hazard": r["Hazard"], "Question": "How is the trend changing?", "Response": r["Trend"]})
                            for q, col in [
                                ("Sufficient staff/human resources","Staff"),
                                ("Experience and special knowledge","Experience"),
                                ("Equipment availability","Equipment"),
                                ("Adequate funding/budget allocation","Funding"),
                                ("Facilities and infrastructure for response","Facilities"),
                                ("Prevention and mitigation plans","PreventionPlans"),
                                ("Response and recovery plans","ResponsePlans"),
                                ("Community awareness and training programs","Awareness"),
                                ("Early warning systems in place","EarlyWarning"),
                                ("Coordination with local authorities and partners","Coordination"),
                            ]:
                                responses_to_save.append({"Hazard": r["Hazard"], "Question": q, "Response": r[col]})

                else:
                    # Original radio flow
                    responses = build_hazard_questions(hazards_to_ask)

                    col1, col2 = st.columns(2)
                    back = col1.form_submit_button("Back to Respondent Info")
                    submit = col2.form_submit_button("Submit Survey")

                    if back:
                        st.session_state.active_tab = "Respondent Info"
                        st.rerun()

                    if submit:
                        responses_to_save = responses

                # Common submit handler
                if submit:
                    if not st.session_state.get("name"):
                        st.error("Please fill in your name.")
                    elif not st.session_state.get("final_ward"):
                        st.error("Please select a ward on the map or enter the UID.")
                    else:
                        csv_file, doc_file, pdf_file = save_responses(
                            responses_to_save or [],
                            st.session_state["name"],
                            st.session_state["final_ward"],
                            st.session_state["user_email"],
                            st.session_state["today"],
                            st.session_state.get("district_municipality"),
                            st.session_state.get("local_municipality"),
                            st.session_state.get("extra_info"),
                            st.session_state.get("ward_name")
                        )
                        zip_file = create_zip(st.session_state.get("local_municipality", ""), [csv_file, doc_file, pdf_file])
                        st.session_state["files_saved"] = (csv_file, doc_file, pdf_file, zip_file)
                        st.success(f"Survey submitted successfully! Files saved in: {st.session_state['SAVE_DIR']}")

                        if st.session_state["user_email"]:
                            send_email(
                                "Your KZN Hazard Survey Submission",
                                "Thank you for completing the survey. Your files are attached as a ZIP archive.",
                                [st.session_state["user_email"]],
                                [zip_file]
                            )
                        if ADMIN_EMAILS:
                            send_email(
                                "New KZN Hazard Survey Submission",
                                "A new survey has been submitted. See attached ZIP file.",
                                ADMIN_EMAILS,
                                [zip_file]
                            )

    if "files_saved" in st.session_state:
        csv_file, doc_file, pdf_file, zip_file = st.session_state["files_saved"]
        st.divider()
        st.caption("Downloads")
        if csv_file and Path(csv_file).exists():
            with open(csv_file, "rb") as f:
                st.download_button("Download CSV", f, file_name=os.path.basename(csv_file), mime="text/csv")
        if doc_file and (doc_file is not None) and Path(doc_file).exists():
            with open(doc_file, "rb") as f:
                st.download_button(
                    "Download DOCX", f, file_name=os.path.basename(doc_file),
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
        if pdf_file and (pdf_file is not None) and Path(pdf_file).exists():
            with open(pdf_file, "rb") as f:
                st.download_button("Download PDF", f, file_name=os.path.basename(pdf_file), mime="application/pdf")
        if zip_file and Path(zip_file).exists():
            with open(zip_file, "rb") as zf:
                st.download_button("Download All (ZIP)", zf, file_name=os.path.basename(zip_file), mime="application/zip")

# =========================
# SIDEBAR & ROUTING
# =========================
menu = st.sidebar.radio("Navigation", ["Survey", "Admin Dashboard"])

# Logos
if os.path.exists(LOGO_PATH):
    st.sidebar.image(LOGO_PATH, width=180)
if os.path.exists(SRK_LOGO_PATH):
    st.sidebar.image(SRK_LOGO_PATH, width=160)

# Storage controls (NO globals involved)
with st.sidebar.expander("Storage", expanded=True):
    st.caption("Where files are saved")

    st.write("Base directory in use:")
    st.code(str(st.session_state["BASE_DIR"]))
    if st.session_state["WRITE_OK"]:
        st.success("Write check: OK")
    else:
        st.error(f"Write check failed: {st.session_state['WRITE_ERR']}")

    st.session_state["base_dir_override"] = st.text_input(
        "Override base directory",
        value=st.session_state.get("base_dir_override", str(st.session_state["BASE_DIR"]))
    )
    if st.button("Apply storage override"):
        set_storage(resolve_base_dir())
        st.success(f"Applied storage: {st.session_state['BASE_DIR']}")
        st.rerun()

# Performance panel
with st.sidebar.expander("Performance", expanded=False):
    st.caption("Tune map speed & UI payload")
    tol = st.slider(
        "Boundary simplification (degrees)",
        min_value=0.0003, max_value=0.0050,
        value=float(st.session_state.get("simplify_tol", 0.0015)),
        step=0.0001, format="%.4f",
        help="Higher = faster map (less boundary detail)"
    )
    compact = st.checkbox(
        "Compact tooltip (UID + Ward only)",
        value=bool(st.session_state.get("tooltip_compact", False))
    )
    if st.button("Apply performance settings"):
        st.session_state["simplify_tol"] = float(tol)
        st.session_state["tooltip_compact"] = bool(compact)
        st.success(f"Applied: tol {tol:.4f}, compact tooltip {compact}")
        st.rerun()

# Environment / versions
with st.sidebar.expander("Environment", expanded=False):
    st.caption("Runtime versions")
    try:
        import importlib.metadata as m
    except Exception:
        import importlib_metadata as m  # type: ignore
    def ver(pkg):
        try:
            return m.version(pkg)
        except Exception:
            return "not installed"
    st.write("Python", sys.version.split()[0])
    st.write("streamlit", ver("streamlit"))
    st.write("geopandas", ver("geopandas"))
    st.write("folium", ver("folium"))
    st.write("streamlit-folium", ver("streamlit-folium"))
    st.write("shapely", ver("shapely"))
    st.write("pyproj", ver("pyproj"))
    st.write("fiona", ver("fiona"))
    st.write("rtree", ver("rtree"))
    st.write("pandas", ver("pandas"))
    st.write("python-docx", ver("python-docx"))
    st.write("fpdf2", ver("fpdf2"))
    st.write("fpdf", ver("fpdf"))

# Email diagnostics (optional helper)
with st.sidebar.expander("Email diagnostics", expanded=False):
    if st.button("Test email settings"):
        addr = EMAIL_ADDRESS or "(empty)"
        pw_ok = bool(EMAIL_PASSWORD and len(EMAIL_PASSWORD) >= 16)
        st.write(f"Loaded EMAIL_ADDRESS: {addr}")
        st.write(f"EMAIL_PASSWORD present: {'yes' if pw_ok else 'no/short'}")

        try:
            with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as s:
                s.login(EMAIL_ADDRESS, EMAIL_PASSWORD)
            st.success("SMTP SSL login OK (465).")
        except smtplib.SMTPAuthenticationError as e:
            st.error(f"SMTP SSL auth failed: {e}")
        except Exception as e:
            st.error(f"SMTP SSL connect failed: {e}")

        try:
            with smtplib.SMTP("smtp.gmail.com", 587, timeout=30) as s:
                s.ehlo(); s.starttls(); s.login(EMAIL_ADDRESS, EMAIL_PASSWORD)
            st.success("SMTP STARTTLS login OK (587).")
        except smtplib.SMTPAuthenticationError as e:
            st.error(f"SMTP STARTTLS auth failed: {e}")
        except Exception as e:
            st.error(f"SMTP STARTTLS connect failed: {e}")

# Session / reset controls
with st.sidebar.expander("Session", expanded=False):
    st.caption("Reset form or clear app state")
    c1, c2 = st.columns(2)
    if c1.button("New respondent", key="btn_reset_form"):
        # only clear respondent-specific keys
        for k in [
            "name","district_municipality","local_municipality","final_ward","ward_name","today",
            "user_email","extra_info","hazards_selected","custom_hazard","selected_ward","files_saved","active_tab"
        ]:
            st.session_state.pop(k, None)
        st.toast("Form cleared")
        st.rerun()
    if c2.button("Clear ALL state", key="btn_clear_all"):
        st.session_state.clear()
        try:
            st.cache_data.clear()
        except Exception:
            pass
        st.rerun()

st.sidebar.markdown(
    "<small><i>Disclaimer: The software is developed by Dingaan Mahlangu and should not be used without prior permission.</i></small>",
    unsafe_allow_html=True
)

# ROUTING
if menu == "Survey":
    if not st.session_state.get("authenticated", False):
        st.title("KZN Hazard Risk Assessment Survey - Login")
        password_protection()
        st.stop()
    run_survey()

elif menu == "Admin Dashboard":
    st.title("Admin Dashboard - KZN Hazard Survey")
    if "admin_authenticated" not in st.session_state:
        st.session_state["admin_authenticated"] = False
    if not st.session_state["admin_authenticated"]:
        admin_password = st.text_input("Enter Admin Password:", type="password")
        if st.button("Login as Admin"):
            if admin_password == ADMIN_PASSWORD:
                st.session_state["admin_authenticated"] = True
                st.success("Admin Access Granted.")
                st.rerun()
            else:
                st.error("Incorrect Admin Password.")
        st.stop()
    if st.session_state["MASTER_CSV"].exists():
        try:
            df = pd.read_csv(st.session_state["MASTER_CSV"])
        except Exception:
            df = pd.read_csv(st.session_state["MASTER_CSV"], encoding="utf-8", engine="python")
        st.dataframe(df, use_container_width=True)
        st.download_button(
            "Download CSV",
            df.to_csv(index=False).encode("utf-8"),
            file_name="all_submissions.csv",
            mime="text/csv"
        )
    else:
        st.warning("No submissions found.")
