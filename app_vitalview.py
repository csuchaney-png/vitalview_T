# app_vitalview.py — VitalView (Login + Plans + Forgot Password + Stripe-ready)
# Run: pip install streamlit pandas numpy altair bcrypt
# Optional: pip install stripe reportlab
try:
    import pydeck as pdk
except:
    pdk = None

import os, time, secrets, sqlite3
from urllib.parse import quote_plus
import streamlit as st
import pandas as pd
import numpy as np
import altair as alt
import json
import plotly.express as px
# ============================
# USER AUTH HELPERS (inline)
# ============================

DB_PATH = "vitalview_users.db"

def init_db():
    """Create the users table if it doesn't exist."""
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS users(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            email TEXT NOT NULL UNIQUE,
            password TEXT NOT NULL,
            plan TEXT NOT NULL DEFAULT 'free',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    conn.commit()
    conn.close()

import hashlib

def hash_password(password: str) -> str:
    """Turn the plain password into a scrambled version."""
    return hashlib.sha256(password.encode("utf-8")).hexdigest()

def add_user(name: str, email: str, password: str, plan: str = "free"):
    """
    Add a new user to the database.
    Returns (ok: bool, message: str).
    """
    if not (name and email and password):
        return False, "Please fill in all fields."

    conn = sqlite3.connect(DB_PATH)
    try:
        with conn:
            conn.execute(
                "INSERT INTO users(name, email, password, plan) VALUES (?, ?, ?, ?)",
                (name.strip(), email.strip().lower(), hash_password(password), plan),
            )
        return True, "✅ Account created."
    except sqlite3.IntegrityError:
        # This happens if the email is already used
        return False, "That email is already registered."
    except Exception as e:
        return False, f"Error creating account: {e}"
    finally:
        conn.close()

def get_user_by_email(email: str):
    """Get one user row by email, or None if not found."""
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM users WHERE email = ?", (email.strip().lower(),))
    row = cursor.fetchone()
    conn.close()
    return row

def verify_user(email: str, password: str):
    """
    Check if email + password match a user.
    If correct, returns the user row.
    If wrong, returns None.
    """
    user = get_user_by_email(email)
    if user is None:
        return None

    if hash_password(password) == user["password"]:
        return user

    return None

def update_plan(email: str, new_plan: str):
    """Change a user's plan."""
    conn = sqlite3.connect(DB_PATH)
    try:
        with conn:
            conn.execute(
                "UPDATE users SET plan = ? WHERE email = ?",
                (new_plan, email.strip().lower()),
            )
        return True, "Plan updated."
    except Exception as e:
        return False, f"Error updating plan: {e}"
    finally:
        conn.close()

def load_any_file(file):
    """Load CSV or Excel intelligently."""
    name = file.name.lower()

    if name.endswith(".csv"):
        return pd.read_csv(file)

    # Excel files
    if name.endswith(".xlsx") or name.endswith(".xls"):
        return pd.read_excel(file)

    # Anything else: reject
    st.error("Unsupported file type. Please upload a CSV or Excel file.")
    return None

# ===============================
# County Mapping Dependencies
# ===============================
COUNTY_GEOJSON_PATH = "data/us_counties.geojson"

@st.cache_data
def load_county_geojson():
    """Load US counties GeoJSON (must include a 'GEOID' property)."""
    with open(COUNTY_GEOJSON_PATH, "r") as f:
        return json.load(f)
def apply_mobile_friendly_css():
    st.markdown(
        """
        <style>
        /* Tighten things up a bit for smaller viewports */
        @media (max-width: 768px) {
          .block-container {
            padding-top: 0.5rem !important;
            padding-bottom: 2rem !important;
            padding-left: 0.5rem !important;
            padding-right: 0.5rem !important;
          }
          h1, h2 {
            font-size: 1.3rem !important;
          }
          h3, h4 {
            font-size: 1.1rem !important;
          }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

# ===============================
# (your existing functions / tabs start below this)
# ===============================



# --- SAFE XLSX EXPORT FALLBACK --

try:
    import xlsxwriter  # used implicitly by pandas
    HAS_XLSX = True
except ImportError:
    HAS_XLSX = False

# ---- Optional Stripe (safe if not installed) ----
try:
    import stripe
    stripe.api_key = os.getenv("STRIPE_TEST_KEY", "")
except Exception:
    stripe = None

STRIPE_PRICE_PRO = os.getenv("STRIPE_PRICE_PRO", "")
STRIPE_PRICE_ENT = os.getenv("STRIPE_PRICE_ENT", "")

# ---- Optional PDF export (safe if not installed) ----
try:
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.units import inch
    from reportlab.lib.utils import simpleSplit
except Exception:
    canvas = None
# ---- Altair theme (optional) ----
import altair as alt

def vitalview_altair_theme():
    return {
        "config": {
            "view": {"stroke": "transparent"},
            "background": THEME["bg"],
            "axis": {
                "labelColor": THEME["text"],
                "titleColor": THEME["text"],
                "gridColor": THEME["muted"]
            },
            "legend": {
                "labelColor": THEME["text"],
                "titleColor": THEME["text"]
            },
            "title": {"color": THEME["text"]},
            "range": {
                "category": [THEME["primary"], THEME["accent"], THEME["good"], THEME["warn"], THEME["danger"]],
            }
        }
    }

# Register/enable each run (safe to call multiple times)
alt.themes.register('vitalview', vitalview_altair_theme)
alt.themes.enable('vitalview')

# ----------------------------
# Page + basic style
# ----------------------------

st.set_page_config(page_title="VitalView", layout="wide")
# ===== VitalView theme polish (bright SaaS look) =====
st.markdown(
    """
    <style>
      /* Vibrant VitalView background */
      .stApp {
        background:
          radial-gradient(circle at top left, #0A74DA22, transparent 55%),
          radial-gradient(circle at bottom right, #00E3A822, transparent 55%),
          #ffffff;
      }

      /* Tabs – brighter & pill-shaped */
      .stTabs [data-baseweb="tab"] {
        font-weight: 600;
        color: #0A74DA;
      }
      .stTabs [data-baseweb="tab"][aria-selected="true"] {
        background-color: #0A74DA;
        color: #ffffff;
        border-radius: 999px;
      }

      /* Metrics – glassy cards */
      .stMetric {
        background: linear-gradient(135deg, #E6F2FF, #F5FFFA);
        border-radius: 12px;
        padding: 8px 12px;
        box-shadow: 0 0 0 1px #E0ECFF;
      }
    </style>
    """,
    unsafe_allow_html=True
)

# ===== VitalView animated hero =====
hero = """
<div style="padding:16px 12px 8px 12px;">
  <div style="font-size:2.3rem;font-weight:800;color:#0A74DA;text-align:center;">
    <span>Vital</span><span style="color:#00A77B;">View</span>
  </div>
  <p style="text-align:center;color:#444;margin-top:4px;font-size:0.98rem;">
    <b>Vital</b> = what truly matters for community health.<br>
    <b>View</b> = a clear picture of where to act first.
  </p>
  <div style="text-align:center;margin-top:4px;">
    <span class="vital-pill">Data → Story</span>
    <span class="vital-pill">Equity → Action</span>
    <span class="vital-pill">Local → Global</span>
  </div>
</div>
"""
st.markdown(hero, unsafe_allow_html=True)
st.caption("Built by Christopher Chaney • Community health insights, translated into action.")


# ===== VitalView polished theme (colors + tab highlight) =====
PRIMARY = "#0A74DA"      # Vital blue
ACCENT  = "#00E3A8"      # Aqua
INK     = "#0F172A"      # Slate-900
PAPER   = "#FFFFFF"      # White
MUTED   = "#64748B"      # Slate-500
# ===== THEME PRESETS =====
THEMES = {
    "Vital (Bright)": {
        "bg": "#ffffff",
        "panel": "#F6FAFF",
        "text": "#0A1B2E",
        "muted": "#6A7A8C",
        "primary": "#0A74DA",
        "primaryGradLeft": "#0A74DA",
        "primaryGradRight": "#00E3A8",
        "accent": "#00C2FF",
        "good": "#18A957",
        "warn": "#F6A800",
        "danger": "#E84D4D",
        "tabSelected": "#0A74DA",
        "tabHover": "#E9F4FF",
        "chip": "#EAF6FF",
    },
    "Midnight (Dark)": {
        "bg": "#0E1117",
        "panel": "#111827",
        "text": "#E5E7EB",
        "muted": "#9CA3AF",
        "primary": "#22D3EE",
        "primaryGradLeft": "#22D3EE",
        "primaryGradRight": "#34D399",
        "accent": "#60A5FA",
        "good": "#34D399",
        "warn": "#FBBF24",
        "danger": "#F87171",
        "tabSelected": "#111827",
        "tabHover": "#1F2937",
        "chip": "#0B1220",
    },
    "High Contrast": {
        "bg": "#ffffff",
        "panel": "#ffffff",
        "text": "#000000",
        "muted": "#222222",
        "primary": "#000000",
        "primaryGradLeft": "#000000",
        "primaryGradRight": "#FFB703",
        "accent": "#FB8500",
        "good": "#007200",
        "warn": "#C98400",
        "danger": "#B00020",
        "tabSelected": "#000000",
        "tabHover": "#F2F2F2",
        "chip": "#F5F5F5",
    },
}

if "theme_name" not in st.session_state:
    st.session_state.theme_name = "Vital (Bright)"
THEME = THEMES[st.session_state.theme_name]
# --- Subtle "Why VitalView?" hint card ---

st.markdown(
    """
<div style='
    margin-top: 0.5rem;
    margin-bottom: 1rem;
    padding: 0.65rem 1rem;
    border-radius: 10px;
    background-color: #F6FAFF;
    border: 1px solid rgba(0,0,0,0.04);
    box-shadow: 0 1px 4px rgba(0,0,0,0.04);
    max-width: 700px;
'>
  <div style='
      font-size: 0.95rem;
      font-weight: 600;
      color: #0A1B2E;
      margin-bottom: 0.25rem;
  '>
      🔍 Why VitalView?
  </div>

  <div style='
      font-size: 0.85rem;
      line-height: 1.45;
      color: #6A7A8C;
  '>
VitalView gives you one clean place to understand community health,
find trusted resources, and turn complex data into simple, useful insights,
so you can move from <b>data → story → action</b> without feeling overwhelmed.

  </div>
</div>
    """,
    unsafe_allow_html=True,
)


# ---------- USER ACCOUNTS (NEW) ----------

# 1. Make sure the user database / table exists
init_db()

# 2. Remember who is logged in (or not)
if "user" not in st.session_state:
    st.session_state["user"] = None

def require_login():
    """
    Make sure someone is logged in.
    If not, show a message and stop the page.
    """
    user = st.session_state.get("user")

    if user is None:
        st.warning("Please log in or sign up in the sidebar to use VitalView.")
        st.stop()  # hard stop – nothing below this runs

    return user

def require_plan(required_plans):
    """
    Make sure the logged-in user has one of the required plans.
    Example: require_plan(['pro']) or require_plan(['educator', 'pro'])
    """
    user = require_login()  # this already checks login

    if user["plan"] not in required_plans:
        st.error(f"This feature is only for: {', '.join(required_plans)} plans.")
        st.stop()

    return user

# Sidebar login / signup UI
with st.sidebar:
    st.header("🔐 Account")

    # Nobody logged in yet
    if st.session_state["user"] is None:
        mode = st.radio("Choose an option:", ["Login", "Sign up"], key="auth_mode")

        # --- SIGN UP ---
        if mode == "Sign up":
            st.subheader("Create a new account")

            name = st.text_input("Name", key="signup_name")
            email = st.text_input("Email", key="signup_email")
            password = st.text_input("Password", type="password", key="signup_password")

            plan = st.selectbox(
                "Choose a plan",
                ["free", "educator", "pro"],
                index=0,
                key="signup_plan"
            )

            if st.button("Create account", key="signup_button"):
                ok, msg = add_user(name, email, password, plan)
                if ok:
                    st.success(msg)
                    user = verify_user(email, password)
                    st.session_state["user"] = dict(user) if user else None
                    st.rerun()
                else:
                    st.error(msg)

        # --- LOGIN ---
        else:
            st.subheader("Log in")

            email = st.text_input("Email", key="login_email")
            password = st.text_input("Password", type="password", key="login_password")

            if st.button("Log in", key="login_button"):
                user = verify_user(email, password)
                if user is None:
                    st.error("Wrong email or password.")
                else:
                    st.session_state["user"] = dict(user)
                    st.success("You are now logged in ✅")
                    st.rerun()

    # Someone IS logged in
    else:
        user = st.session_state["user"]
        st.write(f"👋 Logged in as **{user['name']}**")
        st.write(f"Plan: **{user['plan']}**")
        st.caption(user["email"])

        if st.button("Log out", key="logout_button"):
            st.session_state["user"] = None
            st.rerun()
    # ----------------------
    # Help / Tutorial section
    # ----------------------
    st.markdown("---")
    st.subheader("❓ Help")

    if st.button("Restart tutorial from beginning"):
        st.session_state["tutorial_step"] = 1
        st.rerun()
def show_dashboard_section(tutorial=False):
    """
    Draw the main dashboard / overview area.
    If tutorial=True, add a highlight box and guidance text.
    """

    if tutorial:
        st.markdown("### 📊 Dashboard / Overview")
        st.markdown("⬇️ **Look here — this is your main dashboard area.**")

        # Start a highlighted container
        st.markdown(
            f"""
            <div style="
                margin-top:0.5rem;
                padding:1rem;
                border-radius:12px;
                border:3px solid {THEME['primary']};
                box-shadow:0 0 12px rgba(0,0,0,0.12);
                background-color:{THEME['panel']};
            ">
            """,
            unsafe_allow_html=True,
        )
    else:
        st.markdown("### 📊 Dashboard / Overview")

    # 👉 This is a simple placeholder layout.
    # Later, you can replace these with your REAL charts/maps/metrics.
    col1, col2, col3 = st.columns(3)

    with col1:
        st.metric("Example: High-Need Counties", "12")
    with col2:
        st.metric("Example: Avg. Food Insecurity", "18.2%")
    with col3:
        st.metric("Example: Survey Responses", "326")

    st.write(
        "This area is your **main snapshot** of community health. "
        "You can place charts, maps, and key indicators here."
    )

    # If you have a real chart, you can add it here later, for example:
    # st.altair_chart(your_chart_object, use_container_width=True)

    if tutorial:
        st.caption("During the tutorial, you don't have to interact with anything here — just see where your overview lives.")
        # Close the highlight div
        st.markdown("</div>", unsafe_allow_html=True)

# ==========================
# REAL APP SECTIONS
# ==========================

def show_scanner_section(tutorial=False):
    """
    Draw the real scanner/upload area.
    If tutorial=True, add arrows + a bold highlight box.
    """

    if tutorial:
        st.markdown("### 🧪 File Scanner")
        st.markdown("⬇️ **Look right here — this is where you upload your file.**")

        # Start a highlighted container
        st.markdown(
            f"""
            <div style="
                margin-top:0.5rem;
                padding:1rem;
                border-radius:12px;
                border:3px solid {THEME['primary']};
                box-shadow:0 0 12px rgba(0,0,0,0.12);
                background-color:{THEME['panel']};
            ">
            """,
            unsafe_allow_html=True,
        )

    else:
        st.markdown("### 🧪 File Scanner")

    # 👉 This is your REAL uploader – adjust to match your actual code
    uploaded = st.file_uploader(
        "Upload a CSV or Excel file",
        type=["csv", "xlsx", "xls"],
        key="scanner_file",
        help="Drop your dataset here to scan it."
    )

    if tutorial:
        st.caption("For this tutorial step, you don’t need to upload anything yet — just see where it lives.")
        # Close the highlight div
        st.markdown("</div>", unsafe_allow_html=True)

    return uploaded
def show_resources_section(tutorial=False):
    """
    Draw the Resources / Program directory area.
    If tutorial=True, add a highlight box and guidance text.
    """

    if tutorial:
        st.markdown("### 🗂️ Resource Library")
        st.markdown("⬇️ **Look right here — this is where you search for real programs and services.**")

        # Start a highlighted container
        st.markdown(
            f"""
            <div style="
                margin-top:0.5rem;
                padding:1rem;
                border-radius:12px;
                border:3px solid {THEME['primary']};
                box-shadow:0 0 12px rgba(0,0,0,0.12);
                background-color:{THEME['panel']};
            ">
            """,
            unsafe_allow_html=True,
        )
    else:
        st.markdown("### 🗂️ Resource Library")

    # --- Try to use a global ILLINOIS_RESOURCES dict if you already built one ---
    # If it doesn't exist yet, fall back to a small built-in list.
    try:
        resources_data = ILLINOIS_RESOURCES  # type: ignore  # your own structure
        # If you’re using a custom dict, you can adapt this block later.
        # For now, we’ll still define an example list so the UI doesn’t break.
        raise NameError  # remove this line once you wire your real structure
    except NameError:
        # Example Illinois / Chicago resources – you can expand or swap these later.
        resources_data = [
            {
                "name": "Greater Chicago Food Depository",
                "city": "Chicago",
                "county": "Cook",
                "category": "Food assistance",
                "audience": "General community",
                "blurb": "Food pantries, prepared meals, and SNAP outreach across Cook County.",
                "link": "https://www.chicagosfoodbank.org",
            },
            {
                "name": "NAMI Chicago Helpline",
                "city": "Chicago",
                "county": "Cook",
                "category": "Mental health",
                "audience": "Youth & adults",
                "blurb": "Free mental health helpline connecting residents to counseling, crisis support, and peer groups.",
                "link": "https://www.namichicago.org",
            },
            {
                "name": "Illinois Warm Line",
                "city": "Statewide",
                "county": "Statewide",
                "category": "Mental health",
                "audience": "Adults & families",
                "blurb": "Non-emergency emotional support line for anyone in Illinois living with mental health or substance use challenges.",
                "link": "https://www.illinoismentalhealthcollaborative.com",
            },
            {
                "name": "Chicago Low-Income Housing Trust Fund",
                "city": "Chicago",
                "county": "Cook",
                "category": "Housing & shelter",
                "audience": "Adults & families",
                "blurb": "Rental assistance for extremely low-income renters in Chicago.",
                "link": "https://www.clhtf.org",
            },
            {
                "name": "PACE Suburban Bus – Reduced Fare",
                "city": "Suburban Chicago",
                "county": "Cook / Collar counties",
                "category": "Transportation",
                "audience": "Older adults",
                "blurb": "Reduced transit fares and accessible routes for older adults and riders with disabilities in the Chicago suburbs.",
                "link": "https://www.pacebus.com",
            },
        ]

    # --- Build category / audience options from the data ---
    categories = sorted({item["category"] for item in resources_data})
    audiences = sorted({item["audience"] for item in resources_data})

    col1, col2 = st.columns([2, 1])

    with col1:
        category = st.selectbox(
            "Filter by category",
            ["All categories"] + categories,
            index=0,
            key="resources_category",
        )

    with col2:
        audience = st.selectbox(
            "Filter by audience",
            ["All audiences"] + audiences,
            index=0,
            key="resources_audience",
        )

    st.caption(
        "Use these filters like a quick matchmaking tool — narrow things down so you can point people "
        "to the most relevant program instead of handing them a random list."
    )

    # --- Filter data based on choices ---
    filtered = []
    for item in resources_data:
        if category != "All categories" and item["category"] != category:
            continue
        if audience != "All audiences" and item["audience"] != audience:
            continue
        filtered.append(item)

    if not filtered:
        st.warning("No resources match those filters yet. Try widening your search.")
    else:
        st.markdown("#### Programs that match your filters")
        for item in filtered:
            st.markdown(
                f"""
                **{item['name']}**  \n
                _{item['city']}, {item['county']} County_  \n
                {item['blurb']}  

                _Category: {item['category']} • Audience: {item['audience']}_  \n
                👉 [Open website]({item['link']})
                """
            )
            st.markdown("---")

    if tutorial:
        st.caption(
            "In real life, you’ll use this like a little Illinois cheat-sheet — pick a category, pick an "
            "audience, and then scroll the list to see who you can plug people into."
        )
        # Close the highlight div
        st.markdown("</div>", unsafe_allow_html=True)

# ---------------------------------------
# MAIN APP LOGIN PROTECTION (this MUST be OUTSIDE sidebar)
# ---------------------------------------
user = require_login()
st.write(f"👋 Welcome back, **{user['name']}**")
st.caption(f"Plan: {user['plan']}")
# --------------------------
# ONBOARDING TUTORIAL SETUP
# --------------------------
# Make sure this stays somewhere above the tutorial flow
if "tutorial_step" not in st.session_state:
    st.session_state.tutorial_step = 1


def tutorial_box(title, text, next_step=None, prev_step=None, allow_skip=True):
    """
    Simple styled tutorial card.
    Title + body + Back/Next/Skip buttons.
    """

    # Card container with light styling
    st.markdown(
        f"""
        <div style="
            margin: 1rem 0;
            max-width: 760px;
            padding: 1rem 1.25rem;
            border-radius: 12px;
            background-color: {THEME['panel']};
            border: 1px solid {THEME['primary']}33;
            box-shadow: 0 4px 14px rgba(15,23,42,0.16);
        ">
          <div style="
              font-size: 1.1rem;
              font-weight: 700;
              color: {THEME['text']};
              margin-bottom: 0.35rem;
          ">
            📘 {title}
          </div>
          <div style="
              font-size: 0.95rem;
              color: {THEME['text']};
              line-height: 1.5;
          ">
        """,
        unsafe_allow_html=True,
    )

    # Let Streamlit render the markdown body (bullets, bold, etc.)
    st.markdown(text)

    # Close inner div + card div
    st.markdown("</div></div>", unsafe_allow_html=True)

    # ----- Buttons row -----
    cols = st.columns(3 if allow_skip else 2)

    # Back button (left)
    if prev_step is not None:
        if cols[0].button("⬅️ Back"):
            st.session_state.tutorial_step = prev_step
            st.rerun()

    # Next button (middle or left if no Back)
    if next_step is not None:
        idx = 1 if prev_step is not None else 0
        if cols[idx].button("Next ➡️"):
            st.session_state.tutorial_step = next_step
            st.rerun()

    # Skip button (right)
    if allow_skip:
        skip_idx = 2 if prev_step is not None and next_step is not None else 1
        if cols[skip_idx].button("❌ Skip tutorial"):
            st.session_state.tutorial_step = 0  # turn tutorial OFF
            st.rerun()

def highlight_area(label, description):
    """Visually highlight a 'fake' area of the app for the tutorial."""
    st.markdown(
        f"""
        <div style="
            margin-top: 0.75rem;
            padding: 0.9rem 1rem;
            border-radius: 12px;
            border: 2px dashed {THEME['primary']};
            background-color: {THEME['panel']};
        ">
          <strong>{label}</strong><br>
          <span style="font-size:0.9rem;">{description}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )
    # Card container
    st.markdown('<div class="vv-card">', unsafe_allow_html=True)

    st.markdown(f'<div class="vv-card-title">{title}</div>', unsafe_allow_html=True)
    # Let markdown handle bullets / bold
    st.markdown(f'<div class="vv-card-body">', unsafe_allow_html=True)
    st.markdown(text)
    st.markdown('</div>', unsafe_allow_html=True)

    # Buttons
    if allow_skip:
        cols = st.columns([1, 1, 1])
    else:
        cols = st.columns([1, 1])

    # Back button
    if prev_step:
        if cols[0].button("⬅️ Back"):
            st.session_state.tutorial_step = prev_step
            st.rerun()

    # Next button
    if next_step:
        idx = 1 if prev_step else 0
        if cols[idx].button("Next ➡️"):
            st.session_state.tutorial_step = next_step
            st.rerun()

    # Skip button
    if allow_skip:
        if cols[-1].button("❌ Skip tutorial"):
            st.session_state.tutorial_step = 0
            st.rerun()

    st.markdown("</div>", unsafe_allow_html=True)
# --------------------------
# TUTORIAL HELPERS
# --------------------------

# Make sure tutorial_step exists
if "tutorial_step" not in st.session_state:
    st.session_state.tutorial_step = 1

def tutorial_box(title, text, next_step=None, prev_step=None, allow_skip=True):
    """
    Very simple, safe tutorial card.
    No fancy CSS. Just a title, text, and buttons.
    """
    st.markdown(f"### 📘 {title}")
    st.write(text)

    # Decide how many columns to use for buttons
    cols = st.columns(3 if allow_skip else 2)

    # Back button (left)
    if prev_step is not None:
        if cols[0].button("⬅️ Back"):
            st.session_state.tutorial_step = prev_step
            st.rerun()

    # Next button (middle or left if no Back)
    if next_step is not None:
        idx = 1 if prev_step is not None else 0
        if cols[idx].button("Next ➡️"):
            st.session_state.tutorial_step = next_step
            st.rerun()

    # Skip button (right)
    if allow_skip:
        skip_idx = 2 if prev_step is not None and next_step is not None else 1
        if cols[skip_idx].button("❌ Skip tutorial"):
            st.session_state.tutorial_step = 0  # turn tutorial OFF
            st.rerun()

def highlight_area(label, description):
    """Visually highlight a 'fake' area of the app for the tutorial."""
    st.markdown(
        f"""
        <div style="
            margin-top: 0.75rem;
            padding: 0.9rem 1rem;
            border-radius: 12px;
            border: 2px dashed {THEME['primary']};
            background-color: {THEME['panel']};
        ">
          <strong>{label}</strong><br>
          <span style="font-size:0.9rem;">{description}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

# --------------------------
# TUTORIAL FLOW (4 steps)
# --------------------------

step = st.session_state.tutorial_step


# If step is 0, tutorial is OFF – skip all tutorial logic
if step == 0:
    # do nothing here, just let the rest of the app render
    pass

# Step 1 – intro (everyone sees this)
elif step == 1:
    tutorial_box(
        title="Welcome to VitalView!",
        text=(
            "This short walkthrough will show you where everything lives:\n\n"
            "- The **top tabs** (Dashboard, Resources, Scanner)\n"
            "- Where to see **county health data**\n"
            "- Where to **upload files** and scan data\n\n"
            "Click **Next** to start the tour."
        ),
        next_step=2
    )
    st.stop()

# Step 2 – Dashboard / Overview (top tabs)
elif step == 2:
    tutorial_box(
        title="📊 Dashboard / Overview",
        text=(
            "Now you’re looking at your **real dashboard area**.\n\n"
            "- This is where you’ll see high-level charts and metrics\n"
            "- It’s your starting point for understanding what’s happening\n\n"
            "Follow the arrow and blue box below — that’s your actual overview section."
        ),
        next_step=3,
        prev_step=1
    )

    # 👇 Show the REAL dashboard area, in tutorial highlight mode
    show_dashboard_section(tutorial=True)
    st.stop()

# Step 3 – Resource Library (programs & services)
elif step == 3:
    tutorial_box(
        title="🗂️ Resource Library",
        text=(
            "This is the part of VitalView that feels like a **living directory for Illinois**.\n\n"
            "When someone says, “I need food,” “I need a therapist,” or “I’m about to lose housing,” "
            "this is where you come:\n"
            "- Filter by **category** (food, mental health, housing, transportation, etc.)\n"
            "- Filter by **audience** (youth, older adults, families, general community)\n\n"
            "Think of this as your **cheat-sheet for Chicago and Illinois** — so you’re not Googling "
            "from scratch every single time."
        ),
        next_step=4,
        prev_step=2
    )

    # 👇 Show the REAL resources area, in tutorial highlight mode
    show_resources_section(tutorial=True)
    st.stop()

# Step 4 – File Scanner (basic explanation)
elif step == 4:
    tutorial_box(
        title="🧪 File Scanner (Upload & Scan)",
        text=(
            "Now you are looking at the **real scanner** section.\n\n"
            "- This is where you will upload CSV or Excel files\n"
            "- VitalView will use these to create summaries and insights\n\n"
            "Follow the arrow and blue box below — that’s the actual upload area."
        ),
        next_step=5,
        prev_step=3
    )

    # Show the real scanner UI with highlight
    show_scanner_section(tutorial=True)
    st.stop()

# Step 5 – Basic tutorial complete
elif step == 5:
    # If the user is Pro or Educator, we continue with advanced steps
    if user["plan"] in ("pro", "educator"):
        tutorial_box(
            title="🎉 Core tour complete!",
            text=(
                "You’ve seen the basics: navigation tabs, Resources, and the Scanner.\n\n"
                "Because you’re on an **Educator/Pro plan**, you also get access to advanced tools "
                "for deeper analysis and reporting.\n\n"
                "Click **Next** to see your Pro features."
            ),
            next_step=6,
            prev_step=4
        )
        st.stop()
    else:
        # Free/basic plan – end here and unlock the app
        tutorial_box(
            title="🎉 You’re all set!",
            text=(
                "The main tutorial is complete.\n\n"
                "- Use the **Dashboard** tab to watch overall trends\n"
                "- Use **Resources** to find community programs\n"
                "- Use **Scanner / Upload** to explore your data files\n\n"
                "You can restart this tutorial anytime from the sidebar."
            ),
            prev_step=4
        )
        # No st.stop() here – free users fall through to the main app

# Step 6 – Pro Feature: Deeper File Scanning
elif step == 6 and user["plan"] in ("pro", "educator"):
    tutorial_box(
        title="⭐ Pro Feature: Deeper File Scanning",
        text=(
            "As a Pro/Educator user, the **Scanner** is designed for more serious work:\n\n"
            "- Scan bigger data files\n"
            "- Quickly spot **outliers**, **gaps**, or **high-risk counties**\n"
            "- Turn raw spreadsheets into structured tables ready for reports\n\n"
            "This is perfect for grant writing, evaluations, or academic work."
        ),
        next_step=7,
        prev_step=5
    )

    highlight_area(
        "Advanced scanning workflow",
        "After uploading a file, look for options to change columns, filter rows, or summarize the data. "
        "These controls help you clean and explore your dataset before you export or report on it."
    )
    st.stop()

# Step 7 – Pro Feature: Reporting / Narratives
elif step == 7 and user["plan"] in ("pro", "educator"):
    tutorial_box(
        title="⭐ Pro Feature: Reporting & Narratives",
        text=(
            "Pro/Educator plans are built for people who need to **tell the story** of the data:\n\n"
            "- Use narrative/summary features to turn data into plain-language explanations\n"
            "- Draft pieces of **grant narratives**, **project summaries**, or **slide content**\n"
            "- Export data to CSV/Excel (and PDF if enabled) for sharing\n\n"
            "You now have the full power of VitalView to move from data → story → action."
        ),
        prev_step=6
    )

    highlight_area(
        "Reports & narratives area",
        "Look for sections or buttons labeled things like 'Generate narrative', 'Download', "
        "or 'Export'. These tools help you convert your analysis into something you can hand to a boss, "
        "funder, or partner."
    )
    # Final Pro step – do NOT st.stop() here so the main app loads

# Safety: if someone somehow lands past 7, just let the app run
else:
    pass

# ==========================
# MAIN VITALVIEW APP LAYOUT
# (only runs when tutorial_step == 0 or after final step)
# ==========================

tabs = st.tabs(["Dashboard", "Resources", "Scanner"])

with tabs[0]:
    show_dashboard_section()  # normal dashboard

with tabs[1]:
    show_resources_section()  # normal resources

with tabs[2]:
    show_scanner_section()    # normal scanner
    # you can add your real scanner logic here:
    # uploaded = show_scanner_section()
    # if uploaded:
    #     df = load_any_file(uploaded)
    #     ... do something with df ...


# ---------- END USER ACCOUNTS ----------

st.markdown(
    """
    <style>
      @keyframes vitalPulse {
        0%   { letter-spacing: 0.05em; opacity: 0.9; }
        50%  { letter-spacing: 0.15em; opacity: 1.0; }
        100% { letter-spacing: 0.05em; opacity: 0.9; }
      }
      @keyframes glowSweep {
        0%   { box-shadow: 0 0 0px #00E3A8; }
        50%  { box-shadow: 0 0 18px #00E3A8; }
        100% { box-shadow: 0 0 0px #00E3A8; }
      }
    </style>
    <div style="
        background: radial-gradient(circle at 0% 0%, #00E3A8 0%, #0A74DA 40%, #041B3A 100%);
        padding: 18px;
        border-radius: 14px;
        margin-bottom: 12px;
        animation: glowSweep 4s ease-in-out infinite;
    ">
        <h1 style="
            text-align:center;
            color:white;
            margin:0;
            font-size:2.1em;
            font-weight:800;
            letter-spacing:0.12em;
            text-transform:uppercase;
            animation: vitalPulse 5s ease-in-out infinite;
        ">
            <span style="opacity:0.92;">VITAL</span>
            <span style="opacity:1.0;">VIEW</span>
        </h1>
        <p style="text-align:center;color:#ECF7FF;margin:4px 0 0;font-size:0.95em;">
            by <b>Christopher Chaney</b> — Turning community data into action, grants, and accountability.
        </p>
    </div>
    """,
    unsafe_allow_html=True
)
# ===== GLOBAL CSS USING CURRENT THEME =====
st.markdown(
    f"""
    <style>
      :root {{
        --bg: {THEME['bg']};
        --panel: {THEME['panel']};
        --text: {THEME['text']};
        --muted: {THEME['muted']};
        --primary: {THEME['primary']};
        --gradL: {THEME['primaryGradLeft']};
        --gradR: {THEME['primaryGradRight']};
        --accent: {THEME['accent']};
        --good: {THEME['good']};
        --warn: {THEME['warn']};
        --danger: {THEME['danger']};
        --tabSelected: {THEME['tabSelected']};
        --tabHover: {THEME['tabHover']};
        --chip: {THEME['chip']};
      }}

      /* App background + text */
      .stApp {{
        background: var(--bg);
        color: var(--text);
      }}

      /* Top hero header (if you have a header div) */
      .vv-hero {{
        background: linear-gradient(90deg, var(--gradL), var(--gradR));
        border-radius: 14px;
        padding: 16px 18px;
        color: white;
        margin-bottom: 8px;
      }}

      /* Panels / containers */
      .stMarkdown, .stDataFrame, .stAlert, .stTabs, .stMetric {{
        color: var(--text);
      }}

      /* Buttons */
      .stButton>button, .stDownloadButton>button {{
        border-radius: 10px;
        font-weight: 600;
        border: none;
        background: linear-gradient(90deg, var(--gradL), var(--gradR));
        color: white;
      }}
      .stButton>button:hover, .stDownloadButton>button:hover {{
        filter: brightness(0.95);
        transform: translateY(-1px);
      }}

      /* Tabs: selected + hover styles */
      .stTabs [data-baseweb="tab-list"] button[aria-selected="true"] {{
        border-bottom: 3px solid var(--primary);
        color: var(--text) !important;
        font-weight: 700;
        background: var(--tabHover);
      }}
      .stTabs [data-baseweb="tab-list"] button:hover {{
        background: var(--tabHover);
      }}

      /* Chips / small badges */
      .vv-chip {{
        display: inline-block;
        background: var(--chip);
        color: var(--text);
        border-radius: 999px;
        padding: 2px 10px;
        font-size: 0.85rem;
        margin-right: 6px;
      }}

      /* Metrics card background hint */
      .stMetric {{
        background: var(--panel);
      }}

      /* Sidebar headings */
      section[data-testid="stSidebar"] .stMarkdown h3, 
      section[data-testid="stSidebar"] .stMarkdown h4 {{
        color: var(--text);
      }}
    </style>
    """,
    unsafe_allow_html=True
)



THEME = THEMES[st.session_state.theme_name]  # refresh after possible change

# ----------------------------
# Session defaults (MUST be early)
# ----------------------------
if "user" not in st.session_state:
    st.session_state.user = None      # dict: {name,email,plan}
if "plan" not in st.session_state:
    st.session_state.plan = "free"    # demo fallback when logged out

# ----------------------------
# Plans & features
# ----------------------------
PLAN_FEATURES = {
    "free":       {"exports": False},
    "pro":        {"exports": True},
    "enterprise": {"exports": True},
}


DB_PATH = "vitalview_users.db"

def init_db():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS users(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT,
            email TEXT UNIQUE,
            password TEXT,
            plan TEXT DEFAULT 'free'
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS password_resets(
            email TEXT,
            code TEXT,
            expires INTEGER
        )
    """)
    conn.commit()
    conn.close()


def add_user(name, email, password, plan="free"):
    if not (name and email and password):
        st.error("Enter name, email, and password.")
        return

    # Optional cleaning
    name = name.strip()
    email = email.strip()

    conn = None
    try:
        conn = sqlite3.connect(DB_PATH)
        with conn:
            conn.execute(
                "INSERT INTO users(name, email, password, plan) VALUES (?, ?, ?, ?)",
                (name, email, password, plan),
            )
        st.success("✅ Account created. Please log in.")
    except sqlite3.IntegrityError:
        st.error("An account with that email already exists.")
    except Exception as e:
        st.error(f"Error creating user: {e}")
    finally:
        if conn is not None:
            conn.close()



def login_user(email, password):
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("SELECT name,email,password,plan FROM users WHERE email=?", (email.strip(),))
    row = cur.fetchone()
    conn.close()


def logout_user():
    st.session_state.user = None
    st.success("Logged out.")
    st.experimental_rerun()

def update_plan(email, plan):
    conn = sqlite3.connect(DB_PATH)
    conn.execute("UPDATE users SET plan=? WHERE email=?", (plan, email))
    conn.commit(); conn.close()

def start_reset(email, ttl_minutes=15):
    email = (email or "").strip()
    if not email:
        return False, "Enter your account email."
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("SELECT email FROM users WHERE email=?", (email,))
    if not cur.fetchone():
        conn.close()
        return False, "No user with that email."
    code = secrets.token_hex(3).upper()      # e.g. A1B2C3
    exp = int(time.time()) + ttl_minutes*60
    conn.execute("DELETE FROM password_resets WHERE email=?", (email,))
    conn.execute("INSERT INTO password_resets(email,code,expires) VALUES(?,?,?)",
                 (email, code, exp))
    conn.commit(); conn.close()
    return True, code

def finish_reset(email, code, newpwd):
    email = (email or "").strip()
    code  = (code or "").strip().upper()
    if not (email and code and newpwd):
        return False, "Provide email, code, and new password."
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("SELECT code,expires FROM password_resets WHERE email=?", (email,))
    row = cur.fetchone()
    if not row:
        conn.close(); return False, "No reset request found."
    saved, exp = row
    if code != saved:
        conn.close(); return False, "Invalid code."
    if time.time() > int(exp):
        conn.close(); return False, "Code expired."

    
    conn.execute("UPDATE users SET password=? WHERE email=?", (hashed, email))
    conn.execute("DELETE FROM password_resets WHERE email=?", (email,))
    conn.commit(); conn.close()
    return True, "Password updated. Please log in."

init_db()

# ----------------------------
# Sidebar: Account
# ----------------------------
st.sidebar.header("🔑 Account")
if not st.session_state.user:
    auth_mode = st.sidebar.radio("Select option", ["Log In", "Sign Up"], horizontal=True, key="auth_mode")
    if auth_mode == "Log In":
        li_email = st.sidebar.text_input("Email")
        li_pwd   = st.sidebar.text_input("Password", type="password")
        if st.sidebar.button("Log In"):
            login_user(li_email, li_pwd)
    else:
        su_name  = st.sidebar.text_input("Full Name")
        su_email = st.sidebar.text_input("Email")
        su_pwd   = st.sidebar.text_input("Password", type="password")
        su_plan  = st.sidebar.selectbox("Choose Plan", ["free","pro","enterprise"])
        if st.sidebar.button("Create Account"):
            add_user(su_name, su_email, su_pwd, su_plan)
# ----------------------------
# Sample data helper (VitalView Demo Mode)
# ----------------------------
def _make_sample_simple():
    """Tiny built-in sample so VitalView always has data in Demo Mode."""
    return pd.DataFrame(
        [
            ["Illinois","Cook","17031",2020,"Obesity (%)",31.2,"percent"],
            ["Illinois","Cook","17031",2021,"Obesity (%)",31.7,"percent"],
            ["Illinois","Cook","17031",2022,"Obesity (%)",32.1,"percent"],

            ["Illinois","Cook","17031",2020,"PM2.5 (µg/m³)",9.8,"ugm3"],

            ["Illinois","Lake","17097",2020,"Food Desert (%)",10.2,"percent"],

            ["Illinois","Will","17197",2020,"No Car Households (%)",6.1,"percent"],
            ["Illinois","Will","17197",2021,"No Car Households (%)",6.0,"percent"]
        ],
        columns=["state","county","fips","year","indicator","value","unit"]
    )
# ---------- Risk scoring utilities ----------

RISK_LEVELS = [
    ("Low", "🟢 Low"),
    ("Moderate", "🟡 Moderate"),
    ("High", "🟠 High"),
    ("Critical", "🔴 Critical"),
]

def classify_risk_from_series(s):
    """
    Takes a numeric pandas Series, returns a DataFrame with:
    - original values
    - normalized 0–1 score
    - categorical risk level
    """
    import numpy as np
    s = s.astype(float)

    # Handle constant or all-NaN column safely
    if s.dropna().empty:
        return pd.DataFrame({
            "value": s,
            "score": np.nan,
            "risk_level": ["Unknown"] * len(s),
        })

    v_min = s.min()
    v_max = s.max()
    if v_max == v_min:
        # All values same → treat as mid risk
        return pd.DataFrame({
            "value": s,
            "score": 0.5,
            "risk_level": ["Moderate"] * len(s),
        })

    norm = (s - v_min) / (v_max - v_min)

    # Quantile-based thresholds for stability
    q1 = norm.quantile(0.25)
    q2 = norm.quantile(0.5)
    q3 = norm.quantile(0.75)

    def _bucket(x):
        if pd.isna(x):
            return "Unknown"
        if x <= q1:
            return "Low"
        elif x <= q2:
            return "Moderate"
        elif x <= q3:
            return "High"
        else:
            return "Critical"

    risk_levels = norm.apply(_bucket)

    return pd.DataFrame({
        "value": s,
        "score": norm,
        "risk_level": risk_levels,
    })
@st.cache_data
def load_county_geojson():
    with open(COUNTY_GEOJSON_PATH, "r") as f:
        return json.load(f)

def simple_trend_forecast(df, time_col, value_col):
    """
    Fit a simple linear trend: value ~ time.
    Returns (slope_per_period, last_value, forecast_next, classification).
    If it can't compute a trend, all four values are None.
    """
    if time_col not in df.columns or value_col not in df.columns:
        return None, None, None, None

    tmp = df[[time_col, value_col]].dropna().copy()
    if tmp.empty or tmp[time_col].nunique() < 2:
        return None, None, None, None

    x = tmp[time_col]

    # Try to coerce time to something numeric
    if not (np.issubdtype(x.dtype, np.number) or np.issubdtype(x.dtype, np.datetime64)):
        # Try datetime first
        try:
            x = pd.to_datetime(x)
        except Exception:
            # Fall back to float
            try:
                x = x.astype(float)
            except Exception:
                return None, None, None, None

    if np.issubdtype(x.dtype, np.datetime64):
        # convert to approximate years as float
        x_num = x.view("int64") / (1e9 * 60 * 60 * 24 * 365.25)
    else:
        x_num = x.astype(float)

    y = tmp[value_col].astype(float)

    # Still need at least 2 time points
    if len(np.unique(x_num)) < 2:
        return None, None, None, None

    # Linear fit: y = m*x + b
    m, b = np.polyfit(x_num, y, 1)

    last_t = x_num.max()
    last_idx = x_num.idxmax()
    last_value = y.loc[last_idx]

    next_t = last_t + 1  # "next period"
    forecast_next = m * next_t + b

    avg_level = y.mean()
    threshold = 0.01 * avg_level if avg_level != 0 else abs(m) * 0.1

    if m > threshold:
        classification = "📈 Increasing risk / burden"
    elif m < -threshold:
        classification = "📉 Decreasing risk / burden"
    else:
        classification = "➖ Relatively stable over time"

    return float(m), float(last_value), float(forecast_next), classification
def generate_dataset_narrative(df, location_col=None, metric_col=None, date_col=None):
    """
    Produce a plain-language summary of the uploaded dataset.
    Returns a single narrative paragraph.
    """
    parts = []

    # Basic size
    rows, cols = df.shape
    parts.append(f"This dataset contains **{rows:,} rows** across **{cols} columns**.")

    # Locations
    if location_col and location_col in df.columns:
        n_loc = df[location_col].nunique()
        parts.append(f"It includes **{n_loc:,} unique locations** based on the field '{location_col}'.")

    # Time range
    if date_col and date_col in df.columns:
        try:
            t = df[date_col].dropna()
            # Try to interpret as datetime
            if not np.issubdtype(t.dtype, np.datetime64):
                t = pd.to_datetime(t, errors="coerce").dropna()
            if not t.empty:
                t_min, t_max = t.min(), t.max()
                parts.append(f"The time span ranges from **{t_min.date()}** to **{t_max.date()}**.")
        except Exception:
            pass

    # Metric stats
    if metric_col and metric_col in df.columns:
        try:
            metric_vals = df[metric_col].dropna().astype(float)
            if not metric_vals.empty:
                parts.append(
                    f"The selected metric, **{metric_col}**, has an average value of **{metric_vals.mean():,.2f}**, "
                    f"ranging from **{metric_vals.min():,.2f}** to **{metric_vals.max():,.2f}**."
                )
        except Exception:
            pass

    # Risk insights
    if "risk_score" in df.columns and location_col in df.columns:
        try:
            grouped = df.groupby(location_col)["risk_score"].mean().sort_values()
            low_area = grouped.head(1).index[0]
            high_area = grouped.tail(1).index[0]
            parts.append(
                f"On average, **{high_area}** shows the highest risk score, while **{low_area}** shows the lowest."
            )
        except Exception:
            pass

    return " ".join(parts)
from io import BytesIO
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas


def generate_advanced_narrative(df, df_loc, location_col, metric_col, date_col=None):
    """
    More detailed narrative using:
    - overall dataset
    - aggregated risk per location (df_loc)
    """
    parts = []

    # Basic size
    rows, cols = df.shape
    parts.append(f"This dataset contains **{rows:,} rows** across **{cols} columns**.")

    # Location dimension
    if location_col in df.columns:
        n_loc = df[location_col].nunique()
        parts.append(f"It includes **{n_loc:,} unique locations** based on the field '{location_col}'.")

    # Time span if available
    if date_col and date_col in df.columns:
        try:
            t = df[date_col].dropna()
            if not np.issubdtype(t.dtype, np.datetime64):
                t = pd.to_datetime(t, errors="coerce").dropna()
            if not t.empty:
                t_min, t_max = t.min(), t.max()
                parts.append(
                    f"The time span in this dataset ranges from **{t_min.date()}** to **{t_max.date()}**, "
                    f"allowing trend analysis over multiple periods."
                )
        except Exception:
            pass

    # Metric stats
    if metric_col in df.columns:
        try:
            vals = df[metric_col].dropna().astype(float)
            if not vals.empty:
                parts.append(
                    f"The selected metric, **{metric_col}**, has an average value of **{vals.mean():,.2f}**, "
                    f"with a range from **{vals.min():,.2f}** to **{vals.max():,.2f}**."
                )
        except Exception:
            pass

    # Use df_loc (aggregated risk by location)
    if df_loc is not None and not df_loc.empty:
        # Top 5 highest-risk locations
        top5 = df_loc.sort_values("avg_risk_score", ascending=False).head(5)
        bottom5 = df_loc.sort_values("avg_risk_score", ascending=True).head(5)

        if len(top5) > 0:
            names = ", ".join(top5[location_col].astype(str).tolist())
            parts.append(
                f"The highest average risk scores are observed in **{names}**, "
                "indicating priority areas for intervention."
            )

        if len(bottom5) > 0:
            names_low = ", ".join(bottom5[location_col].astype(str).tolist())
            parts.append(
                f"In contrast, locations such as **{names_low}** show comparatively lower risk scores, "
                "which may reflect protective factors or better access to resources."
            )

        try:
            # Simple equity / disparity ratio: top decile vs bottom decile
            sorted_vals = df_loc["avg_risk_score"].dropna().sort_values()
            if len(sorted_vals) >= 10:
                k = max(1, len(sorted_vals) // 10)
                bottom_avg = sorted_vals.head(k).mean()
                top_avg = sorted_vals.tail(k).mean()
                if bottom_avg > 0:
                    ratio = top_avg / bottom_avg
                    parts.append(
                        f"On average, the highest-burden decile of locations faces risk scores "
                        f"about **{ratio:,.1f} times** higher than the lowest-burden decile, "
                        "highlighting meaningful inequities across the geography."
                    )
        except Exception:
            pass

    return " ".join(parts)


def create_report_pdf(text: str) -> bytes:
    """
    Create a simple PDF from a block of text.
    Requires reportlab to be installed: `pip install reportlab`.
    """
    buffer = BytesIO()
    c = canvas.Canvas(buffer, pagesize=letter)
    width, height = letter

    # Basic line wrapping: split on '\n' and advance line by line
    x_margin = 72
    y = height - 72
    max_width = width - 2 * x_margin

    for paragraph in text.split("\n"):
        # Wrap each paragraph into multiple lines if needed
        words = paragraph.split(" ")
        line = ""
        for w in words:
            test_line = (line + " " + w).strip()
            if c.stringWidth(test_line, "Helvetica", 11) <= max_width:
                line = test_line
            else:
                c.setFont("Helvetica", 11)
                c.drawString(x_margin, y, line)
                y -= 14
                line = w
                if y < 72:
                    c.showPage()
                    y = height - 72
        if line:
            c.setFont("Helvetica", 11)
            c.drawString(x_margin, y, line)
            y -= 14
            if y < 72:
                c.showPage()
                y = height - 72

        # blank line between paragraphs
        y -= 8
        if y < 72:
            c.showPage()
            y = height - 72

    c.save()
    buffer.seek(0)
    return buffer.getvalue()

# ===== Local Resources CSV (optional upload) =====
st.sidebar.markdown("### 📂 Local Resources (CSV)")
# ===== Local Resources CSV template helper =====
def resources_csv_template_bytes() -> bytes:
    import pandas as pd
    cols = ["state", "county", "section", "label", "url"]
    sample_rows = [
        ["Illinois", "Cook", "Health Access", "Cook County Health — Clinics", "https://cookcountyhealth.org/locations/"],
        ["Illinois", "Cook", "Food & Nutrition", "Greater Chicago Food Depository — Find Food", "https://www.chicagosfoodbank.org/find-food/"],
        ["Illinois", "Cook", "Behavioral Health", "NAMI Chicago Helpline", "https://www.namichicago.org/helpline"],
        ["Illinois", "Cook", "Housing", "Chicago 311 — Homeless Services", "https://www.chicago.gov/city/en/depts/fss/provdrs/emerg/svcs/emergency-shelter.html"],
        ["Illinois", "Cook", "Transportation", "CTA Reduced/Free Ride Programs", "https://www.transitchicago.com/reduced-fare/"],
    ]
    df = pd.DataFrame(sample_rows, columns=cols)
    return df.to_csv(index=False).encode("utf-8")
res_csv = st.sidebar.file_uploader(
    "Upload local resources CSV",
    type=["csv"],
    help="Columns required: state, county, section, label, url"
)# Quick template download (so folks get the right headers)
st.sidebar.download_button(
    "⬇️ Download Resources CSV Template",
    data=resources_csv_template_bytes(),
    file_name="vitalview_local_resources_template.csv",
    mime="text/csv",
    help="Get a starter CSV with the correct headers: state, county, section, label, url"
)
# --- Forgot Password ---
with st.sidebar.expander("🔁 Forgot password?"):
    st.info("If you forgot your password, enter your email below to request a reset link.")
    with st.form("reset_request_form"):
        email_reset = st.text_input("Email address")
        submit_reset = st.form_submit_button("Send reset link")
        if submit_reset:
            if email_reset:
                st.success("A password reset link will be sent to your email (demo placeholder).")
            else:
                st.warning("Please enter your email address first.")
# ----------------------------
# Plan selection (demo override when logged out)
# ----------------------------
with st.sidebar.expander("💳 Plan (demo selector when logged out)"):
    st.session_state.plan = st.radio("Choose plan (demo only)", ["free","pro","enterprise"],
                                     index=["free","pro","enterprise"].index(st.session_state.plan))

# Determine active plan
active_plan = st.session_state.user["plan"] if st.session_state.user else st.session_state.plan
FEATURES = PLAN_FEATURES.get(active_plan, PLAN_FEATURES["free"])
st.markdown(
    f"<div style='text-align:center;color:#555;font-size:0.95em;'>"
    f"Active Plan: <b>{active_plan.title()}</b> — Exports: <b>{'ON' if FEATURES['exports'] else 'OFF'}</b></div>",
    unsafe_allow_html=True
)

# ----------------------------
# Upgrade via Stripe (test mode)
# ----------------------------
st.sidebar.markdown("---")
st.sidebar.subheader("Upgrade (Stripe Test)")
def start_checkout(price_id: str, user_email: str, success_plan: str):
    if stripe is None or not getattr(stripe, "api_key", ""):
        st.sidebar.error("Stripe not configured. Set STRIPE_TEST_KEY / PRICE env vars.")
        return
    if not user_email:
        st.sidebar.error("Log in first.")
        return
    try:
        session = stripe.checkout.Session.create(
            mode="subscription",
            payment_method_types=["card"],
            line_items=[{"price": price_id, "quantity": 1}],
            success_url="https://example.com/success",
            cancel_url="https://example.com/cancel",
            customer_email=user_email
        )
        st.sidebar.success("Checkout session created.")
        st.sidebar.link_button("Open Stripe Checkout", session.url)
        # DEMO: instantly flip plan (real apps: use Stripe webhooks)
        if st.sidebar.button("Simulate success (demo)"):
            update_plan(user_email, success_plan)
            if st.session_state.user and st.session_state.user["email"] == user_email:
                st.session_state.user["plan"] = success_plan
            st.sidebar.success(f"Plan upgraded to {success_plan.title()}. Reload the page.")
    except Exception as e:
        st.sidebar.error(f"Stripe error: {e}")

col1, col2 = st.sidebar.columns(2)
with col1:
    if st.button("Upgrade to Pro"):
        if not STRIPE_PRICE_PRO: st.sidebar.error("Missing STRIPE_PRICE_PRO"); 
        else: start_checkout(STRIPE_PRICE_PRO, st.session_state.user["email"] if st.session_state.user else None, "pro")
with col2:
    if st.button("Enterprise"):
        if not STRIPE_PRICE_ENT: st.sidebar.error("Missing STRIPE_PRICE_ENT"); 
        else: start_checkout(STRIPE_PRICE_ENT, st.session_state.user["email"] if st.session_state.user else None, "enterprise")
# ===== Narrative history helpers =====
if "narrative_history" not in st.session_state:
    st.session_state.narrative_history = []  # list of dicts

def save_narrative_to_history(text: str, label: str = "Untitled narrative"):
    """Store a short history of generated narratives in session_state."""
    if not text:
        return
    entry = {
        "label": label,
        "text": text,
    }
    # keep the last 15 only
    st.session_state.narrative_history.append(entry)
    if len(st.session_state.narrative_history) > 15:
        st.session_state.narrative_history = st.session_state.narrative_history[-15:]
# ----------------------------
# Data helpers & demo
# ----------------------------
# ---------- Master catalog of national + nonprofit resources ----------
# NEED_CATALOG = {
#
#     "Food Access": [
#         ("Food", "FindHelp.org – Food Assistance", "https://www.findhelp.org/"),
#         ("Food", "Feeding America – Food Banks", "https://www.feedingamerica.org/find-your-local-foodbank"),
#     ],
#
#     "Mental Health": [
#         ("Mental Health", "988 Suicide & Crisis Lifeline", "https://988lifeline.org/"),
#         ("Mental Health", "NAMI – Resources & Local Chapters", "https://www.nami.org/Support-Education/NAMI-HelpLine"),
#     ],
#
#     "Housing": [
#         ("Housing", "HUD Housing Assistance", "https://www.hud.gov/topics/rental_assistance"),
#         ("Housing", "FindHelp.org – Housing", "https://www.findhelp.org/housing"),
#     ],
#
#     "Transportation": [
#         ("Transportation", "FindHelp.org – Transportation", "https://www.findhelp.org/transportation"),
#     ],
#
#     "Healthcare / Coverage": [
#         ("Health", "Healthcare.gov", "https://www.healthcare.gov"),
#         ("Health", "Medicaid by State", "https://www.medicaid.gov/about-us/contact-us/index.html"),
#     ],
#
#     # ------------------------------------------------
#     # 🌎 CULTURALLY-SPECIFIC COMMUNITY ORGANIZATIONS
#     # ------------------------------------------------
#     "Culturally-Specific Community Orgs": [
#
#         # ----- Black / African-American / Black-Led -----
#         ("Black / African-American", "NAACP – Local Branches", "https://naacp.org/find-resources"),
#         ("Black / African-American", "National Urban League – Local Affiliates", "https://nul.org/program/local-affiliates"),
#         ("Black-Led", "Black Emotional & Mental Health Collective (BEAM)", "https://beam.community/"),
#         ("Black-Led", "Color of Change – Advocacy", "https://colorofchange.org"),
#
#         # ----- Latinx / Hispanic -----
#         ("Latino / Hispanic", "Hispanic Federation", "https://hispanicfederation.org/programs"),
#         ("Latino / Hispanic", "National Alliance for Hispanic Health", "https://www.healthyamericas.org"),
#         ("Latino / Hispanic", "LatinoJustice PRLDEF", "https://latinojustice.org"),
#
#         # ----- Asian-American / Pacific Islander -----
#         ("Asian American / Pacific Islander", "Asian Americans Advancing Justice", "https://www.advancingjustice-aajc.org/"),
#         ("Asian American / Pacific Islander", "National CAPACD – AAPI Orgs", "https://www.nationalcapacd.org/"),
#
#         # ----- LGBTQ+ -----
#         ("LGBTQ+", "The Trevor Project – Resources", "https://www.thetrevorproject.org/resources/"),
#         ("LGBTQ+", "GLAAD Resource Hub", "https://www.glaad.org/resources"),
#         ("LGBTQ+", "CenterLink – LGBTQ Centers", "https://www.lgbtcenters.org/"),
#
#         # ----- Native / Indigenous -----
#         ("Native / Indigenous", "Native Governance Center", "https://nativegov.org/resources/"),
#         ("Native / Indigenous", "National Congress of American Indians", "https://www.ncai.org/resources/"),
#     ],
# }

# ------------------------------------------------
# 🌎 CULTURALLY-SPECIFIC COMMUNITY ORGANIZATIONS
# ------------------------------------------------
# ----------------------------------------------------
# 🌎 NATIONAL RESOURCE LIBRARY (UPGRADED FOR VITALVIEW)
# ----------------------------------------------------
NEED_CATALOG = {

    # -----------------------------
    # 🍎 FOOD ACCESS & NUTRITION
    # -----------------------------
    "Food Access": [
        ("Food Banks", "Feeding America – Food Bank Locator", "https://www.feedingamerica.org/find-your-local-foodbank"),
        ("Government Assistance", "USDA SNAP Program", "https://www.fns.usda.gov/snap/apply"),
        ("WIC Support", "WIC Program Locator", "https://www.fns.usda.gov/wic"),
        ("Meal Programs", "Meals on Wheels (Nationwide)", "https://www.mealsonwheelsamerica.org/find-meals"),
        ("Search Platform", "FindHelp.org – Food Programs", "https://www.findhelp.org/food"),
    ],

    # -----------------------------
    # 🧠 MENTAL HEALTH & SUBSTANCE USE
    # -----------------------------
    "Mental Health": [
        ("Emergency", "988 Suicide & Crisis Lifeline", "https://988lifeline.org/"),
        ("Counseling", "SAMHSA Treatment Locator", "https://findtreatment.samhsa.gov/"),
        ("Directories", "Psychology Today — Therapist Finder", "https://www.psychologytoday.com/us/therapists"),
        ("Hotline", "NAMI Helpline", "https://www.nami.org/help"),
        ("Youth", "The Trevor Project (LGBTQ Youth Crisis)", "https://www.thetrevorproject.org/"),
        ("Addiction Support", "AA — Meeting Locator", "https://www.aa.org/meeting-guide"),
        ("Addiction Support", "NA — Meeting Locator", "https://www.na.org/meetingsearch/"),
    ],

    # -----------------------------
    # 🏠 HOUSING & HOMELESS SERVICES
    # -----------------------------
    "Housing": [
        ("Shelter Search", "HUD Homeless Assistance", "https://www.hudexchange.info/homelessness-assistance/"),
        ("Emergency Housing", "ShelterListings.org", "https://www.shelterlistings.org/"),
        ("Rental Help", "HUD Rental Assistance", "https://www.hud.gov/topics/rental_assistance"),
        ("Search Platform", "FindHelp.org – Housing", "https://www.findhelp.org/housing"),
    ],

    # -----------------------------
    # 🚗 TRANSPORTATION SUPPORT
    # -----------------------------
    "Transportation": [
        ("General Transportation Help", "FindHelp.org – Transportation", "https://www.findhelp.org/transportation"),
        ("Medical Rides", "Medicaid NEMT (Non-Emergency Medical Transport)", "https://www.medicaid.gov/medicaid/benefits/nemt/index.html"),
        ("Medical Transport", "Ride Health (Patients)", "https://www.ridehealth.com/"),
    ],

    # -----------------------------
    # 🩺 HEALTHCARE & INSURANCE
    # -----------------------------
    "Healthcare / Coverage": [
        ("Insurance", "Healthcare.gov – Apply for Coverage", "https://www.healthcare.gov"),
        ("Medicaid", "Medicaid by State", "https://www.medicaid.gov/about-us/contact-us/index.html"),
        ("CHIP", "Children’s Health Insurance Program (CHIP)", "https://www.healthcare.gov/medicaid-chip/"),
        ("Low-Cost Clinics", "HRSA Health Center Finder", "https://findahealthcenter.hrsa.gov/"),
    ],

    # -----------------------------
    # 🚨 CRISIS & SAFETY
    # -----------------------------
    "Crisis / Safety": [
        ("Immediate Danger", "Call 911", ""),
        ("Crisis Line", "988 Suicide & Crisis Lifeline", "https://988lifeline.org/"),
        ("Domestic Violence", "National Domestic Violence Hotline", "https://www.thehotline.org/"),
        ("Victim Support", "RAINN Sexual Assault Hotline", "https://www.rainn.org/"),
        ("Youth Safety", "National Runaway Safeline", "https://www.1800runaway.org/"),
    ],

    # -----------------------------
    # 💡 UTILITIES, BILL HELP, FINANCIAL AID
    # -----------------------------
    "Financial / Utility Help": [
        ("Bill Assistance", "LIHEAP Energy Assistance", "https://www.acf.hhs.gov/ocs/programs/liheap"),
        ("General Help", "FindHelp.org – Financial Assistance", "https://www.findhelp.org/financial-assistance"),
        ("Tax Prep", "IRS Volunteer Tax Assistance (VITA)", "https://www.irs.gov/individuals/free-tax-return-preparation-for-qualifying-taxpayers"),
    ],

    # -----------------------------
    # 👵 SENIOR RESOURCES
    # -----------------------------
    "Older Adults / Seniors": [
        ("Meals", "Meals on Wheels", "https://www.mealsonwheelsamerica.org/find-meals"),
        ("Care Support", "Eldercare Locator", "https://eldercare.acl.gov/"),
    ],

    # -----------------------------
    # ♿ DISABILITY SUPPORT
    # -----------------------------
    "Disability Services": [
        ("National Directory", "Disability.gov", "https://www.usa.gov/disability-services"),
        ("Benefits", "Social Security Disability (SSDI)", "https://www.ssa.gov/benefits/disability/"),
        ("Education", "ADA National Network", "https://adata.org/"),
    ],

    # -----------------------------
    # 💼 EMPLOYMENT & LEGAL HELP
    # -----------------------------
    "Employment / Legal": [
        ("Job Support", "CareerOneStop.org", "https://www.careeronestop.org/"),
        ("Worker Rights", "EEOC Discrimination Help", "https://www.eeoc.gov/"),
        ("Legal Aid", "Legal Services Corporation Finder", "https://www.lsc.gov/what-legal-aid/find-legal-aid"),
    ],

    # -----------------------------
    # 📚 YOUTH & FAMILY SUPPORT
    # -----------------------------
    "Youth & Family": [
        ("Childcare", "ChildCare.gov", "https://www.childcare.gov/"),
        ("Parent Support", "Parents Helping Parents", "https://www.php.com/"),
        ("Youth Programs", "Boys & Girls Clubs of America", "https://www.bgca.org/get-involved/find-a-club"),
    ],

    # -----------------------------
    # 🧬 PUBLIC HEALTH DATA
    # -----------------------------
    "Public Health Data": [
        ("CDC", "CDC Data Portal", "https://data.cdc.gov/"),
        ("County Rankings", "County Health Rankings", "https://www.countyhealthrankings.org/"),
        ("Census", "US Census API", "https://www.census.gov/data/developers/data-sets.html"),
    ],

}
# -------------------------------
# MASTER RESOURCE DICTIONARY
# -------------------------------
NEED_CATALOG = {

    "Food Access": [
        ("Food", "FindHelp.org – Food Assistance", "https://www.findhelp.org/"),
        ("Food", "Feeding America – Food Banks", "https://www.feedingamerica.org/find-your-local-foodbank"),
    ],

    "Mental Health": [
        ("Mental Health", "988 Suicide & Crisis Lifeline", "https://988lifeline.org/"),
        ("Mental Health", "NAMI – Resources & Local Chapters", "https://www.nami.org/Support-Education/NAMI-HelpLine"),
    ],

    "Housing": [
        ("Housing", "HUD Housing Assistance", "https://www.hud.gov/topics/rental_assistance"),
        ("Housing", "FindHelp.org – Housing", "https://www.findhelp.org/housing"),
    ],

    # ... ALL OTHER NEED_CATALOG ENTRIES ...

}   # ← THIS **must end** the NEED_CATALOG dictionary


# ---------------------------------------------------------
# 📍 ILLINOIS DEEP RESOURCE EXPANSION (LOCALIZED)
# ---------------------------------------------------------
# --- Illinois county-level resources by NEED type ---
ILLINOIS_RESOURCES = {
    "Food Access": {
        "Cook": [
            ("Greater Chicago Food Depository", "https://www.chicagosfoodbank.org/"),
            ("Find Food – Chicago Food Depository Map", "https://www.chicagosfoodbank.org/find-food/"),
            ("Love Fridge Chicago – Community Fridges", "https://www.thelovefridge.com/"),
        ],
        "All Counties": [
            ("Illinois DHS – SNAP & Food Assistance", "https://www.dhs.state.il.us/page.aspx?item=30357"),
            ("Feeding Illinois – Find a Local Food Bank", "https://www.feedingillinois.org/need-food/"),
            ("FindHelp.org – Illinois Food Resources", "https://www.findhelp.org/"),
        ],
    },

    "Mental Health": {
        "Cook": [
            ("Chicago Dept. of Public Health – Mental Health Clinics", "https://www.chicago.gov/city/en/depts/cdph/provdrs/mental_health.html"),
            ("Thresholds Chicago – Behavioral Health & Housing", "https://www.thresholds.org/"),
            ("NAMI Chicago – Support & Resources", "https://www.namichicago.org/"),
        ],
        "All Counties": [
            ("988 Suicide & Crisis Lifeline", "https://988lifeline.org/"),
            ("Illinois Warm Line (Mental Health Support)", "https://www.dhs.state.il.us/page.aspx?item=30357"),
            ("NAMI Illinois – Find Local Affiliates", "https://namiillinois.org/"),
        ],
    },

    "Housing": {
        "Cook": [
            ("Housing Authority of Cook County", "https://thehacc.org/"),
            ("City of Chicago – Affordable Rental Housing", "https://www.chicago.gov/city/en/depts/doh/provdrs/affordable_housing.html"),
        ],
        "All Counties": [
            ("Illinois Housing Development Authority – Resource Hub", "https://www.ihda.org/about-ihda/resource-links/"),
            ("HUD Resource Locator (Illinois)", "https://resources.hud.gov/"),
        ],
    },
}
IL_RESOURCE_MAP = {
    ("Illinois", "Chicago"): [
        ("Food Access", "Chicago Food Depository – Local Food Pantries", "https://www.chicagosfoodbank.org/find-food/"),
        ("Food Access", "Love Fridge Chicago – Community Fridges", "https://www.thelovefridge.com/"),

        ("Mental Health", "Chicago Mental Health Clinics – CDPH", "https://www.chicago.gov/city/en/depts/cdph/provdrs/mental_health.html"),
        ("Mental Health", "Thresholds Chicago – Behavioral Health & Housing", "https://www.thresholds.org/"),
    ],

    ("Illinois", "Cook"): [
        ("Food Access", "Greater Chicago Food Depository", "https://www.chicagosfoodbank.org/"),
        ("Housing", "Cook County Housing Authority", "https://thehacc.org/"),
        ("Mental Health", "NAMI Chicago", "https://www.namichicago.org/"),
    ],

    # ...ALL OTHER COUNTIES...
}


NONPROFIT_CATALOG = {
    "Black / African-American": [
        ("NAACP – Local Branches", "https://naacp.org/find-resources"),
        ("National Urban League – Affiliates", "https://nul.org/program/local-affiliates"),
        ("BEAM – Black Emotional & Mental Health", "https://beam.community/"),
        ("Color of Change – Advocacy", "https://colorofchange.org"),
    ],
    "Latinx / Hispanic": [
        ("Hispanic Federation", "https://hispanicfederation.org/programs"),
        ("UnidosUS – Affiliates", "https://www.unidosus.org/affiliates/"),
        ("National Alliance for Hispanic Health", "https://www.healthyamericas.org"),
    ],
    "Asian American / Pacific Islander": [
        ("Asian Americans Advancing Justice", "https://www.advancingjustice-aajc.org/"),
        ("National CAPACD – AAPI Orgs", "https://www.nationalcapacd.org/"),
    ],
    "Native / Indigenous": [
        ("Native Governance Center", "https://nativegov.org/resources/"),
        ("National Congress of American Indians", "https://www.ncai.org/resources/"),
    ],
    "LGBTQ+": [
        ("The Trevor Project – Resources", "https://www.thetrevorproject.org/resources/"),
        ("GLAAD Resource Hub", "https://www.glaad.org/resources"),
        ("CenterLink – LGBTQ+ Centers", "https://www.lgbtcenters.org/"),
    ],
}

# ===== Local Resources CSV template =====
def resources_csv_template_bytes() -> bytes:
    import pandas as pd
    cols = ["state","county","section","label","url"]
    sample_rows = [
        ["Illinois","Cook","Health Access","Cook County Health — Clinics","https://cookcountyhealth.org/locations/"],
        ["Illinois","Cook","Food & Nutrition","Greater Chicago Food Depository — Find Food","https://www.chicagosfoodbank.org/find-food/"],
        ["Illinois","Cook","Behavioral Health","NAMI Chicago Helpline","https://www.namichicago.org/helpline"],
        ["Illinois","Cook","Housing","Chicago 311 — Homeless Services","https://www.chicago.gov/city/en/depts/fss/provdrs/emerg/svcs/emergency-shelter.html"],
        ["Illinois","Cook","Transportation","CTA Reduced/Free Ride Programs","https://www.transitchicago.com/reduced-fare/"],
    ]
    df = pd.DataFrame(sample_rows, columns=cols)
    return df.to_csv(index=False).encode("utf-8")
# optional: your Chicagoland local directory (extend as you grow)
LOCAL_DIR_IL = {
    "Cook": [
        ("Cook County Health — Clinics", "https://cookcountyhealth.org/locations/"),
        ("Greater Chicago Food Depository — Find Food", "https://www.chicagosfoodbank.org/find-food/"),
        ("NAMI Chicago Helpline", "https://www.namichicago.org/helpline"),
        ("Chicago 311 — Homeless Services", "https://www.chicago.gov/city/en/depts/fss/provdrs/emerg/svcs/emergency-shelter.html"),
        ("CTA Reduced/Free Ride Programs", "https://www.transitchicago.com/reduced-fare/"),
    ],
    "Lake": [
        ("Lake County Health Dept. — Services", "https://www.lakecountyil.gov/2313/"),
        ("Northern IL Food Bank — Find Food", "https://solvehungertoday.org/get-help/"),
        ("Lake County Crisis Care", "https://www.lakecountyil.gov/2399/Crisis-Care-Program"),
    ],
    "Will": [
        ("Will County Health Dept. — Clinics", "https://willcountyhealth.org/"),
        ("Northern IL Food Bank — Find Food", "https://solvehungertoday.org/get-help/"),
        ("Will County Behavioral Health", "https://willcountyhealth.org/programs/behavioral-health/"),
    ],
}

# ---------- Local + nonprofit resources by state/county ----------

def local_resources_for(sel_state: str, sel_county: str, need: str):
    """
    Return a list of (section, label, url) for the chosen state/county/need.
    We always mix:
      - Local nonprofits (if we know them)
      - National + nonprofit resources from NEED_CATALOG
    """
    sel_state  = (sel_state or "").title()
    sel_county = (sel_county or "").title()
    base = NEED_CATALOG.get(need, [])

    # --- Example: Chicago-area nonprofit heavy (your home base) ---
    if sel_state == "Illinois" and sel_county == "Cook":
        local = []

        if need in ("Food Access", "Nonprofit / Community Orgs"):
            local += [
                ("Local Nonprofit", "Greater Chicago Food Depository", "https://www.chicagosfoodbank.org/"),
                ("Local Nonprofit", "Chicago Food Policy Action Council", "https://www.chicagofoodpolicy.com/"),
            ]

        if need in ("Mental Health", "Nonprofit / Community Orgs"):
            local += [
                ("Local Nonprofit", "NAMI Chicago", "https://www.namichicago.org/"),
                ("Local Nonprofit", "Thresholds (Mental Health Services)", "https://www.thresholds.org/"),
            ]

        if need in ("Housing & Utilities", "Nonprofit / Community Orgs"):
            local += [
                ("Local Nonprofit", "Housing Action Illinois", "https://housingactionil.org/"),
                ("Local Nonprofit", "Chicago Coalition for the Homeless", "https://www.chicagohomeless.org/"),
                ("Local Nonprofit", "Catholic Charities of the Archdiocese of Chicago", "https://www.catholiccharities.net/"),
            ]

        if need in ("Healthcare Access", "Nonprofit / Community Orgs"):
            local += [
                ("Local Nonprofit", "Access Community Health Network", "https://www.achn.net/"),
                ("Local Nonprofit", "Erie Family Health Centers", "https://www.eriefamilyhealth.org/"),
            ]

        if need in ("Grants & Funding", "Nonprofit / Community Orgs"):
            local += [
                ("Local Nonprofit", "United Way of Metro Chicago", "https://liveunitedchicago.org/"),
                ("Local Nonprofit", "Chicago Community Trust", "https://www.cct.org/"),
            ]

        # Always return local first, then the base catalog
        return local + base

    # --- Example: other IL counties with lighter local coverage ---
    if sel_state == "Illinois" and sel_county == "Will":
        local = []
        if need in ("Food Access", "Nonprofit / Community Orgs"):
            local += [
                ("Local Nonprofit", "Northern Illinois Food Bank – Will County", "https://solvehungertoday.org/get-help/"),
            ]
        if need in ("Housing & Utilities", "Nonprofit / Community Orgs"):
            local += [
                ("Local Nonprofit", "Will County Center for Community Concerns", "https://wcccc.net/"),
            ]
        return local + base

    # --- Fallback for other states/counties: use national + nonprofit directories ---
    return base + [
        ("Directory", "FindHelp.org — Local Resources (all needs)", "https://www.findhelp.org/"),
        ("Directory", "211.org — Local Services (all needs)", "https://www.211.org"),
        ("Directory", "GuideStar / Candid – Find Local Nonprofits", "https://www.guidestar.org"),
    ]
# ===== Load & index local resources from CSV =====
def local_resources(state: str, county: str) -> list[tuple[str, str]]:
    """
    Priority:
      1) Uploaded CSV entries for (state, county)
      2) Built-in Chicagoland directory (LOCAL_DIR_IL)
      3) National defaults
    """
    state = (state or "").title()
    county = (county or "").title()

    # 1) uploaded CSV
    if "UPLOADED_RESOURCES" in globals():
        entries = UPLOADED_RESOURCES.get((state, county), [])
        if entries:
            # return as (label, url) but keep section later in the tab for grouping
            return entries  # this is list of (section, label, url)

    # 2) built-in IL directory
    if state == "Illinois" and county in LOCAL_DIR_IL:
        return [("Local", label, url) for (label, url) in LOCAL_DIR_IL[county]]

    # 3) national fallbacks
    return [
        ("National", "Find a Community Health Center (HRSA)", "https://findahealthcenter.hrsa.gov"),
        ("National", "Find a Food Bank (Feeding America)", "https://www.feedingamerica.org/find-your-local-foodbank"),
        ("National", "SAMHSA Treatment Locator", "https://findtreatment.gov"),
        ("National", "HUD Resource Locator", "https://resources.hud.gov/"),
        ("National", "211.org – Local Services", "https://www.211.org"),
        ("National", "Benefits.gov – Eligibility Finder", "https://www.benefits.gov/"),
    ]
    # normalize columns
    df.columns = [c.strip().lower() for c in df.columns]
    required = {"state", "county", "section", "label", "url"}
    if not required.issubset(set(df.columns)):
        st.warning(f"Resources CSV missing columns: {required - set(df.columns)}")
        return {}

    # clean
    for c in ["state", "county", "section", "label", "url"]:
        df[c] = df[c].astype(str).str.strip()

    # title-case state & county to match your filters
    df["state"] = df["state"].str.title()
    df["county"] = df["county"].str.title()

    # build index
    resources = {}
    for (_, row) in df.iterrows():
        key = (row["state"], row["county"])
        resources.setdefault(key, []).append((row["section"], row["label"], row["url"]))
    return resources

# hold parsed resources in memory
# ===== Load & index local resources from CSV =====
def load_local_resources_csv(file) -> dict:
    """
    CSV schema (headers, case-insensitive):
      state, county, section, label, url
    Returns: dict[(State, County)] -> list of (section, label, url)
    """
    if file is None:
        return {}

    try:
        df = pd.read_csv(file)
    except Exception:
        try:
            df = pd.read_csv(file, encoding="utf-8-sig")
        except Exception as e:
            st.warning(f"Could not read resources CSV: {e}")
            return {}

    # normalize columns
    df.columns = [c.strip().lower() for c in df.columns]
    required = {"state", "county", "section", "label", "url"}
    if not required.issubset(set(df.columns)):
        st.warning(f"Resources CSV missing columns: {required - set(df.columns)}")
        return {}

    # clean up text
    for c in ["state", "county", "section", "label", "url"]:
        df[c] = df[c].astype(str).str.strip()

    # title-case state & county to match your filters
    df["state"] = df["state"].str.title()
    df["county"] = df["county"].str.title()

    # build lookup dictionary
    resources = {}
    for _, row in df.iterrows():
        key = (row["state"], row["county"])
        resources.setdefault(key, []).append((row["section"], row["label"], row["url"]))

    return resources
UPLOADED_RESOURCES = load_local_resources_csv(res_csv)

def need_search_links(need: str, state: str, county: str) -> list[tuple[str, str]]:
    """
    Build 'active' search links for the selected need + user’s state/county:
      - 211 deep-link query
      - Google 'site:' queries for official sources
    """
    q_parts = [need]
    if county: q_parts.append(county)
    if state:  q_parts.append(state)
    q = " ".join(q_parts)

    links = []
    # 211 deep-link
    links.append(("Search 211 for this need", f"https://www.211.org/search?search={quote_plus(q)}"))

    # Google site: helpers (favor .gov/.org and local)
    g = quote_plus(q)
    links.extend([
        (f"Search .gov for {need}", f"https://www.google.com/search?q=site%3A.gov+{g}"),
        (f"Search .org for {need}", f"https://www.google.com/search?q=site%3A.org+{g}"),
        (f"{state} government help (Google)", f"https://www.google.com/search?q={quote_plus(state + ' ' + need)}") if state else None,
    ])
    return [x for x in links if x]
def _make_sample():
    counties = [("Illinois","Cook","17031"),("Illinois","Lake","17097"),("Illinois","Will","17197")]
    years = list(range(2019, 2025))
    rows=[]
    def trend(a,b,n): return [round(a+(b-a)*i/(n-1),2) for i in range(n)]
    ob={"Cook":trend(29,33,len(years)),"Lake":trend(25,29,len(years)),"Will":trend(26,31,len(years))}
    pm={"Cook":trend(11.5,9.2,len(years)),"Lake":trend(10.8,8.9,len(years)),"Will":trend(11.2,9.1,len(years))}
    un={"Cook":trend(15,11,len(years)),"Lake":trend(12,9,len(years)),"Will":trend(13,9.5,len(years))}
    nc={"Cook":trend(16,15,len(years)),"Lake":trend(7,6.5,len(years)),"Will":trend(6.3,5.9,len(years))}
    fd={"Cook":{2019:17.6,2022:16.8,2024:16.2},"Lake":{2019:10.6,2022:10.1,2024:9.8},"Will":{2019:12.7,2022:12.1,2024:11.9}}
    for (s,c,f) in counties:
        for i,y in enumerate(years):
            rows.append([s,c,f,y,"Obesity (%)",ob[c][i],"percent"])
            rows.append([s,c,f,y,"PM2.5 (µg/m³)",pm[c][i],"ugm3"])
            rows.append([s,c,f,y,"Uninsured (%)",un[c][i],"percent"])
            rows.append([s,c,f,y,"No Car Households (%)",nc[c][i],"percent"])
        for y in fd[c]:
            rows.append([s,c,f,y,"Food Desert (%)",fd[c][y],"percent"])
    return pd.DataFrame(rows, columns=["state","county","fips","year","indicator","value","unit"])
from datetime import datetime

def _save_narrative(text: str, state_list, county_list):
    if "narratives" not in st.session_state:
        st.session_state.narratives = []
    st.session_state.narratives.append({
        "ts": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "states": list(state_list) if state_list else [],
        "counties": list(county_list) if county_list else [],
        "text": text,
    })
def enforce_schema(df: pd.DataFrame) -> pd.DataFrame:
    req = {"state","county","fips","year","indicator","value","unit"}
    df = df.copy()
    df.columns = [c.strip().lower() for c in df.columns]
    missing = req - set(df.columns)
    if missing:
        st.error(f"Missing columns: {missing}"); st.stop()
    df["year"] = pd.to_numeric(df["year"], errors="coerce")
    df["value"] = pd.to_numeric(df["value"], errors="coerce")
    df = df.dropna(subset=["year","value"])
    for col in ("state","county","indicator","unit"):
        df[col] = df[col].astype(str).str.strip()
        if col in ("state","county"): df[col] = df[col].str.title()
    return df
# ===== Local resource linker =====
def local_resources(state: str, county: str) -> list[tuple[str,str,str]]:
    """
    returns a list of (section, label, url) tuples for the given state/county.
    expand this table over time with your most common regions.
    """
    state = (state or "").title()
    county = (county or "").title()

    # known Chicagoland examples
    IL = {
        "Cook": [
            ("🏥 Health Access", "Cook County Health — Clinics", "https://cookcountyhealth.org/locations/"),
            ("🏥 Health Access", "Find a FQHC (HRSA)", "https://findahealthcenter.hrsa.gov"),
            ("🌱 Food & Nutrition", "Greater Chicago Food Depository — Find Food", "https://www.chicagosfoodbank.org/find-food/"),
            ("🌱 Food & Nutrition", "Illinois SNAP (ABE) Application", "https://abe.illinois.gov/abe/access/"),
            ("💬 Behavioral Health", "NAMI Chicago Helpline", "https://www.namichicago.org/helpline"),
            ("🏠 Housing", "Chicago 311 — Homeless Services", "https://www.chicago.gov/city/en/depts/fss/provdrs/emerg/svcs/emergency-shelter.html"),
            ("🚍 Transportation", "CTA Reduced/Free Ride Programs", "https://www.transitchicago.com/reduced-fare/"),
        ],
        "Lake": [
            ("🏥 Health Access", "Lake County Health Dept. — Services", "https://www.lakecountyil.gov/2313/"),
            ("🌱 Food & Nutrition", "Northern IL Food Bank — Find Food", "https://solvehungertoday.org/get-help/"),
            ("💬 Behavioral Health", "Lake County Crisis Care", "https://www.lakecountyil.gov/2399/Crisis-Care-Program"),
        ],
        "Will": [
            ("🏥 Health Access", "Will County Health Dept. — Clinics", "https://willcountyhealth.org/"),
            ("🌱 Food & Nutrition", "Northern IL Food Bank — Find Food", "https://solvehungertoday.org/get-help/"),
            ("💬 Behavioral Health", "Will County Behavioral Health", "https://willcountyhealth.org/programs/behavioral-health/"),
        ],
    }

    if state == "Illinois" and county in IL:
        return IL[county]

    # sensible national defaults
    return [
        ("🏥 Health Access", "Find a Community Health Center (HRSA)", "https://findahealthcenter.hrsa.gov"),
        ("🌱 Food & Nutrition", "Feeding America — Food Bank Locator", "https://www.feedingamerica.org/find-your-local-foodbank"),
        ("💬 Behavioral Health", "SAMHSA Treatment Locator", "https://findtreatment.gov"),
        ("🏠 Housing", "HUD Resource Locator", "https://resources.hud.gov/"),
        ("🚍 Transportation", "211.org — Local transportation help", "https://www.211.org"),
        ("💼 Benefits", "Benefits.gov — Eligibility Finder", "https://www.benefits.gov/"),
    ]
def safe_csv_bytes(df: pd.DataFrame) -> bytes:
    def esc(x):
        if isinstance(x,str) and x and x[0] in ("=","+","-","@"): return "'"+x
        return x
    return df.applymap(esc).to_csv(index=False).encode("utf-8")
from io import BytesIO  # if not already imported at top

# ---------- SAFE EXCEL EXPORT (no crashes if missing) ----------
def to_excel_bytes(df: pd.DataFrame) -> bytes:
    """
    Export DataFrame to XLSX safely.
    If xlsxwriter is missing, returns empty bytes and caller will warn the user.
    """
    if not HAS_XLSX:
        return b""  # gracefully fallback

    from io import BytesIO
    buffer = BytesIO()

    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="Sheet1")

    return buffer.getvalue()

def zscore(s: pd.Series) -> pd.Series:
    s = pd.to_numeric(s, errors="coerce").astype(float)
    std = s.std(ddof=0) or 1.0
    return (s - s.mean()) / std

def derive_pivot(df_latest: pd.DataFrame) -> pd.DataFrame:
    if df_latest is None or df_latest.empty: return pd.DataFrame()
    return df_latest.pivot_table(index=["state","county","fips"],
                                 columns="indicator", values="value", aggfunc="mean")

def to_pdf_bytes(text: str, title="VitalView Report") -> bytes:
    if canvas is None: return b""
    buf = __import__("io").BytesIO()
    c = canvas.Canvas(buf, pagesize=letter); w,h = letter
    margin = 0.75*inch; y = h - margin
    c.setTitle(title); c.setFont("Helvetica-Bold", 14); c.drawString(margin,y,title); y -= 0.35*inch
    c.setFont("Helvetica",10); maxw = w-2*margin
    for raw in text.replace("\r","").split("\n"):
        if not raw.strip(): y -= 0.18*inch; continue
        for line in simpleSplit(raw,"Helvetica",10,maxw):
            if y < margin: c.showPage(); y = h-margin; c.setFont("Helvetica",10)
            c.drawString(margin,y,line); y -= 0.16*inch
    c.showPage(); c.save(); pdf = buf.getvalue(); buf.close(); return pdf

# ----------------------------
# Sidebar: About + Data
# ----------------------------
with st.sidebar.expander("ℹ️ About VitalView", expanded=True):
    st.write("Visualize local health data, identify disparities, and export grant-ready narratives.")

demo_mode = st.sidebar.checkbox("🧪 Demo Mode (sample data)", value=True)
# ----------------------------
# Data load (CSV, Excel, Google Sheets, or Sample)
# ----------------------------
st.sidebar.header("Data")

uploaded = st.sidebar.file_uploader(
    "Upload data (CSV or Excel)",
    type=["csv", "xlsx", "xls", "xlsm", "ods"],
    accept_multiple_files=False,
    key="data_upload_main"
)

sheet_url = st.sidebar.text_input(
    "…or paste a public Google Sheets link",
    value="",
    placeholder="https://docs.google.com/spreadsheets/…",
    key="data_gsheet_url"
)

use_sample = demo_mode and (uploaded is None) and (not sheet_url.strip())

if use_sample:
    st.sidebar.caption("Using demo sample data.")
    df = enforce_schema(_make_sample_simple())
else:
    try:
        if uploaded is not None:
            raw_df = load_any_table(uploaded)
            st.sidebar.success(f"Loaded file: {uploaded.name}")
        elif sheet_url.strip():
            raw_df = load_google_sheet(sheet_url.strip())
            st.sidebar.success("Loaded Google Sheet.")
        else:
            # If user turned off demo but didn't provide data, fall back safely
            st.sidebar.warning("No file or Google Sheet provided — using sample data.")
            raw_df = _make_sample_simple()

        df = enforce_schema(raw_df)
    except Exception as e:
        st.sidebar.error(f"Couldn't read that file/link: {e}")
        st.sidebar.info("Falling back to sample data so the app still runs.")
        df = enforce_schema(_make_sample_simple())
# ---------- Flexible loaders: CSV, Excel, Google Sheets ----------

def load_any_table(file_obj: "UploadedFile") -> pd.DataFrame:
    """
    Read a CSV or Excel-like file from the Streamlit uploader.
    Supports: .csv, .xlsx, .xls, .xlsm, .ods
    """
    name = file_obj.name.lower()

    if name.endswith(".csv"):
        return pd.read_csv(file_obj)

    if name.endswith((".xlsx", ".xls", ".xlsm", ".ods")):
        return pd.read_excel(file_obj)

    # Fallback: try CSV as a last resort
    return pd.read_csv(file_obj)


def load_google_sheet(url: str) -> pd.DataFrame:
    """
    Read a public Google Sheet by turning it into a CSV export link.

    - Works if the sheet is 'Anyone with the link can view'
    - URL examples it supports:
      * .../edit#gid=0
      * .../edit?usp=sharing
      * .../view...
    """
    url = url.strip()

    if "docs.google.com" not in url:
        raise ValueError("That doesn't look like a Google Sheets URL.")

    # Basic transformation: strip anything after '/edit' or '/view' and add export
    base = url
    for marker in ["/edit", "/view"]:
        if marker in base:
            base = base.split(marker)[0]
            break

    csv_url = base.rstrip("/") + "/export?format=csv"

    return pd.read_csv(csv_url)

# If demo mode is on and no file uploaded → use the sample data
use_sample = demo_mode and (uploaded is None)

if use_sample:
    df = enforce_schema(_make_sample_simple())
else:
    df = load_any_file(uploaded) if uploaded is not None else enforce_schema(_make_sample_simple())
# ---------- Data summary & quality checks ----------
def summarize_data(df: pd.DataFrame) -> dict:
    """Quick summary for the homepage."""
    if df is None or df.empty:
        return {
            "rows": 0,
            "years": (None, None),
            "n_counties": 0,
            "n_indicators": 0,
            "missing_values": 0,
        }

    years = df["year"].dropna() if "year" in df.columns else pd.Series([], dtype="float")
    years_min = int(years.min()) if not years.empty else None
    years_max = int(years.max()) if not years.empty else None

    return {
        "rows": int(len(df)),
        "years": (years_min, years_max),
        "n_counties": int(df["county"].nunique()) if "county" in df.columns else 0,
        "n_indicators": int(df["indicator"].nunique()) if "indicator" in df.columns else 0,
        "missing_values": int(df.isna().sum().sum()),
    }


def find_data_issues(df: pd.DataFrame) -> list:
    """Return human-readable data quality issues / cleaning tips."""
    issues = []

    if df is None or df.empty:
        issues.append("No data loaded. Turn on Demo Mode or upload a file to begin exploring.")
        return issues

    # Required columns present?
    required = ["state", "county", "fips", "year", "indicator", "value", "unit"]
    missing_cols = [c for c in required if c not in df.columns]
    if missing_cols:
        issues.append(
            "Missing required columns: "
            + ", ".join(missing_cols)
            + ". Make sure your file includes all standard VitalView fields."
        )

    # Duplicate rows
    dup_count = int(df.duplicated().sum())
    if dup_count > 0:
        issues.append(
            f"{dup_count:,} duplicate row(s) detected. Consider removing duplicates before final analysis."
        )

    # Negative values (often suspicious for these indicators)
    if "value" in df.columns and (df["value"] < 0).any():
        issues.append(
            "Some indicator values are negative. Check those rows to confirm they’re valid (e.g., not a coding error)."
        )

    # Narrow year span
    if "year" in df.columns:
        years = df["year"].dropna()
        if not years.empty and years.max() - years.min() < 3:
            issues.append(
                "Year range is very narrow. Trend lines may be less meaningful; consider adding more years if available."
            )

    # Missing values by indicator
    if "indicator" in df.columns and "value" in df.columns:
        null_by_ind = df[df["value"].isna()].groupby("indicator").size()
        for ind, cnt in null_by_ind.items():
            issues.append(
                f"{cnt} record(s) for '{ind}' are missing values. You may want to impute or drop these before exporting."
            )

    return issues


# Pre-computed summary + issues, reused on the homepage
DATA_SUMMARY = summarize_data(df)
DATA_ISSUES = find_data_issues(df)
# ---------- Flagged rows + schema / documentation helpers ----------

def compute_flagged_rows(df: pd.DataFrame) -> pd.DataFrame:
    """
    Build a small table of 'flagged' rows:
    - missing values
    - negative values
    - duplicate rows
    - weird years
    """
    if df is None or df.empty:
        return pd.DataFrame()

    work = df.copy()
    work["flag_reason"] = ""

    # Missing numeric value
    if "value" in work.columns:
        mask_missing = work["value"].isna()
        work.loc[mask_missing, "flag_reason"] += "Missing value; "

        # Negative values (often suspicious)
        mask_neg = work["value"] < 0
        work.loc[mask_neg, "flag_reason"] += "Negative value; "

    # Year issues
    if "year" in work.columns:
        bad_year = work["year"].isna()
        work.loc[bad_year, "flag_reason"] += "Missing year; "

    # Duplicate rows
    dup_mask = work.duplicated()
    work.loc[dup_mask, "flag_reason"] += "Duplicate row; "

    flagged = work[work["flag_reason"] != ""].copy()
    flagged["flag_reason"] = flagged["flag_reason"].str.rstrip("; ").str.strip()

    # Only show a subset of columns so it’s readable
    keep_cols = [c for c in ["state", "county", "fips", "year", "indicator", "value", "unit", "flag_reason"] if c in flagged.columns]
    return flagged[keep_cols] if not flagged.empty else pd.DataFrame()


def analyze_structure_hints(df: pd.DataFrame) -> list:
    """
    Return 'variable finder' style hints about how the dataset is structured.
    Not AI, but very helpful.
    """
    hints = []
    if df is None or df.empty:
        hints.append("No data loaded yet. Turn on Demo Mode or upload a file to see structure hints.")
        return hints

    required = {"state","county","fips","year","indicator","value","unit"}
    extra_cols = [c for c in df.columns if c not in required]
    missing_cols = [c for c in required if c not in df.columns]

    if extra_cols:
        hints.append("Extra columns detected: " + ", ".join(extra_cols) + ". These can be useful but may need documentation.")
    if missing_cols:
        hints.append("Missing standard VitalView columns: " + ", ".join(missing_cols) + ".")

    # Indicator overview
    if "indicator" in df.columns:
        inds = sorted(df["indicator"].dropna().unique().tolist())
        n_inds = len(inds)
        if n_inds == 0:
            hints.append("No indicator names found. Check that your 'indicator' column is populated.")
        else:
            sample_inds = inds[:8]
            hints.append(f"{n_inds} unique indicators found. Examples: " + "; ".join(sample_inds) + ("..." if n_inds > 8 else ""))

    # Year coverage
    if "year" in df.columns:
        years = df["year"].dropna().unique().tolist()
        if years:
            hints.append(f"Year coverage: {int(min(years))}–{int(max(years))} ({len(years)} distinct year(s)).")
        else:
            hints.append("No valid year values found. Make sure 'year' is numeric.")

    return hints


def build_data_doc(df: pd.DataFrame, summary: dict, issues: list, schema_hints: list) -> str:
    """
    Build a plain-text 'dataset documentation' note that can be downloaded or pasted into a grant.
    """
    lines = []
    lines.append("VitalView Dataset Documentation")
    lines.append("--------------------------------")
    lines.append("")
    lines.append(f"Rows loaded: {summary.get('rows', 0):,}")

    yr_min, yr_max = summary.get("years", (None, None))
    if yr_min and yr_max:
        lines.append(f"Year range: {yr_min}–{yr_max}")
    else:
        lines.append("Year range: (not available)")

    lines.append(f"Unique counties: {summary.get('n_counties', 0):,}")
    lines.append(f"Unique indicators: {summary.get('n_indicators', 0):,}")
    lines.append(f"Total missing values: {summary.get('missing_values', 0):,}")
    lines.append("")

    # Columns
    if df is not None and not df.empty:
        lines.append("Columns:")
        for c in df.columns:
            lines.append(f"  - {c}")
    else:
        lines.append("Columns: (no data)")

    lines.append("")
    lines.append("Schema / Structure hints:")
    if schema_hints:
        for h in schema_hints:
            lines.append(f"  - {h}")
    else:
        lines.append("  - None found.")

    lines.append("")
    lines.append("Data quality notes:")
    if issues:
        for i in issues:
            lines.append(f"  - {i}")
    else:
        lines.append("  - No major issues detected.")

    lines.append("")
    lines.append("Generated by VitalView (v1.0 demo).")
    return "\n".join(lines)


# Pre-computed objects reused on the homepage & reports
FLAGGED_ROWS = compute_flagged_rows(df)
DATA_SCHEMA_HINTS = analyze_structure_hints(df)


# ----------------------------
# Filters
# ----------------------------
left, right = st.columns([1,3])
with left:
    st.subheader("Filters")
    states = sorted(df["state"].unique().tolist())
    state_sel = st.multiselect("Select State(s)", states, default=states[:1])
    dfx = df[df["state"].isin(state_sel)] if state_sel else df.copy()
    counties = sorted(dfx["county"].unique().tolist())
    county_sel = st.multiselect("Select County(ies)", counties)
    if county_sel: dfx = dfx[dfx["county"].isin(county_sel)]
    years = sorted(dfx["year"].unique().tolist())
    if years:
        y_min, y_max = int(min(years)), int(max(years))
        if y_min != y_max:
            yr_from, yr_to = st.slider("Year range", y_min, y_max, (y_min, y_max))
            dfx = dfx[(dfx["year"]>=yr_from)&(dfx["year"]<=yr_to)]
        else:
            st.caption(f"Year: {y_min}")

# ----------------------------
# Tabs
# ----------------------------
tab_overview, tab_trends, tab_priority, tab_reports, tab_resources, tab_actions, tab_scanner, tab_map = st.tabs(
    [
        "🏠 Overview",
        "📈 Trends",
        "🎯 Priority",
        "📝 Reports",
        "🌍 Resources",
        "🤝 Community Actions",
        "🔍 Scanner & Upload",
        "🗺️ Map",
    ]
)

# Overview
with tab_overview:
    # --- Big visual upload/status card ---
    st.subheader("Welcome to VitalView 1.0")

    st.markdown(
        """
        <div style="
            border-radius: 12px;
            padding: 16px;
            background: linear-gradient(90deg,#0A74DA11,#00E3A822);
            border: 1px solid #0A74DA33;
            margin-bottom: 14px;">
            <span style="font-weight:600;">Step 1 — Add your data.</span><br>
            • Drag & drop a <b>CSV, Excel, or JSON</b> file into the uploader in the left sidebar<br>
            • Or turn on <b>Demo Mode</b> in the sidebar to explore sample data for Cook, Lake, and Will Counties<br><br>
            <span style="font-size:0.9em;opacity:0.85;">
            VitalView automatically checks your file for required columns, missing values, and basic issues.
            </span>
        </div>
        """,
        unsafe_allow_html=True
    )

    # --- Data Snapshot ---
    st.subheader("Data Snapshot")

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Rows loaded", f"{DATA_SUMMARY['rows']:,}")

    yr_min, yr_max = DATA_SUMMARY["years"]
    if yr_min and yr_max:
        c2.metric("Year range", f"{yr_min}–{yr_max}")
    else:
        c2.metric("Year range", "—")

    c3.metric("Counties", f"{DATA_SUMMARY['n_counties']:,}")
    c4.metric("Indicators", f"{DATA_SUMMARY['n_indicators']:,}")

    st.caption(f"Total missing values detected: {DATA_SUMMARY['missing_values']:,}")

    st.divider()

    # --- Data Quality Check / Cleaning Suggestions ---
    st.subheader("Data Quality Check")

    if not DATA_ISSUES:
        st.success("✅ No major data issues detected. You’re ready to explore trends, priorities, and maps.")
    else:
        st.markdown("VitalView found some things you may want to clean before using this data in a grant or report:")
        for issue in DATA_ISSUES[:8]:
            st.warning("• " + issue)

        if len(DATA_ISSUES) > 8:
            st.info(f"...and {len(DATA_ISSUES) - 8} more potential issues. Consider reviewing those rows in your source file.")

    # --- Flagged Rows Preview ---
    st.subheader("Flagged Rows Preview")

    if FLAGGED_ROWS is None or FLAGGED_ROWS.empty:
        st.info("No specific rows flagged. That’s a good sign — or your file is very clean.")
    else:
        st.caption("Sample of rows with missing, negative, duplicate, or otherwise flagged values.")
        st.dataframe(FLAGGED_ROWS.head(50), use_container_width=True)

    st.divider()

    # --- Variable Finder / Schema Hints ---
    st.subheader("Variable Finder & Schema Hints")

    if DATA_SCHEMA_HINTS:
        for h in DATA_SCHEMA_HINTS:
            st.write("• " + h)
    else:
        st.info("No schema hints available yet. Upload a dataset or enable Demo Mode.")

    st.divider()

    # --- Download cleaned version (simple demo cleaner) ---
    st.subheader("Download Cleaned Data (Demo)")

    def _clean_for_export(df_clean: pd.DataFrame) -> pd.DataFrame:
        if df_clean is None or df_clean.empty:
            return pd.DataFrame()
        work = df_clean.copy()
        # Drop duplicate rows
        work = work.drop_duplicates()
        # Drop rows with missing year or value
        if "year" in work.columns:
            work = work[work["year"].notna()]
        if "value" in work.columns:
            work = work[work["value"].notna()]
        # Drop negative values for these common indicators
        if "indicator" in work.columns and "value" in work.columns:
            neg_mask = (work["value"] < 0)
            work = work[~neg_mask]
        return work

    CLEANED_EXPORT = _clean_for_export(df)

    if CLEANED_EXPORT is None or CLEANED_EXPORT.empty:
        st.info("No cleaned data available to download yet.")
    else:
        st.caption("This cleaned file removes duplicate rows, missing year/value rows, and negative values in common indicators.")
        if 'safe_csv_bytes' in globals():
            st.download_button(
                "⬇️ Download Cleaned Data (CSV)",
                data=safe_csv_bytes(CLEANED_EXPORT),
                file_name="vitalview_cleaned_data.csv",
                mime="text/csv",
                key="download_cleaned_csv"
            )
        else:
            st.warning("`safe_csv_bytes` is not available. You can still export using df.to_csv() directly in a future update.")

    st.divider()
    st.markdown(
        """
        **Next steps**

        - Go to the **📈 Trends** tab to see indicator trends over time  
        - Use **🎯 Priority** to compute equity-weighted scores and export priority lists  
        - Open **🗺️ Map** to see where needs are most concentrated across states  
        - Use **📝 Reports** and the AI Grant Writer to generate narrative language for proposals
        """
    )

# Trends
with tab_trends:
    st.subheader("Trends & Comparisons")
    indicators = sorted(dfx["indicator"].dropna().unique().tolist()) if not dfx.empty else []
    ind_sel = st.selectbox("Indicator", indicators if indicators else ["(none)"])
    dfi = dfx[dfx["indicator"]==ind_sel] if ind_sel!="(none)" else pd.DataFrame()
    if dfi.empty:
        st.info("No rows for this indicator with current filters.")
    else:
        st.line_chart(dfi.sort_values("year").set_index("year")["value"])
        st.caption(f"{len(dfi):,} rows after filters")

# Priority (equity-weighted)
def compute_priority_df(pivot: pd.DataFrame, weights: dict) -> pd.DataFrame:
    if pivot is None or pivot.empty: return pd.DataFrame()
    z = pivot.apply(zscore, axis=0)
    score = 0; used=[]
    for lbl, w in weights.items():
        col = next((c for c in z.columns if c.lower().startswith(lbl.lower())), None)
        if col is not None:
            score = score + w * z[col]; used.append(col)
    out = z.copy(); out["E_Score"] = score; out["__used__"]=", ".join(used) if used else "(none)"
    return out.reset_index().sort_values("E_Score", ascending=False)

with tab_priority:
    st.subheader("Equity-Weighted Priority Scoring")
    if dfx.empty:
        st.info("Upload data or enable Demo Mode.")
    else:
        latest = int(dfx["year"].max())
        df_latest = dfx[dfx["year"]==latest]
        pivot = derive_pivot(df_latest)

        # auto sliders for found indicators
        weights = {}
        for ind in sorted(pivot.columns.tolist()):
            label = ind.split("(")[0].strip()
            default = 1.0 if "Food Desert" in ind or "PM2.5" in ind else 0.8
            weights[ind] = st.slider(f"{label}", 0.0, 2.0, float(default), 0.1, key=f"w_{ind}")

        priority_df = compute_priority_df(pivot, weights) if not pivot.empty else pd.DataFrame()
if not priority_df.empty:
    st.dataframe(priority_df.head(15), use_container_width=True)
    if FEATURES.get("exports", False):
        # CSV export
        st.download_button(
            "⬇️ Download Priority (CSV)",
            data=safe_csv_bytes(priority_df),
            file_name="priority_list.csv",
            mime="text/csv",
            key="priority_csv_dl"
        )
# ---- SAFE EXCEL EXPORT ----
excel_bytes = to_excel_bytes(priority_df)

if excel_bytes:
    st.download_button(
        "⬇️ Download Priority (Excel)",
        data=excel_bytes,
        file_name="priority_list.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="priority_xlsx"
    )
else:
    st.info("Excel export unavailable — install XlsxWriter (`pip install XlsxWriter`) to enable it.")

# Reports (narrative + PDF)
with tab_reports:
    st.subheader("📝 Grant / Board Narrative")

    if "priority_df" in locals() and isinstance(priority_df, pd.DataFrame) and not priority_df.empty:
        latest_year = int(dfx["year"].max()) if ("dfx" in locals() and not dfx.empty and "year" in dfx.columns) else ""
        top3 = priority_df.head(3)
        region = ", ".join(state_sel) if 'state_sel' in locals() and state_sel else "the selected region"
        bullets = (
            ", ".join([f"{r.county} (score {r.E_Score:.2f})" for _, r in top3.iterrows()])
            if not top3.empty else "priority areas identified"
        )

        nar = (
            (f"In {latest_year}, " if latest_year else "In this analysis, ")
            + f"VitalView’s equity-weighted scoring for {region} highlights top-need areas: {bullets}. "
            + "Key drivers include food access, air quality, insurance coverage, mobility barriers, and lifestyle risks. "
            + "These insights support targeted outreach, program design, and funding allocation with measurable objectives."
        )

        st.text(nar)

        # ---- Save to history ----
        label = f"Narrative for {region} ({latest_year})" if latest_year else "Narrative (no year)"
        save_btn = st.button("💾 Save this narrative to history")
        if save_btn:
            save_narrative_to_history(nar, label=label)
            st.success("Saved to narrative history in this session.")

        # ---- Downloads (if your FEATURES dict allows it) ----
        if "FEATURES" in locals() and FEATURES.get("exports", False):
            st.download_button(
                "⬇️ Download Narrative (TXT)",
                data=nar.encode("utf-8"),
                file_name=f"VitalView_Narrative_{latest_year or 'latest'}.txt",
                mime="text/plain",
                key="download_main_narrative_txt"
            )
        else:
            st.info("Narrative download is a Pro feature. Upgrade to export.")

    else:
        st.info("Generate your priority table to create a narrative.")

    # ---- History panel ----
    st.markdown("---")
    st.markdown("### 📚 Narrative History (this session)")

    if st.session_state.narrative_history:
        for i, entry in enumerate(reversed(st.session_state.narrative_history), start=1):
            with st.expander(f"{i}. {entry['label']}"):
                st.text(entry["text"])
    else:
        st.caption("No narratives saved yet. Generate and save one above.")
# ----------------------------
# U.S. Map (State-level choropleth by equity score)
# ----------------------------
with tab_map:
    st.header("🗺️ VitalView Map")

    source_choice = st.radio(
        "Choose data source for the map:",
        ["Built-in VitalView data", "Uploaded dataset (from Scanner)"],
        key="map_source_choice",
        horizontal=True,
    )

    if source_choice == "Built-in VitalView data":
        st.markdown("Using **VitalView's built-in datasets** for the map.")
        # 👉 Put your existing built-in map rendering code here
        # Example:
        # render_vitalview_default_map()

    else:
        st.markdown("Using **the latest uploaded dataset from the Scanner**.")

        if "scanner_df" not in st.session_state:
            st.warning("No uploaded dataset is available yet. Go to the Scanner tab and upload a file first.")
        else:
            df_scan = st.session_state["scanner_df"]
            location_col = st.session_state.get("scanner_location_col_value", None)
            metric_col = st.session_state.get("scanner_metric_col_value", None)


            if location_col is None or metric_col is None:
                st.warning("Map configuration incomplete. Please re-run the Scanner configuration.")
            else:
                st.markdown(f"- Location field: **{location_col}**")
                st.markdown(f"- Risk metric: **{metric_col}**")

                st.markdown("#### Aggregated risk by location")

                if "risk_score" not in df_scan.columns:
                    st.warning("No 'risk_score' column found. Re-run the Scanner to compute risk.")
                else:
                    df_loc = (
                        df_scan.groupby(location_col, as_index=False)
                        .agg(
                            avg_risk_score=("risk_score", "mean"),
                            max_risk_score=("risk_score", "max"),
                            count_rows=("risk_score", "count"),
                            most_common_level=("risk_level", lambda x: x.mode().iat[0] if not x.mode().empty else None),
                        )
                    )

                    df_loc = df_loc.sort_values("avg_risk_score", ascending=False)

                    st.dataframe(df_loc.head(50))

                    st.markdown("#### Risk profile by location (bar view)")

                    try:
                        import altair as alt

                        chart = (
                            alt.Chart(df_loc.head(30))
                            .mark_bar()
                            .encode(
                                x=alt.X(location_col, sort="-y", title="Location"),
                                y=alt.Y("avg_risk_score", title="Average risk score"),
                                tooltip=[location_col, "avg_risk_score", "max_risk_score", "count_rows", "most_common_level"],
                            )
                            .properties(height=400)
                        )
                        st.altair_chart(chart, use_container_width=True)
                    except Exception:
                        st.caption("Altair not available — table view only.")


# ---------- Scanner & Upload Tab ----------
# ---------- Scanner & Upload Tab ----------
with tab_scanner:
    st.subheader("🔍 Community Scanner")

    # ============================
    # 1) Scanner on existing in-app data (priority_df)
    # ============================
    try:
        if "priority_df" not in globals():
            st.info(
                "No aggregated dataset (e.g., priority_df) found in memory. "
                "Once your priority table is created, it will appear here for scanning."
            )
        else:
            df = priority_df.copy()

            # Only numeric columns can be used as risk metrics
            num_cols = df.select_dtypes(include="number").columns.tolist()
            if not num_cols:
                st.warning("No numeric columns found in the dataset to compute risk. Add at least one numeric metric.")
            else:
                st.caption(
                    "Choose which metric to use for risk scoring "
                    "(e.g., overall score, hospitalization rate, etc.)."
                )
                metric_col = st.selectbox(
                    "Risk metric column",
                    num_cols,
                    key="scanner_metric_existing",
                )

                # Try to pick a label column (county, region, etc.)
                label_candidates = [c for c in df.columns if c not in num_cols]
                label_col = st.selectbox(
                    "Location label column (for display)",
                    label_candidates if label_candidates else [None],
                    index=0,
                    key="scanner_label_existing",
                )

                risk_df = classify_risk_from_series(df[metric_col])
                df["risk_value"] = risk_df["value"]
                df["risk_score"] = risk_df["score"]
                df["risk_level"] = risk_df["risk_level"]

                st.markdown("#### Risk level summary")
                summary = (
                    df["risk_level"]
                    .value_counts(dropna=False)
                    .rename_axis("risk_level")
                    .reset_index(name="count")
                )
                st.dataframe(summary)

                st.markdown("#### Highest-risk locations")
                sorted_df = df.sort_values("risk_score", ascending=False)

                display_cols = []
                if label_col:
                    display_cols.append(label_col)
                display_cols.extend([metric_col, "risk_level", "risk_score"])

                st.dataframe(sorted_df[display_cols].head(15))

    except Exception as e:
        st.error(f"Something went wrong in the existing-data scanner: {e}")

    # ============================
    # 2) Scanner on uploaded user data
    # ============================
    st.markdown("### 📁 Upload and scan your own dataset")

    uploaded_file = st.file_uploader(
        "Upload a CSV or Excel file",
        type=["csv", "xlsx"],
        key="scanner_uploader",
    )

    if uploaded_file is not None:
        # Read file safely
        file_name = uploaded_file.name.lower()
        if file_name.endswith(".csv"):
            user_df = pd.read_csv(uploaded_file)
        else:
            user_df = pd.read_excel(uploaded_file)

        st.markdown("#### Preview of uploaded data")
        st.dataframe(user_df.head(10))

        cols = user_df.columns.tolist()
        if not cols:
            st.warning("The uploaded file has no columns. Please check the file.")
        else:
            st.markdown("#### Configure columns for scanning")

            # Location column (zip, county, site name, etc.)
            location_col = st.selectbox(
                "Location column (e.g., ZIP, county, site name)",
                cols,
                key="scanner_location_col",
            )

            # Numeric column to treat as risk metric
            num_cols_user = user_df.select_dtypes(include="number").columns.tolist()
            if not num_cols_user:
                st.warning("No numeric columns found in this file. Add at least one numeric column to scan risk.")
            else:
                metric_col_user = st.selectbox(
                    "Numeric column for risk scoring (e.g., case count, score, visits)",
                    num_cols_user,
                    key="scanner_metric_col",
                )

                # Optional date/year column (used for trend logic)
                date_candidates = [c for c in cols if "date" in c.lower() or "year" in c.lower()]
                date_col = st.selectbox(
                    "Optional date/year column (for trend analysis)",
                    ["(none)"] + date_candidates,
                    key="scanner_date_col",
                )
                if date_col == "(none)":
                    date_col = None

                # --- Risk classification ---
                risk_df_user = classify_risk_from_series(user_df[metric_col_user])
                user_df["risk_value"] = risk_df_user["value"]
                user_df["risk_score"] = risk_df_user["score"]
                user_df["risk_level"] = risk_df_user["risk_level"]

                # --- Quick summary cards ---
                st.markdown("#### Quick summary")
                total_rows = len(user_df)
                unique_locations = user_df[location_col].nunique()
                high_crit_count = user_df[user_df["risk_level"].isin(["High", "Critical"])][location_col].nunique()

                c1, c2, c3 = st.columns(3)
                with c1:
                    st.metric("Rows in file", f"{total_rows:,}")
                with c2:
                    st.metric("Unique locations", f"{unique_locations:,}")
                with c3:
                    st.metric("High/Critical locations", f"{high_crit_count:,}")

                # --- Highest-risk locations table ---
                st.markdown("#### Highest-risk locations in this file")
                sorted_user = user_df.sort_values("risk_score", ascending=False)

                show_cols = [location_col, metric_col_user, "risk_level", "risk_score"]
                if date_col:
                    show_cols.insert(1, date_col)

                st.dataframe(sorted_user[show_cols].head(10))

                # --- Risk distribution in uploaded data ---
                st.markdown("#### Risk distribution in uploaded data")
                user_summary = (
                    user_df["risk_level"]
                    .value_counts(dropna=False)
                    .rename_axis("risk_level")
                    .reset_index(name="count")
                )
                st.dataframe(user_summary)

                # Simple bar chart for uploaded risk levels
                chart2_data = user_summary[user_summary["risk_level"].isin(["Low", "Moderate", "High", "Critical"])]
                if not chart2_data.empty:
                    chart2 = alt.Chart(chart2_data).mark_bar().encode(
                        x="risk_level:N",
                        y="count:Q",
                        tooltip=["risk_level", "count"],
                    )
                    st.altair_chart(chart2, use_container_width=True)

                # --- 📈 Trend & Simple Forecast (beta) ---
                st.markdown("#### 📈 Trend over time (beta)")

                if date_col is None:
                    st.info("Select a date/year column above to unlock time trend analysis.")
                else:
                    slope, last_val, next_forecast, classification = simple_trend_forecast(
                        user_df,
                        time_col=date_col,
                        value_col=metric_col_user,
                    )

                    if slope is None:
                        st.info("Not enough data to compute a trend — need at least 2 distinct time points.")
                    else:
                        c1, c2 = st.columns(2)
                        with c1:
                            st.metric("Last observed value", f"{last_val:,.2f}")
                        with c2:
                            st.metric("Forecast next period", f"{next_forecast:,.2f}")

                        st.success(f"**Trend classification:** {classification}")

                        # Line chart over time
                        try:
                            df_trend = user_df[[date_col, metric_col_user]].dropna().copy()
                            df_trend = df_trend.sort_values(date_col)

                            if not np.issubdtype(df_trend[date_col].dtype, np.datetime64):
                                try:
                                    df_trend[date_col] = pd.to_datetime(df_trend[date_col])
                                except Exception:
                                    pass

                            st.line_chart(
                                df_trend.set_index(date_col)[metric_col_user],
                                height=250,
                            )
                        except Exception:
                            st.caption("Line chart unavailable for this dataset, but the trend summary is still valid.")

                # --- 📝 Narrative Summary (auto-generated) ---
                st.markdown("#### 📝 Narrative Summary (auto-generated)")

                narrative = generate_dataset_narrative(
                    user_df,
                    location_col=location_col,
                    metric_col=metric_col_user,
                    date_col=date_col,
                )

                st.markdown(narrative)

                # --- 🔗 Make this dataset available to the Map tab ---
                st.session_state["scanner_df"] = user_df.copy()
                st.session_state["scanner_location_col_value"] = location_col
                st.session_state["scanner_metric_col_value"] = metric_col_user
                st.session_state["scanner_date_col_value"] = date_col

                st.info("✅ This uploaded dataset is now available on the Map tab for risk shading.")



# ---------- Map Tab ----------
with tab_map:
    st.header("🗺️ VitalView Map")

    source_choice = st.radio(
        "Choose data source for the map:",
        ["Built-in VitalView data", "Uploaded dataset (from Scanner)"],
        key="map_source_choice_main",
        horizontal=True,
    )

    # ======================
    # Built-in map branch
    # ======================
    if source_choice == "Built-in VitalView data":
        st.markdown("Using **VitalView's built-in datasets** for the map.")
        # 👉 Put your existing built-in map rendering code here
        # Example:
        # render_vitalview_default_map()

    # ======================
    # Uploaded dataset branch
    # ======================
    else:
        st.markdown("Using **the latest uploaded dataset from the Scanner**.")

        if "scanner_df" not in st.session_state:
            st.warning("No uploaded dataset is available yet. Go to the Scanner tab and upload a file first.")
        else:
            df_scan = st.session_state["scanner_df"]
            location_col = st.session_state.get("scanner_location_col_value", None)
            metric_col = st.session_state.get("scanner_metric_col_value", None)
            date_col = st.session_state.get("scanner_date_col_value", None)

            if location_col is None or metric_col is None:
                st.warning("Map configuration incomplete. Please re-run the Scanner configuration.")
            else:
                st.markdown(f"- Location field: **{location_col}**")
                st.markdown(f"- Risk metric: **{metric_col}**")
                if date_col:
                    st.markdown(f"- Time field: **{date_col}**")

                if "risk_score" not in df_scan.columns:
                    st.warning("No 'risk_score' column found. Re-run the Scanner to compute risk.")
                else:
                    # ==========================
                    # Aggregate risk by location
                    # ==========================
                    df_loc = (
                        df_scan.groupby(location_col, as_index=False)
                        .agg(
                            avg_risk_score=("risk_score", "mean"),
                            max_risk_score=("risk_score", "max"),
                            count_rows=("risk_score", "count"),
                            most_common_level=("risk_level", lambda x: x.mode().iat[0] if not x.mode().empty else None),
                        )
                    )
                    df_loc = df_loc.sort_values("avg_risk_score", ascending=False)

                    # --- Snapshot summary cards ---
                    st.markdown("### Snapshot summary")

                    n_locs = len(df_loc)
                    avg_of_avgs = df_loc["avg_risk_score"].mean() if not df_loc.empty else 0.0

                    # highest and lowest risk locations
                    top_loc_name = df_loc.iloc[0][location_col] if n_locs > 0 else "N/A"
                    top_loc_score = df_loc.iloc[0]["avg_risk_score"] if n_locs > 0 else 0.0

                    bottom_loc_name = df_loc.iloc[-1][location_col] if n_locs > 0 else "N/A"
                    bottom_loc_score = df_loc.iloc[-1]["avg_risk_score"] if n_locs > 0 else 0.0

                    # simple disparity ratio
                    disparity_ratio = None
                    try:
                        sorted_vals = df_loc["avg_risk_score"].dropna().sort_values()
                        if len(sorted_vals) >= 10:
                            k = max(1, len(sorted_vals) // 10)
                            bottom_avg = sorted_vals.head(k).mean()
                            top_avg = sorted_vals.tail(k).mean()
                            if bottom_avg > 0:
                                disparity_ratio = top_avg / bottom_avg
                    except Exception:
                        disparity_ratio = None

                    c1, c2, c3 = st.columns(3)
                    with c1:
                        st.metric("Locations mapped", f"{n_locs:,}")
                    with c2:
                        st.metric("Top-risk area", f"{top_loc_name} ({top_loc_score:.1f})" if n_locs > 0 else "N/A")
                    with c3:
                        if disparity_ratio:
                            st.metric("Inequity ratio", f"{disparity_ratio:.1f}×")
                        else:
                            st.metric("Avg risk score", f"{avg_of_avgs:.1f}")

                    # --- Table (inside expander for mobile) ---
                    with st.expander("📊 Aggregated risk by location (table)", expanded=True):
                        st.dataframe(df_loc.head(50), height=320)

                    # --- Bar "heat" view ---
                    with st.expander("📈 Risk profile by location (bar view)", expanded=False):
                        try:
                            chart = (
                                alt.Chart(df_loc.head(30))
                                .mark_bar()
                                .encode(
                                    x=alt.X(location_col, sort="-y", title="Location"),
                                    y=alt.Y("avg_risk_score", title="Average risk score"),
                                    tooltip=[
                                        location_col,
                                        "avg_risk_score",
                                        "max_risk_score",
                                        "count_rows",
                                        "most_common_level",
                                    ],
                                )
                                .properties(height=400)
                            )
                            st.altair_chart(chart, use_container_width=True)
                        except Exception:
                            st.caption("Altair not available — showing table view only.")


                    # ==========================
                    # County choropleth (FIPS)
                    # ==========================
                    with st.expander("🧭 County risk map (FIPS-based choropleth)", expanded=False):
                        # Try to find a county FIPS column
                        fips_like = None
                        if "fips" in location_col.lower():
                            fips_like = location_col
                        else:
                            fips_candidates = [c for c in df_scan.columns if "fips" in c.lower()]
                            if fips_candidates:
                                fips_like = fips_candidates[0]

                        if fips_like is None:
                            st.info(
                                "To use the county choropleth, include a county FIPS column "
                                "(e.g., 'county_fips') in your uploaded dataset."
                            )
                        else:
                            df_map = df_scan.copy()
                            df_map["fips"] = df_map[fips_like].astype(str).str.zfill(5)

                            map_agg = (
                                df_map.groupby("fips", as_index=False)
                                .agg(avg_risk_score=("risk_score", "mean"))
                            )

                            try:
                                county_geojson = load_county_geojson()

                                fig = px.choropleth(
                                    map_agg,
                                    geojson=county_geojson,
                                    locations="fips",
                                    color="avg_risk_score",
                                    color_continuous_scale="Reds",
                                    featureidkey="properties.GEOID",
                                    scope="usa",
                                    labels={"avg_risk_score": "Avg risk"},
                                )
                                fig.update_geos(fitbounds="locations", visible=False)
                                fig.update_layout(
                                    margin={"r": 0, "t": 0, "l": 0, "b": 0},
                                    coloraxis_colorbar={"title": "Avg risk"},
                                )
                                st.plotly_chart(fig, use_container_width=True)
                            except Exception as e:
                                st.error(f"Unable to render county choropleth: {e}")
                                st.caption(
                                    "Make sure COUNTY_GEOJSON_PATH points to a valid US counties GeoJSON "
                                    "with a 'GEOID' property (matching county FIPS)."
                                )

                    # ==========================
                    # Trend cards for top locations
                    # ==========================
                    with st.expander("📉 Trend cards for top locations (beta)", expanded=False):
                        if date_col and date_col in df_scan.columns:
                            top_locations = df_loc.head(6)[location_col].astype(str).tolist()

                            for loc in top_locations:
                                sub = df_scan[df_scan[location_col].astype(str) == str(loc)]
                                slope, last_val, next_forecast, classification = simple_trend_forecast(
                                    sub,
                                    time_col=date_col,
                                    value_col=metric_col,
                                )

                                with st.container(border=True):
                                    st.markdown(f"**{loc}**")
                                    if slope is None:
                                        st.caption("Not enough time points to compute a trend.")
                                    else:
                                        c1, c2 = st.columns(2)
                                        with c1:
                                            st.metric("Last value", f"{last_val:,.2f}")
                                        with c2:
                                            st.metric("Forecast next period", f"{next_forecast:,.2f}")
                                        st.write(classification)
                        else:
                            st.caption(
                                "No time field is configured for this dataset. "
                                "Select a date/year column in the Scanner to enable trend cards."
                            )

                    # ==========================
                    # Grant-ready narrative
                    # ==========================
                    with st.expander("📝 Grant-ready narrative & export", expanded=True):
                        try:
                            advanced_narrative = generate_advanced_narrative(
                                df_scan,
                                df_loc=df_loc,
                                location_col=location_col,
                                metric_col=metric_col,
                                date_col=date_col,
                            )
                            st.markdown(advanced_narrative)

                            # Build a plain-text version for copying / PDFs
                            report_text_lines = [
                                "VitalView Grant-Ready Report",
                                "",
                                "Data source: Uploaded scanner dataset",
                                "",
                                advanced_narrative.replace("**", ""),  # strip markdown bold for plain text
                                "",
                                "Top high-risk locations:",
                            ]

                            for _, row in df_loc.head(10).iterrows():
                                loc_name = str(row[location_col])
                                avg_risk = row["avg_risk_score"]
                                level = row["most_common_level"]
                                count_rows = int(row["count_rows"])
                                report_text_lines.append(
                                    f"- {loc_name}: avg risk {avg_risk:.2f}, most common level {level}, n={count_rows}"
                                )

                            report_text = "\n".join(report_text_lines)

                            st.markdown("##### Copy-ready text")
                            st.text_area(
                                "You can copy-paste this into a grant, slide, or email:",
                                value=report_text,
                                height=220,
                            )

                        except Exception as e:
                            st.error(f"Could not generate advanced narrative: {e}")
                            st.caption("Check that generate_advanced_narrative is defined and working.")


                # --- 🔗 Make this dataset available to the Map tab ---
                st.session_state["scanner_df"] = user_df.copy()
                st.session_state["scanner_location_col_value"] = location_col
                st.session_state["scanner_metric_col_value"] = metric_col_user
                st.session_state["scanner_date_col_value"] = date_col

                st.info("✅ This uploaded dataset is now available on the Map tab for risk shading.")

                # --- 📝 Narrative Summary (auto-generated) ---
                st.markdown("#### 📝 Narrative Summary (auto-generated)")

                narrative = generate_dataset_narrative(
                    user_df,
                    location_col=location_col,
                    metric_col=metric_col_user,
                    date_col=date_col,
                )

                st.markdown(narrative)

                # === 🔗 Make this dataset available to the Map tab ===========
                st.session_state["scanner_df"] = user_df.copy()
                st.session_state["scanner_location_col_value"] = location_col
                st.session_state["scanner_metric_col_value"] = metric_col_user
                st.session_state["scanner_date_col_value"] = date_col

                st.info("✅ This uploaded dataset is now available on the Map tab for risk shading.")

                # Optional: bar chart for uploaded risk distribution
                chart2_data = user_summary[user_summary["risk_level"].isin(["Low", "Moderate", "High", "Critical"])]
                if not chart2_data.empty:
                    chart2 = alt.Chart(chart2_data).mark_bar().encode(
                        x="risk_level:N",
                        y="count:Q",
                        tooltip=["risk_level", "count"],
                    )
                    st.altair_chart(chart2, use_container_width=True)

            
                # Optional: export the scanned data
                st.markdown("#### Download scanned results")
                if "to_excel_bytes" in globals():
                    scanned_bytes = to_excel_bytes(user_df)
                    st.download_button(
                        label="⬇️ Download full scanned dataset (Excel)",
                        data=scanned_bytes,
                        file_name="vitalview_scanned_data.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                else:
                    st.info("Excel export helper (to_excel_bytes) not found. You can hook it up later.")


# =========================
# 🧠 AI Grant Writer (Data-Aware Draft) + 1-Click Polisher
# =========================
st.divider()
st.subheader("🧠 AI Grant Writer (Data-Aware Draft)")

# tiny helper to make quick trend blurbs
def _trend_blurbs(df_scope: pd.DataFrame) -> list:
    blurbs = []
    if df_scope is None or df_scope.empty: 
        return blurbs
    years_sorted = sorted(pd.to_numeric(df_scope["year"], errors="coerce").dropna().unique().tolist())
    slice_years = years_sorted[-3:] if len(years_sorted) >= 3 else years_sorted
    d3 = df_scope[df_scope["year"].isin(slice_years)].copy()
    for ind, sub in d3.groupby("indicator"):
        try:
            sub = sub.groupby("year", as_index=False)["value"].mean().sort_values("year")
            if len(sub) >= 2:
                delta = float(sub["value"].iloc[-1]) - float(sub["value"].iloc[0])
                dirw = "increased" if delta > 0 else ("decreased" if delta < 0 else "held steady")
                blurbs.append(f"{ind} {dirw} by {abs(delta):.1f} over {len(sub)} year(s).")
        except Exception:
            pass
    return blurbs[:6]

with st.form("ai_grant_writer_form"):
    program_name = st.text_input("Program/Initiative Name", value="VitalView Community Health Initiative")
    target_pop   = st.text_input("Target Population", value="Low-income residents in identified priority counties")
    timeframe    = st.text_input("Timeframe", value="12 months")
    geog_scope   = st.text_input("Geographic focus (optional)", value="")
    focus_domains = st.multiselect(
        "Focus Domains",
        ["Food Access", "Environmental Health", "Healthcare Access", "Housing & Transportation", "Education & Outreach", "Behavioral Health"],
        default=["Food Access","Healthcare Access","Housing & Transportation"]
    )
    outcomes_txt = st.text_area("SMART Outcomes (one per line)", value="Increase SNAP enrollment by 10%\nLaunch weekly mobile market in 2 neighborhoods\nEnroll 100 residents in lifestyle coaching")
    include_stories = st.checkbox("Include recent Community Actions (stories)", value=True)
    tone = st.selectbox("Tone", ["Neutral professional", "Equity-forward", "Impact-focused"], index=1)
    build_ai = st.form_submit_button("🧠 Generate Draft")

draft = ""
if build_ai:
    try:
        # scope & latest
        df_scope = dfx.copy() if ('dfx' in locals() and not dfx.empty) else df.copy()
        latest_year = int(df_scope["year"].max()) if not df_scope.empty else None
        piv = derive_pivot(df_scope[df_scope["year"] == latest_year]) if latest_year else derive_pivot(df_scope)

        # weights fallback if none exist
        if 'weights' not in locals() or not weights:
            weights = {col: 1.0 for col in (piv.columns if not piv.empty else [])}

        pr_df = compute_priority_df(piv, weights) if not piv.empty else pd.DataFrame()
        top_list = ", ".join([f"{r.county} ({r.state})" for _, r in pr_df.head(3).iterrows()]) if not pr_df.empty else "priority areas identified"

        used_cols = []
        if "__used__" in pr_df.columns and not pr_df.empty and isinstance(pr_df["__used__"].iloc[0], str):
            used_cols = [c.strip() for c in pr_df["__used__"].iloc[0].split(",") if c.strip()]
        if not used_cols:
            used_cols = list(piv.columns)[:5] if not piv.empty else []
        drivers_text = ", ".join(used_cols) if used_cols else "multiple community determinants"

        trends = _trend_blurbs(df_scope)
        # (Optional) pull community actions from session storage
        story_lines = []
        if include_stories and "community_actions" in st.session_state and st.session_state.community_actions:
            for s in st.session_state.community_actions[-3:]:
                snippet = (s["story"][:220] + "…") if len(s["story"]) > 220 else s["story"]
                story_lines.append(f"- {s['location']}: {snippet}")
        if not story_lines:
            story_lines = ["- (No community stories submitted yet)"]

        outcomes_lines = [o.strip() for o in outcomes_txt.splitlines() if o.strip()]
        domains_text = ", ".join(focus_domains) if focus_domains else "core equity domains"

        if tone == "Neutral professional":
            tone_intro = "This proposal presents a practical, data-driven plan to improve community health outcomes."
        elif tone == "Impact-focused":
            tone_intro = "This initiative is designed to deliver measurable improvements where the need is greatest."
        else:  # Equity-forward
            tone_intro = "Grounded in equity, this proposal centers communities experiencing disproportionate barriers."

        draft = f"""
{program_name} — Grant Draft

Executive Summary
{tone_intro} Using VitalView’s equity-weighted analysis, we identified top-need areas: {top_list}.
We will deploy targeted interventions across {domains_text} with measurable outcomes over {timeframe}.

Statement of Need
VitalView synthesizes local indicators (e.g., {drivers_text}) to surface where resources can do the most good.
{'Geographic scope: ' + geog_scope if geog_scope else ''}

Recent Indicator Trends
{chr(10).join(['- ' + t for t in trends]) if trends else '- Insufficient trend data; baseline profiles available.'}

Community Voice
{chr(10).join(story_lines)}

Target Population
{target_pop}

Proposed Strategies
- Data-informed outreach and enrollment navigation
- Food access supports (mobile markets, produce prescription, grocer partnerships)
- Indoor activity & air-quality awareness where environmental burdens are higher
- Transportation-aware siting and voucher coordination
- Culturally relevant lifestyle coaching & education

Partnerships
- Local health department
- Community clinic
- Food bank
- Transit/municipal partners
(Add/replace with named partners as appropriate.)

SMART Outcomes
{chr(10).join(['- ' + o for o in outcomes_lines]) if outcomes_lines else '- Add SMART outcomes here'}

Implementation Timeline ({timeframe})
- Phase 1: Launch outreach; finalize partners; baseline metrics
- Phase 2: Program activation; midpoint evaluation; adjust targeting
- Phase 3: Scale to additional neighborhoods; deepen case management
- Phase 4: Summative evaluation; sustainability plan

Evaluation & Equity Monitoring
- Quarterly equity-weighted priority tracking
- Outcome indicators by ZIP/tract; transparent reporting to stakeholders
- Use of VitalView dashboard for shared accountability

Budget & Sustainability (outline)
- Personnel (navigators, coordinators)
- Program operations (markets, vouchers, comms)
- Data/evaluation (hosting, analytics, reporting)
- Sustainability via payer/city partnerships and philanthropy

Powered by VitalView — Community Health Dashboard (© {latest_year if latest_year else ''})
"""
        st.text(draft)

        # downloads (Pro feature)
        if FEATURES.get("exports", False):
            st.download_button(
                "⬇️ Download Draft (TXT)",
                data=draft.encode("utf-8"),
                file_name="VitalView_Grant_Draft.txt",
                mime="text/plain",
                key="download_ai_draft_txt"
            )
            pdf_ai = to_pdf_bytes(draft, title="VitalView — Grant Draft")
            if pdf_ai:
                st.download_button(
                    "⬇️ Download Draft (PDF)",
                    data=pdf_ai,
                    file_name="VitalView_Grant_Draft.pdf",
                    mime="application/pdf",
                    key="download_ai_draft_pdf"
                )
            else:
                st.info("Install ReportLab to enable PDF export:  \n`pip install reportlab`")
        else:
            st.info("Exports are a Pro feature. Upgrade in the sidebar to download.")
    except Exception as e:
        st.error(f"Grant Writer error: {e}")

# -------- 1-Click Polisher --------
st.subheader("🪄 Polish This Draft (1-Click Formatter)")

def _summarize_lines(text: str, max_chars: int = 1400) -> str:
    if not text: return ""
    t = " ".join(line.strip() for line in text.splitlines())
    return (t[:max_chars].rstrip() + "…") if len(t) > max_chars else t

def _to_bullets(text: str, max_lines: int = 14) -> str:
    out=[]
    for line in (text or "").splitlines():
        s=line.strip()
        if not s: continue
        if s.endswith(":"): out.append(f"- **{s[:-1]}**")
        elif not s.startswith("- "): out.append(f"- {s}")
        else: out.append(s)
        if len(out) >= max_lines:
            out.append("…"); break
    return "\n".join(out)

def _sectionize(text: str) -> dict:
    sections, current = {}, None
    for line in (text or "").splitlines():
        if line.strip() and not line.startswith(" "):
            if any(h in line for h in ["Executive Summary","Statement of Need","Recent Indicator Trends",
                                       "Community Voice","Target Population","Proposed Strategies",
                                       "Partnerships","SMART Outcomes","Implementation Timeline",
                                       "Evaluation & Equity Monitoring","Budget & Sustainability"]):
                current = line.strip(); sections[current] = []; continue
        if current: sections[current].append(line)
    return {k:"\n".join(v).strip() for k,v in sections.items()}

polish_mode = st.selectbox(
    "Audience / Style",
    ["Board-ready Executive Summary","Clinic/Implementation Summary","Funder Narrative (Concise)","Bulleted Talking Points"],
    index=0
)
polish_btn = st.button("✨ Polish Current Draft")

if polish_btn:
    if not draft:
        st.warning("Generate a draft above first, then polish it.")
    else:
        secs = _sectionize(draft)
        exsum = secs.get("Executive Summary","")
        need  = secs.get("Statement of Need","")
        strategies = secs.get("Proposed Strategies","")
        outcomes  = secs.get("SMART Outcomes","")
        timeline  = secs.get("Implementation Timeline","")
        evalmon   = secs.get("Evaluation & Equity Monitoring","")

        if polish_mode == "Board-ready Executive Summary":
            polished = f"""Executive Summary (Board-ready)

{_summarize_lines(exsum, 600)}

Key Drivers & Need
{_summarize_lines(need, 500)}

Planned Actions
{_to_bullets(strategies, 8)}

SMART Outcomes
{_to_bullets(outcomes, 6)}
"""
        elif polish_mode == "Clinic/Implementation Summary":
            polished = f"""Clinic / Implementation Summary

What We’ll Do (Action Steps)
{_to_bullets(strategies, 10)}

12-Month Timeline
{_to_bullets(timeline, 8)}

Evaluation & Reporting
{_summarize_lines(evalmon, 400)}
"""
        elif polish_mode == "Funder Narrative (Concise)":
            polished = f"""Funder Narrative (Concise)

Need & Equity Rationale
{_summarize_lines(need, 500)}

Approach
{_summarize_lines(strategies, 500)}

Measurable Outcomes
{_to_bullets(outcomes, 8)}
"""
        else:
            polished = f"""Talking Points

{_to_bullets(exsum, 6)}

Need
{_to_bullets(need, 6)}

Actions
{_to_bullets(strategies, 8)}

Outcomes
{_to_bullets(outcomes, 6)}
"""

        st.text(polished)
        if FEATURES.get("exports", False):
            st.download_button(
                "⬇️ Download Polished Draft (TXT)",
                data=polished.encode("utf-8"),
                file_name="VitalView_Polished_Draft.txt",
                mime="text/plain",
                key="download_polished_draft_txt"
            )
            pdf_polished = to_pdf_bytes(polished, title="VitalView — Polished Draft")
            if pdf_polished:
                st.download_button(
                    "⬇️ Download Polished Draft (PDF)",
                    data=pdf_polished,
                    file_name="VitalView_Polished_Draft.pdf",
                    mime="application/pdf",
                    key="download_polished_draft_pdf"
                )
            else:
                st.info("Install ReportLab to enable PDF export:  \n`pip install reportlab`")
        else:
            st.info("Exports are a Pro feature. Upgrade in the sidebar to download.")
# ---------- Resources Tab (Smart, Need-Based) ----------
# Local directory (uploaded CSV first, then built-in, then national)
st.markdown("### 📍 Local Programs (based on your State/County)")
# ---------- Helper: local resource lookup ----------
def local_resources(state: str, county: str) -> list:
    """
    Returns a list of tuples (section, label, url) for a given state/county.
    Pulls from UPLOADED_RESOURCES (if available) or built-in fallbacks.
    """
    results = []

    # 1️⃣ Try uploaded CSV resources
    if "UPLOADED_RESOURCES" in globals() and UPLOADED_RESOURCES:
        key_exact = (state.title(), county.title())
        key_state = (state.title(), "")
        if key_exact in UPLOADED_RESOURCES:
            results.extend(UPLOADED_RESOURCES[key_exact])
        elif key_state in UPLOADED_RESOURCES:
            results.extend(UPLOADED_RESOURCES[key_state])

    # 2️⃣ Built-in fallback examples (if CSV not found)
    if not results:
        if state.lower() == "illinois":
            if county.lower() == "cook":
                results = [
                    ("Food Access", "Greater Chicago Food Depository", "https://www.chicagosfoodbank.org/find-food/"),
                    ("Housing", "Chicago Housing Authority", "https://www.thecha.org"),
                    ("Healthcare", "Cook County Health Clinics", "https://cookcountyhealth.org/locations/"),
                    ("Mental Health", "NAMI Chicago Helpline", "https://www.namichicago.org/help"),
                ]
            elif county.lower() == "lake":
                results = [
                    ("Healthcare", "Lake County Health Department", "https://lakecountyil.gov/2318/Health-Department"),
                    ("Food Access", "Northern Illinois Food Bank", "https://solvehungertoday.org/get-help/"),
                ]
            elif county.lower() == "will":
                results = [
                    ("Housing", "Will County Center for Community Concerns", "https://wcccc.net/"),
                    ("Food Access", "Northern Illinois Food Bank — Will County", "https://solvehungertoday.org/get-help/"),
                ]
        else:
            results = [
                ("National", "FindHelp.org — National Directory", "https://www.findhelp.org/"),
                ("National", "211.org — Community Resources", "https://211.org"),
            ]

    return results
# --- Full list of Illinois counties for Resources tab ---
ILLINOIS_COUNTIES = [
    "Adams", "Alexander", "Bond", "Boone", "Brown", "Bureau",
    "Calhoun", "Carroll", "Cass", "Champaign", "Christian", "Clark",
    "Clay", "Clinton", "Coles", "Cook", "Crawford", "Cumberland",
    "DeKalb", "De Witt", "Douglas", "DuPage", "Edgar", "Edwards",
    "Effingham", "Fayette", "Ford", "Franklin", "Fulton", "Gallatin",
    "Greene", "Grundy", "Hamilton", "Hancock", "Hardin", "Henderson",
    "Henry", "Iroquois", "Jackson", "Jasper", "Jefferson", "Jersey",
    "Jo Daviess", "Johnson", "Kane", "Kankakee", "Kendall", "Knox",
    "LaSalle", "Lake", "Lawrence", "Lee", "Livingston", "Logan",
    "McDonough", "McHenry", "McLean", "Macon", "Macoupin", "Madison",
    "Marion", "Marshall", "Mason", "Massac", "Menard", "Mercer",
    "Monroe", "Montgomery", "Morgan", "Moultrie", "Ogle", "Peoria",
    "Perry", "Piatt", "Pike", "Pope", "Pulaski", "Putnam", "Randolph",
    "Richland", "Rock Island", "St. Clair", "Saline", "Sangamon",
    "Schuyler", "Scott", "Shelby", "Stark", "Stephenson", "Tazewell",
    "Union", "Vermilion", "Wabash", "Warren", "Washington", "Wayne",
    "White", "Whiteside", "Will", "Williamson", "Winnebago", "Woodford",
]

# ---------- Resources Tab (Smart, Need-Based) ----------
with tab_resources:
    st.subheader("🌍 Community Health Resources")

    # --- Emergency banner ---
    st.warning("If you or someone else is in immediate danger, call **911**. For mental health crises, call **988** (24/7).")

    # --- Define state/county safely ---
    def _first_or_none(x):
        if isinstance(x, list) and len(x) > 0:
            return x[0]
        if isinstance(x, str) and x.strip():
            return x
        return None

    sel_state = _first_or_none(globals().get("state_sel")) or "Illinois"
    sel_county = _first_or_none(globals().get("county_sel")) or ("Cook" if sel_state == "Illinois" else "")

    # If Illinois is selected, show full 102-county dropdown for this tab
    if sel_state == "Illinois":
        default_index = ILLINOIS_COUNTIES.index("Cook") if "Cook" in ILLINOIS_COUNTIES else 0
        if sel_county in ILLINOIS_COUNTIES:
            default_index = ILLINOIS_COUNTIES.index(sel_county)

        sel_county = st.selectbox(
            "Select Illinois county for resource matching",
            ILLINOIS_COUNTIES,
            index=default_index,
            key="il_resources_county_select",
        )

    st.caption(f"Location context: **{sel_county or '(county not set)'}**, **{sel_state}**")

    # --- Need picker + optional keywords ---
    colr1, colr2 = st.columns([1, 1])

    with colr1:
        need_sel = st.selectbox(
            "What do you need right now?",
            list(NEED_CATALOG.keys()),
            index=list(NEED_CATALOG.keys()).index("Food Access"),
            key=f"resources_need_{sel_state}_{sel_county}_v1"
        )

    with colr2:
        keyword = st.text_input(
            "Filter resources (optional)",
            "",
            key=f"resources_kw_{sel_state}_{sel_county}_v1"
        )

    st.markdown("### 🔗 Recommended resources")

    resources_to_show = []

    # --- Illinois-specific logic using ILLINOIS_RESOURCES ---
    if sel_state == "Illinois":
        need_map = ILLINOIS_RESOURCES.get(need_sel, {})

        # Try county-specific first
        county_resources = need_map.get(sel_county, [])

        # Fallback to "All Counties" if nothing specific yet
        fallback_resources = need_map.get("All Counties", [])

        # Our Illinois resources are stored as (label, url)
        resources_to_show = county_resources or fallback_resources

    else:
        # Fallback for other states using your older IL_RESOURCE_MAP pattern
        key_tuple = (sel_state, sel_county)
        resources_to_show = IL_RESOURCE_MAP.get(key_tuple, [])

    # --- Optional keyword filtering ---
    if keyword:
        kw_lower = keyword.lower()
        filtered = []
        for item in resources_to_show:
            # Handle both (label, url) and (need, label, url) formats
            label = item[0] if len(item) == 2 else item[1]
            if kw_lower in label.lower():
                filtered.append(item)
        resources_to_show = filtered

    # --- Render resources ---
    if resources_to_show:
        for item in resources_to_show:
            if len(item) == 3:
                # (need, label, url) style from IL_RESOURCE_MAP
                _, label, url = item
            else:
                # (label, url) style from ILLINOIS_RESOURCES
                label, url = item

            st.markdown(f"- [{label}]({url})")
    else:
        st.info("No mapped resources yet for this location and need. We’re still expanding the directory.")



    # --- Directory header ---
    st.markdown(f"### 🔎 {need_sel} — Trusted Directories")

    # Local directory (uploaded CSV first, then built-in, then national)
    st.markdown("### 📍 Local Programs (based on your State/County)")
    entries = local_resources(sel_state, sel_county)

    from collections import defaultdict
    groups = defaultdict(list)
    for item in entries:
        if len(item) == 3:
            section, label, url = item
        else:
            section, (label, url) = "Local", item
        groups[section].append((label, url))

    for section, items in groups.items():
        st.markdown(f"#### {section}")
        for label, url in items:
            st.markdown(f"- [{label}]({url})")

    # Active search launchers (211 + .gov/.org + state)
    st.markdown("### 🚀 Active Search")
    q_need = need_sel.strip()
    for label, url in need_search_links(q_need, sel_state, sel_county):
        st.markdown(f"- [{label}]({url})")

    st.info("Tip: adjust **State/County** filters to update local links. Use the keywords box to refine searches (e.g., 'utility shutoff', 'opioid', 'dental clinic').")
    st.markdown("---")
    st.markdown("### 🏳️‍🌈 Culturally-Specific & Identity-Based Nonprofits")

    st.caption(
        "These are national-level organizations you can pair with local VitalView data "
        "for partnerships, outreach, and grant collaborations."
    )

    identity_icons = {
        "Black / African-American": "✊🏾",
        "Latinx / Hispanic": "🌶️",
        "Asian American / Pacific Islander (AAPI)": "🌸",
        "LGBTQ+": "🏳️‍🌈",
        "Native / Indigenous": "🪶",
        "Immigrant / Refugee": "🧳",
    }
# --- Illinois county-level resources by NEED type ---


ILLINOIS_RESOURCES = {
    "Food Access": {
        "Cook": [
            ("Greater Chicago Food Depository", "https://www.chicagosfoodbank.org/"),
            ("Find Food – GCFD Pantry & Program Locator", "https://www.chicagosfoodbank.org/find-food/"),
            ("Love Fridge Chicago – Community Fridges", "https://www.thelovefridge.com/our-fridges"),
            ("Top Box Foods – Affordable Groceries", "https://www.topboxfoods.com/chicago"),
            ("Chicago Food Action Network – Community Food Resources", "https://www.chicagofoodpolicy.com/food-resources"),
        ],
        "All Counties": [
            ("Illinois DHS – SNAP & Food Assistance", "https://www.dhs.state.il.us/page.aspx?item=30357"),
            ("Feeding Illinois – Find a Local Food Bank", "https://www.feedingillinois.org/need-food/"),
            ("FindHelp.org – Illinois Food Resources", "https://www.findhelp.org/"),
        ],
    },

    "Mental Health": {
        "Cook": [
            ("Chicago Dept. of Public Health – Mental Health Clinics", "https://www.chicago.gov/city/en/depts/cdph/provdrs/mental_health.html"),
            ("Thresholds Chicago – Behavioral Health & Housing", "https://www.thresholds.org/"),
            ("NAMI Chicago – Support, Classes & Helpline", "https://www.namichicago.org/"),
            ("Erie Family Health Centers – Behavioral Health", "https://www.eriefamilyhealth.org/services/behavioral-health/"),
            ("Chicago Survivors – Family Support After Homicide", "https://chicagosurvivors.org/"),
        ],
        "All Counties": [
            ("988 Suicide & Crisis Lifeline", "https://988lifeline.org/"),
            ("Illinois Warm Line (Mental Health Support)", "https://www.dhs.state.il.us/page.aspx?item=139322"),
            ("NAMI Illinois – Find Local Affiliates", "https://namiillinois.org/support-and-education/local-support-and-education/"),
        ],
    },

    "Housing": {
        "Cook": [
            ("Housing Authority of Cook County", "https://thehacc.org/"),
            ("City of Chicago – Affordable Rental Housing", "https://www.chicago.gov/city/en/depts/doh/provdrs/affordable_housing.html"),
            ("Chicago Low-Income Housing Trust Fund", "https://www.clihousing.org/"),
            ("Catholic Charities of Chicago – Housing & Emergency Assistance", "https://www.catholiccharities.net/services/housing"),
            ("The Night Ministry – Street Outreach & Shelter", "https://www.thenightministry.org/"),
        ],
        "All Counties": [
            ("Illinois Housing Development Authority – Resource Hub", "https://www.ihda.org/about-ihda/resource-links/"),
            ("HUD Resource Locator (Illinois)", "https://resources.hud.gov/"),
        ],
    },
}


# ============================
# ILLINOIS RESOURCE DIRECTORY
# ============================

ILLINOIS_RESOURCES = {
    "Food Assistance": {
        "Cook County": [
            ("Greater Chicago Food Depository", "https://www.chicagosfoodbank.org/"),
            ("A Just Harvest – Rogers Park", "https://www.ajustharvest.org/"),
            ("Love Fridge Chicago (Multiple Neighborhoods)", "https://www.thelovefridge.com/"),
            ("Franciscan Outreach", "https://franciscanoutreach.org/"),
            ("Catholic Charities – Food Pantry Network", "https://www.catholiccharities.net/"),
            ("North Side Housing & Supportive Services Pantry", "https://www.northsidehousing.org/"),
            ("Pilsen Food Pantry", "https://pilsenfoodpantry.com/"),
            ("Irving Park Community Food Pantry", "https://www.irvingparkfoodpantry.org/"),
            ("Lakeview Pantry (Now Nourishing Hope)", "https://www.nourishinghopechi.org/"),
            ("South Side Community Kitchen", "https://www.southsidekitchen.org/"),
        ],

        "Lake County": [
            ("Northern Illinois Food Bank – Lake County", "https://solvehungertoday.org/"),
            ("Cool Ministries Food Pantry", "https://coolministries.org/"),
            ("Holy Family Food Pantry – Waukegan", "https://www.holyfamilycatholicchurch.net/"),
            ("Roberti Community House – Food Distribution", "https://roberticommunityhouse.org/"),
            ("Urban Muslim Minority Alliance Food Pantry", "https://www.ummahealth.org/"),
        ],

        "DuPage County": [
            ("Northern Illinois Food Bank – DuPage", "https://solvehungertoday.org/"),
            ("West Suburban Community Pantry", "https://wscpantry.org/"),
            ("Neighborhood Food Pantries (Multiple Locations)", "https://www.neighborhoodfp.org/"),
            ("Peoples Resource Center", "https://www.peoplesrc.org/"),
            ("Glen Ellyn Food Pantry", "https://gefp.org/"),
        ],

        "Will County": [
            ("Northern Illinois Food Bank – Joliet", "https://solvehungertoday.org/"),
            ("Warren-Sharpe Community Center Pantry", "https://www.warren-sharpecommunitycenter.org/"),
            ("Will County Center for Community Concerns Pantry", "https://willcountycoc.org/"),
            ("MorningStar Mission Ministries", "https://www.morningstarmission.org/"),
        ],

        "Kane County": [
            ("Northern Illinois Food Bank – Geneva", "https://solvehungertoday.org/"),
            ("Elgin Community Crisis Center Pantry", "https://www.crisiscentrelgin.org/"),
            ("Aurora Interfaith Food Pantry", "https://www.aurorafoodpantry.org/"),
            ("Centro de Información (Latinx Support + Food Distribution)", "https://www.centrodeinformacion.org/"),
        ],

        "McHenry County": [
            ("Northern Illinois Food Bank – McHenry", "https://solvehungertoday.org/"),
            ("Woodstock Food Pantry", "https://woodstockfoodpantry.org/"),
            ("Crystal Lake Food Pantry", "https://clfoodpantry.org/"),
            ("Harvard Food Pantry", "https://www.harvardfoodpantry.org/"),
        ],

        "Kendall County": [
            ("Kendall County Community Food Pantry", "https://www.kccfoodpantry.org/"),
            ("Yorkville Area Food Pantry", "https://www.yorkvillefoodpantry.org/"),
            ("Helmar Lutheran Food Pantry", "https://www.helmar.org/food-pantry/"),
        ],
    },

    "Housing Assistance": {},
    "Mental Health": {},
    "Crisis / Safety": {}
}


# Cultural org directory used for the identity/community filter
CULTURAL_ORGS = {
    "Black/African American": [
        ("Black Cultural Center", "https://example.org/black-cultural-center"),
        ("African Diaspora Network", "https://example.org/african-diaspora"),
    ],
    "Latinx/Hispanic": [
        ("Latino Cultural Center", "https://example.org/latino-center"),
        ("Casa Michoacán", "https://example.org/casa-michoacan"),
    ],
    "Asian American": [
        ("Asian Health Coalition", "https://example.org/asian-health"),
    ],
    "LGBTQ+": [
        ("Center on Halsted", "https://example.org/center-on-halsted"),
    ],
    "Native/Indigenous": [
        ("American Indian Center", "https://example.org/american-indian-center"),
    ],
}
CULTURAL_ORGS = {
    "Black/African American": [
        ("Black Cultural Center – University of Illinois Chicago", "https://bcc.uic.edu/"),
        ("Black United Fund of Illinois", "https://www.bufi.org/"),
        ("Chicago Urban League", "https://www.chiul.org/"),
        ("My Block, My Hood, My City", "https://www.formyblock.org/"),
        ("Healthy Hood Chicago", "https://www.healthyhoodchi.com/"),
    ],

    "Latinx/Hispanic": [
        ("Casa Michoacán", "https://www.casamex.org/"),
        ("Latino Policy Forum", "https://www.latinopolicyforum.org/"),
        ("Pilsen Neighbors Community Council", "https://pilsenneighbors.org/"),
        ("Centro Romero", "https://centroromero.org/"),
        ("Instituto del Progreso Latino", "https://www.institutochicago.org/"),
    ],

    "Asian American": [
        ("Asian Health Coalition", "https://www.asianhealth.org/"),
        ("Chinese Mutual Aid Association (CMAA)", "https://www.chinesemutualaid.org/"),
        ("Japanese American Service Committee (JASC)", "https://www.jasc-chicago.org/"),
        ("Korean American Community Services (Hanul Family Alliance)", "https://www.hanulusa.org/"),
        ("Vietnamese Association of Illinois", "https://www.mylai.org/"),
    ],

    "Native/Indigenous": [
        ("American Indian Center of Chicago", "https://www.aicchicago.org/"),
        ("Chicago American Indian Community Collaborative", "https://chicagoaicc.com/"),
        ("Trickster Cultural Center", "https://www.tricksterculturalcenter.org/"),
    ],

    "LGBTQ+": [
        ("Center on Halsted", "https://www.centeronhalsted.org/"),
        ("Howard Brown Health", "https://howardbrown.org/"),
        ("Brave Space Alliance (Black & trans-led)", "https://www.bravespacealliance.org/"),
        ("Affinity Community Services", "https://affinity95.org/"),
        ("Chicago Therapy Collective", "https://chicagotherapycollective.org/"),
    ]
}

# Dynamic dropdown list
audience_options = ["All communities"] + list(CULTURAL_ORGS.keys())

audience = st.selectbox(
    "Filter by identity/community",
    options=audience_options,
    index=0,
    key="cultural_org_select_identity"
)


if audience == "All communities":
    for group, orgs in CULTURAL_ORGS.items():
        icon = identity_icons.get(group, "🌐")
        st.markdown(f"#### {icon} {group}")
        for name, url in orgs:
            st.markdown(f"- [{name}]({url})")
        st.markdown("")  # spacing
else:
    icon = identity_icons.get(audience, "🌐")
    st.markdown(f"#### {icon} {audience}")
    for name, url in CULTURAL_ORGS.get(audience, []):
        st.markdown(f"- [{name}]({url})")

    audience_options = ["All communities"]
    audience = st.selectbox(
        "Filter by identity/community",
        options=audience_options,
        index=0,
        key="cultural_org_select"
    )

    if audience == "All communities":
        for group, orgs in CULTURAL_ORGS.items():
            icon = identity_icons.get(group, "🌐")
            st.markdown(f"#### {icon} {group}")
            for name, url in orgs:
                st.markdown(f"- [{name}]({url})")
            st.markdown("")  # spacing
    else:
        icon = identity_icons.get(audience, "🌐")
        st.markdown(f"#### {icon} {audience}")
        for name, url in CULTURAL_ORGS.get(audience, []):
            st.markdown(f"- [{name}]({url})")

    st.caption(
        "Tip: Use these organizations as potential co-applicants, advisory partners, or outreach channels "
        "when you write VitalView-powered grant proposals."
    )

    # -----------------------------------------
    # 🔍 Global Resource Search (all catalogs)
    # -----------------------------------------
    st.markdown("---")
    st.subheader("🔍 Search All Resources")

    search_q = st.text_input(
        "Search by keyword (e.g. 'food', 'LGBTQ', 'housing', 'Chicago')",
        key="resource_global_search_v1"
    )

    if search_q:
        q = search_q.strip().lower()
        results = []

        # 1) Search built-in NEED_CATALOG
        try:
            for need_label, entries in NEED_CATALOG.items():
                for entry in entries:
                    # Allow both (group, label, url) and (label, url)
                    if len(entry) == 3:
                        group, label, url = entry
                    else:
                        group, (label, url) = "General", entry

                    haystack = " ".join([
                        str(need_label),
                        str(group),
                        str(label)
                    ]).lower()

                    if q in haystack:
                        results.append(
                            (need_label, group, label, url)
                        )
        except Exception:
            pass

        # 2) Search uploaded/local resources if they exist
        if "UPLOADED_RESOURCES" in globals() and isinstance(UPLOADED_RESOURCES, list):
            for row in UPLOADED_RESOURCES:
                # assuming rows are dicts like {"state","county","need","label","url","notes"}
                state  = str(row.get("state", ""))
                county = str(row.get("county", ""))
                need   = str(row.get("need", "Uploaded"))
                label  = str(row.get("label", "(no label)"))
                url    = str(row.get("url", "#"))
                notes  = str(row.get("notes", ""))

                haystack = " ".join([state, county, need, label, notes]).lower()
                if q in haystack:
                    results.append(
                        (need, "Local Upload", label, url)
                    )

        # 3) Show results
        if results:
            st.caption(f"Showing **{len(results)}** matching link(s):")
            for need_label, group, label, url in results[:80]:
                st.markdown(
                    f"- **{label}**  \n"
                    f"  _Category:_ {need_label} | _Type:_ {group}  \n"
                    f"  [{url}]({url})"
                )
        else:
            st.info(
                "No matches yet. Try a different keyword like "
                "'food', 'transportation', 'LGBTQ', 'mental health', or 'housing'."
            )
    st.markdown("---")
    st.subheader("🤝 Identity-Focused Non-Profit Support")

    st.caption(
        "Browse national organizations that center Black, Latinx, AAPI, Native, and LGBTQ+ communities. "
        "These are starting points — always pair them with local partners."
    )

    # Let user pick a community
    identity_choices = list(NONPROFIT_CATALOG.keys())
    identity_sel = st.selectbox(
        "Which community focus are you looking for?",
        identity_choices,
        index=0,
        key="identity_nonprofit_select"
    )

    orgs = NONPROFIT_CATALOG.get(identity_sel, [])
    if orgs:
        for name, url in orgs:
            st.markdown(f"- [{name}]({url})")
    else:
        st.info("No organizations listed yet for this category.")

# ---------- Community Actions Tab ----------
with tab_actions:
    st.subheader("🤝 Community Actions & Local Insights")
    st.markdown("Share real projects or observations that match what you see in the data.")

    # in-memory store (resets on app restart)
    if "community_actions" not in st.session_state:
        st.session_state.community_actions = []

    with st.form("community_action_form"):
        name = st.text_input("Your Name or Organization")
        location = st.text_input("Community / City")
        category = st.selectbox("Focus Area", [
            "Food Access","Environmental Health","Healthcare Access",
            "Housing & Transportation","Education & Outreach","Other"
        ])
        story = st.text_area("Describe your initiative or observation")
        submitted = st.form_submit_button("📤 Submit Story")
    if submitted and story.strip():
        st.session_state.community_actions.append({
            "name": name or "Anonymous",
            "location": location or "Unknown",
            "category": category,
            "story": story.strip()
        })
        st.success("✅ Added. Thank you for sharing!")

    if st.session_state.community_actions:
        st.markdown("### 🌟 Latest Stories")
        for entry in reversed(st.session_state.community_actions[-12:]):
            st.markdown(f"""
**{entry['name']}** — *{entry['location']}*  
_Category:_ **{entry['category']}**

> {entry['story']}

            ---
            """)
    else:
        st.info("No community stories yet. Be the first to contribute!")

    st.caption("VitalView connects insight to action — share these with clients, students, or partners.")

    # ---------- Narrative Preview (Simple) ----------
    if priority_df.empty:
        st.info("Generate a Priority table first to draft a narrative.")
    else:
        pr = priority_df  # FIX

        latest = int(dfx["year"].max()) if ("year" in dfx.columns and not dfx.empty) else ""
        top3 = ", ".join([f"{r.county} ({r.state})" for _, r in pr.head(3).iterrows()])
        region = ", ".join(sorted(dfx['state'].unique().tolist()))

        nar = (
            (f"In {latest}, " if latest else "In this analysis, ")
            + f"VitalView’s equity-weighted scoring for {region} highlights top-need areas: {top3}. "
            "Key drivers include food access, air quality, insurance coverage, mobility barriers, and lifestyle risks. "
            "These insights support targeted outreach, program design, and funding allocation with measurable objectives."
        )

        st.subheader("📄 Narrative Preview")
        st.text(nar)

        if 'FEATURES' in locals() and FEATURES.get("exports", False):
            st.download_button(
                "⬇️ Download Narrative (TXT)",
                data=nar.encode("utf-8"),
                file_name="VitalView_Narrative.txt",
                mime="text/plain",
                key="download_narrative_txt_simple"
            )
        else:
            st.warning("Export is a Pro feature. Upgrade in the sidebar to enable downloads.")


# --- Save narrative to library ---
col_s1, col_s2 = st.columns([1,1])
with col_s1:
    if st.button("💾 Save to Library", key="save_narrative"):
        try:
            _save_narrative(nar, state_sel if 'state_sel' in locals() else [], county_sel if 'county_sel' in locals() else [])
            st.success("Saved! See it in 'Saved Narratives' below.")
        except Exception as e:
            st.error(f"Could not save: {e}")
with col_s2:
    if FEATURES.get("exports", False):
        st.download_button(
            "⬇️ Download Narrative (TXT)",
            data=nar.encode("utf-8"),
            file_name="VitalView_Narrative.txt",
            mime="text/plain",
            key="download_narrative_reports"
        )

st.markdown("---")
st.subheader("🗂️ Saved Narratives")
if "narratives" in st.session_state and st.session_state.narratives:
    # newest first
    for i, entry in enumerate(reversed(st.session_state.narratives)):
        idx = len(st.session_state.narratives) - 1 - i
        st.markdown(f"**{entry['ts']}** — {', '.join(entry['counties']) or '(all counties)'}; {', '.join(entry['states']) or '(all states)'}")
        st.text(entry["text"])

        cc1, cc2, cc3 = st.columns([1,1,2])
        with cc1:
            st.download_button(
                "⬇️ Download TXT",
                data=entry["text"].encode("utf-8"),
                file_name=f"VitalView_Narrative_{entry['ts'].replace(':','-')}.txt",
                mime="text/plain",
                key=f"dl_saved_{idx}"
            )
        with cc2:
            if st.button("🗑️ Delete", key=f"del_saved_{idx}"):
                try:
                    del st.session_state.narratives[idx]
                    st.experimental_rerun()
                except Exception as e:
                    st.error(f"Delete failed: {e}")
        st.markdown("---")
else:
    st.info("No saved narratives yet. Generate one above and click **Save to Library**.")
# ----------------------------
# Footer
# ----------------------------
st.markdown("---")
st.markdown("""
<div style='text-align:center;color:gray;font-size:0.9em;'>
© 2025 <b>VitalView</b> — A Community Health Platform by <b>Christopher Chaney</b><br>
<i>Empowering data-driven wellness and equity-based action.</i>
</div>
""", unsafe_allow_html=True)
