from __future__ import annotations

import io
import os
import re
import sys
from typing import Any, Dict, List, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
from PIL import Image
import pypdf
import streamlit as st

# ============================================================
# 1. Streamlit Page Config
# ============================================================
st.set_page_config(
    page_title="Win Square | OC PREPARATION ENGINE",
    layout="wide",
    page_icon="🪟",
    initial_sidebar_state="expanded",
)

# ============================================================
# 2. UI Layout, Theme & Custom CSS
# ============================================================
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
        background-color: #ffffff;
        color: #334155;
    }

    .main .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
        max-width: 95%;
    }

    [data-testid="stSidebar"] {
        background-color: #f8fafc;
        border-right: 1px solid #e2e8f0;
    }

    [data-testid="stSidebar"] [data-testid="stImage"] {
        display: flex !important;
        justify-content: center !important;
        align-items: center !important;
        width: 100% !important;
        margin: 6px 0 8px 0 !important;
    }

    [data-testid="stSidebar"] [data-testid="stImage"] img {
        max-width: 145px !important;
        width: 145px !important;
        height: auto !important;
        margin: 0 auto !important;
        border-radius: 10px !important;
        padding: 4px !important;
        background-color: #ffffff !important;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.06) !important;
    }

    .quick-guide-title {
        font-size: 15px;
        font-weight: 700;
        color: #0f172a;
        margin-top: 15px;
        margin-bottom: 12px;
        display: flex;
        align-items: center;
        gap: 6px;
    }

    .quick-guide-step {
        font-size: 13px;
        color: #475569;
        margin-bottom: 10px;
        line-height: 1.5;
    }

    .hero-card-container {
        background: #ffffff;
        border-radius: 18px;
        padding: 30px 40px;
        border: 1px solid #e2e8f0;
        box-shadow: 0 1px 3px rgba(0,0,0,0.02);
        margin-bottom: 30px;
    }

    .hero-card-title {
        font-size: 26px;
        font-weight: 800;
        color: #0f172a;
        margin: 0;
        letter-spacing: -0.3px;
    }

    .hero-card-sub {
        font-size: 14px;
        color: #64748b;
        margin-top: 6px;
        font-weight: 500;
    }

    .step-header-text {
        font-size: 16px;
        font-weight: 700;
        color: #0f172a;
        margin-bottom: 14px;
        display: flex;
        align-items: center;
        gap: 8px;
    }

    div.stButton > button[kind="primary"] {
        background-color: #2563eb !important;
        background: #2563eb !important;
        border: 1px solid #2563eb !important;
        color: #ffffff !important;
        border-radius: 6px !important;
        height: 40px !important;
        padding: 0 20px !important;
        font-weight: 600 !important;
    }

    div.stDownloadButton > button {
        background-color: #059669 !important;
        background: #059669 !important;
        border: 1px solid #059669 !important;
        color: #ffffff !important;
        border-radius: 6px !important;
        height: 40px !important;
        padding: 0 20px !important;
        font-weight: 600 !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def get_image_path(filename: str) -> str:
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, filename)

    possible_paths = [
        os.path.join(os.path.abspath("."), filename),
        os.path.join(os.path.abspath("."), "assets", filename),
        (
            os.path.join(os.path.dirname(__file__), filename)
            if "__file__" in globals()
            else filename
        ),
    ]
    for path in possible_paths:
        if os.path.exists(path):
            return path
    return filename


# =========================================================
# SIDEBAR (BRANDING LOGO & QUICK GUIDE)
# =========================================================
with st.sidebar:
    logo_file = get_image_path("logo.png")

    if os.path.exists(logo_file):
        st.image(Image.open(logo_file), width=145)
    else:
        alt_logo = get_image_path("win_square.png")
        if os.path.exists(alt_logo):
            st.image(Image.open(alt_logo), width=145)
        else:
            st.markdown(
                "<h2 style='text-align: center; color:#0f172a;'><b>win square</b></h2>",
                unsafe_allow_html=True,
            )

    st.markdown(
        "<hr style='border: none; border-top: 1px solid #e2e8f0; margin: 18px 0;'>",
        unsafe_allow_html=True,
    )

    st.markdown(
        "<div class='quick-guide-title'>💡 Quick Guide</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        """
        <div class='quick-guide-step'><b>1.</b> Upload Quotation BOQ file (.xlsx or .pdf).</div>
        <div class='quick-guide-step'><b>2.</b> Dynamic Quantity Splitting (A..Z, 27+ -> AA, AB...).</div>
        <div class='quick-guide-step'><b>3.</b> Aligns single drawing at the bottom of each group.</div>
        <div class='quick-guide-step'><b>4.</b> Download structured <b>MEASUREMENT</b> Excel sheet.</div>
        """,
        unsafe_allow_html=True,
    )

# =========================================================
# HERO DASHBOARD BANNER
# =========================================================
st.markdown(
    """
    <div class="hero-card-container">
        <div class="hero-card-title">OC PREPARATION Engine</div>
        <div class="hero-card-sub">Automated BOQ Measurement Extraction, Extended Dynamic Splitting (A..Z, AA, AB...) & Drawing Alignment</div>
    </div>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# Helper Functions
# ============================================================


def get_code_suffix(index: int) -> str:
    """Generates A..Z for 1..26, AA..AZ for 27..52, BA..BZ for 53..78 continuously."""
    result = ""
    while True:
        result = chr(65 + (index % 26)) + result
        index = (index // 26) - 1
        if index < 0:
            break
    return result


def clean_base_code_for_split(raw_code: str) -> str:
    """Strips trailing letter from base code (e.g., W2A -> W2) so splitting produces W2A, W2B... W2Z, W2AA..."""
    code = str(raw_code).strip()
    match = re.match(r"^(.*?\d+)[A-Za-z]$", code)
    if match:
        return match.group(1)
    return code
