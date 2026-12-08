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
    page_title="Win Square | OC Preparation Engine ",
    layout="wide",
    page_icon="🪟",
    initial_sidebar_state="expanded",
)

# ============================================================
# 2. FIX CSS: Header चालू ठेवून Sidebar Toggle Button Visible ठेवणे
# ============================================================
st.markdown(
    """
    <style>
    header[data-testid="stHeader"] {
        z-index: 99999 !important;
        background: transparent !important;
    }

    button[data-testid="stSidebarCollapsedControl"],
    button[data-testid="stSidebarNavCollapseButton"] {
        display: flex !important;
        visibility: visible !important;
        opacity: 1 !important;
        background-color: #FF4B4B !important;
        color: white !important;
        border-radius: 8px !important;
        position: fixed !important;
        top: 12px !important;
        left: 12px !important;
        z-index: 999999 !important;
        box-shadow: 0px 3px 8px rgba(0,0,0,0.3) !important;
    }

    button[data-testid="stSidebarCollapsedControl"] svg,
    button[data-testid="stSidebarNavCollapseButton"] svg {
        fill: white !important;
        color: white !important;
        width: 22px !important;
        height: 22px !important;
    }

    [data-testid="stStatusWidget"],
    #MainMenu,
    footer {
        display: none !important;
        visibility: hidden !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# State Management
if "oc_uploader_key" not in st.session_state:
    st.session_state["oc_uploader_key"] = 0

# ============================================================
# 3. UI Layout & Fonts CSS
# ============================================================
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
        background-color: #f4f6f9;
        color: #334155;
    }

    .main .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2rem;
        max-width: 98%;
    }

    [data-testid="stSidebar"] {
        background-color: #f1f5f9;
        border-right: 1px solid #e2e8f0;
    }

    .quick-guide-title {
        font-size: 15px;
        font-weight: 700;
        color: #0f172a;
        margin-top: 15px;
        margin-bottom: 12px;
    }

    .quick-guide-step {
        font-size: 13px;
        color: #475569;
        margin-bottom: 10px;
        line-height: 1.4;
    }

    .hero-container {
        background: #ffffff;
        border-radius: 16px;
        padding: 24px 30px;
        border: 1px solid #e2e8f0;
        box-shadow: 0 2px 4px rgba(0,0,0,0.02);
        margin-bottom: 24px;
        display: flex;
        justify-content: space-between;
        align-items: center;
    }

    .hero-title-text {
        font-size: 22px;
        font-weight: 800;
        color: #0f172a;
        margin: 0;
    }

    .hero-sub-text {
        font-size: 13px;
        color: #64748b;
        margin-top: 4px;
    }

    .step-title {
        font-size: 16px;
        font-weight: 700;
        color: #1e293b;
        margin-bottom: 12px;
        display: flex;
        align-items: center;
        gap: 8px;
    }

    .kpi-card-box {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 10px;
        padding: 16px 20px;
        box-shadow: 0 1px 2px rgba(0,0,0,0.03);
    }

    .kpi-title-lbl {
        font-size: 11px;
        font-weight: 700;
        color: #64748b;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }

    .kpi-val-lbl {
        font-size: 24px;
        font-weight: 800;
        color: #0f172a;
        margin-top: 6px;
    }

    div.stButton > button[kind="primary"] {
        background-color: #2563eb !important;
        background: #2563eb !important;
        border: 1px solid #2563eb !important;
        color: #ffffff !important;
        border-radius: 6px !important;
        height: 38px !important;
        padding: 0 16px !important;
        box-shadow: 0 1px 2px rgba(37, 99, 235, 0.2) !important;
        white-space: nowrap !important;
    }

    div.stButton > button[kind="secondary"] {
        background-color: #dc2626 !important;
        background: #dc2626 !important;
        border: 1px solid #dc2626 !important;
        color: #ffffff !important;
        border-radius: 6px !important;
        height: 38px !important;
        padding: 0 16px !important;
        box-shadow: 0 1px 2px rgba(220, 38, 38, 0.2) !important;
        white-space: nowrap !important;
    }

    div.stDownloadButton > button {
        background-color: #059669 !important;
        background: #059669 !important;
        border: 1px solid #059669 !important;
        color: #ffffff !important;
        border-radius: 6px !important;
        height: 38px !important;
        padding: 0 16px !important;
        box-shadow: 0 1px 2px rgba(5, 150, 105, 0.2) !important;
    }

    div.stButton > button p, div.stButton > button span,
    div.stDownloadButton > button p, div.stDownloadButton > button span {
        color: #ffffff !important;
        font-weight: 500 !important;
        font-size: 13px !important;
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
# SIDEBAR
# =========================================================
with st.sidebar:
    logo_file = get_image_path("logo.png")
    if os.path.exists(logo_file):
        col_s1, col_s2, col_s3 = st.columns([1, 2, 1])
        with col_s2:
            st.image(Image.open(logo_file), width=110)
    else:
        alt_logo = get_image_path("win_square.png")
        if os.path.exists(alt_logo):
            col_s1, col_s2, col_s3 = st.columns([1, 2, 1])
            with col_s2:
                st.image(Image.open(alt_logo), width=110)
        else:
            st.markdown(
                "<h2 style='text-align: center; color:#1e293b;'><b>win square</b></h2>",
                unsafe_allow_html=True,
            )

    st.markdown("---")
    st.markdown(
        "<div class='quick-guide-title'>💡 Quick Guide</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        """
        <div class='quick-guide-step'><b>1.</b> Upload Quotation BOQ file (.xlsx, .xlsm, or .pdf).</div>
        <div class='quick-guide-step'><b>2.</b> Click <b>Process & Extract Items</b> to split quantities (A..Z, AA, AB...).</div>
        <div class='quick-guide-step'><b>3.</b> Review extracted items, profile summary & drawing alignment.</div>
        <div class='quick-guide-step'><b>4.</b> Click <b>Generate MEASUREMENT Sheet</b> for SQFT calculation.</div>
        <div class='quick-guide-step'><b>5.</b> Download structured <b>MEASUREMENT</b> Excel sheet.</div>
        <div class='quick-guide-step'><b>6.</b> Use <b>Reset Data</b> to clear current workspace.</div>
        """,
        unsafe_allow_html=True,
    )

# =========================================================
# HEADER HERO BANNER
# =========================================================
st.markdown(
    """
    <div class="hero-container">
        <div>
            <div class="hero-title-text">OC PREPARATION ENGINE</div>
            <div class="hero-sub-text">Automated BOQ Measurement Extraction, Extended Dynamic Splitting (A..Z, AA, AB...) & Drawing Alignment</div>
        </div>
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


def extract_glass_thickness(glass_text: Any) -> str:
    """Extracts glass thickness and formats as '20 MM', '5 MM', '11.52 MM', etc."""
    if not glass_text or pd.isna(glass_text):
        return ""
    text = str(glass_text).strip()

    match = re.search(r"(\d+(?:\.\d+)?)\s*(MM|mm)", text)
    if match:
        return f"{match.group(1)} MM"

    match_lam = re.search(r"\)(\d+(?:\.\d+)?)\s*(MM|mm)?", text, re.IGNORECASE)
    if match_lam:
        return f"{match_lam.group(1)} MM"

    return ""


# ============================================================
# Parsing Engine (PDF & Excel)
# ============================================================


def parse_pdf_quotation(file_bytes: io.BytesIO) -> List[Dict[str, Any]]:
    reader = pypdf.PdfReader(file_bytes)
    grouped_items = []

    for page in reader.pages:
        page_text = page.extract_text() or ""

        page_images = []
        try:
            for img_obj in page.images:
                page_images.append(img_obj.data)
        except Exception:
            pass

        code_blocks = re.split(r"(Code\s*:\s*)", page_text, flags=re.IGNORECASE)

        for i in range(1, len(code_blocks), 2):
            block_text = code_blocks[i] + code_blocks[i + 1]

            code_match = re.search(r"Code\s*:\s*([^\n\r]+)", block_text)
            name_match = re.search(r"Name\s*:\s*([^\n\r]+)", block_text)
            loc_match = re.search(r"Location\s*:\s*([^\n\r]+)", block_text)
            size_match = re.search(
                r"Size\s*:\s*W\s*=\s*([\d\.]+);\s*H\s*=\s*([\d\.]+)", block_text
            )
            prof_match = re.search(r"Profile System\s*:\s*([^\n\r]+)", block_text)
            glass_match = re.search(r"Glass\s*:\s*([^\n\r]+)", block_text)
            qty_match = re.search(
                r"Quantity\s*:\s*(\d+)", block_text, flags=re.IGNORECASE
            )

            raw_code = code_match.group(1).strip() if code_match else ""
            name = name_match.group(1).strip() if name_match else ""
            location = loc_match.group(1).strip() if loc_match else ""
            w_val = float(size_match.group(1)) if size_match else ""
            h_val = float(size_match.group(2)) if size_match else ""
            prof_sys = prof_match.group(1).strip() if prof_match else ""
            glass = glass_match.group(1).strip() if glass_match else ""
            qty_val = int(qty_match.group(1)) if qty_match else 1

            matched_img_data = page_images[0] if page_images else None

            if raw_code:
                sub_rows = []
                if qty_val > 1:
                    clean_code = clean_base_code_for_split(raw_code)
                    for q in range(qty_val):
                        suffix = get_code_suffix(q)
                        split_code = f"{clean_code}{suffix}"
                        sub_rows.append(
                            {
                                "code": split_code,
                                "name": name,
                                "location": location,
                                "w_val": w_val,
                                "h_val": h_val,
                                "prof_sys": prof_sys,
                                "glass": glass,
                                "mesh": "NO",
                                "lock": "Single-point",
                                "remarks": "",
                            }
                        )
                else:
                    sub_rows.append(
                        {
                            "code": raw_code,
                            "name": name,
                            "location": location,
                            "w_val": w_val,
                            "h_val": h_val,
                            "prof_sys": prof_sys,
                            "glass": glass,
                            "mesh": "NO",
                            "lock": "Single-point",
                            "remarks": "",
                        }
                    )

                grouped_items.append(
                    {
                        "base_code": raw_code,
                        "qty_val": qty_val,
                        "rows": sub_rows,
                        "image_data": matched_img_data,
                    }
                )

    return grouped_items


def parse_excel_quotation(file_bytes: io.BytesIO) -> List[Dict[str, Any]]:
    wb_source = openpyxl.load_workbook(file_bytes, data_only=True)
    grouped_items = []

    for sheetname in wb_source.sheetnames:
        src_ws = wb_source[sheetname]
        images = getattr(src_ws, "_images", [])

        for r in range(1, src_ws.max_row + 1):
            c1_val = str(src_ws.cell(r, 1).value or "").strip().replace(" ", "")

            if c1_val == "Code:":
                raw_code = str(src_ws.cell(r, 5).value or "").strip()

                size_str = str(
                    src_ws.cell(r, 12).value or src_ws.cell(r, 13).value or ""
                )
                name = str(src_ws.cell(r + 1, 5).value or "").strip()
                prof_sys = str(
                    src_ws.cell(r + 1, 12).value or src_ws.cell(r + 1, 13).value or ""
                ).strip()
                location = str(src_ws.cell(r + 2, 5).value or "").strip()
                glass = str(
                    src_ws.cell(r + 2, 12).value or src_ws.cell(r + 2, 13).value or ""
                ).strip()

                w_val, h_val = "", ""
                if "W =" in size_str and ";" in size_str:
                    try:
                        parts = size_str.split(";")
                        w_val = float(parts[0].split("=")[1].strip())
                        h_val = float(parts[1].split("=")[1].strip())
                    except Exception:
                        pass

                qty_val = 1
                for search_qty_r in range(r, min(r + 20, src_ws.max_row + 1)):
                    lbl_qty = str(src_ws.cell(search_qty_r, 8).value or "").strip()
                    if lbl_qty == "Quantity":
                        try:
                            qty_val = int(
                                src_ws.cell(search_qty_r, 11).value
                                or src_ws.cell(search_qty_r, 12).value
                                or 1
                            )
                        except Exception:
                            qty_val = 1
                        break

                mesh_type, lock_type, remarks_desc = "NO", "Single-point", ""

                for offset in range(10, 22):
                    v_mesh = str(src_ws.cell(r + offset, 8).value or "")
                    if "MeshType :" in v_mesh:
                        mesh_type = v_mesh.replace("MeshType :", "").strip() or "NO"

                    v_lock = str(
                        src_ws.cell(r + offset, 13).value
                        or src_ws.cell(r + offset, 14).value
                        or ""
                    )
                    if "Locking :" in v_lock:
                        lock_type = (
                            v_lock.replace("Locking :", "").strip() or "Single-point"
                        )

                for search_r in range(r, min(r + 25, src_ws.max_row + 1)):
                    cell_rem = str(src_ws.cell(search_r, 8).value or "")
                    if "Remarks :" in cell_rem:
                        remarks_desc = cell_rem.replace("Remarks :", "").strip()

                matched_img_data = None
                for img in images:
                    anchor = img.anchor
                    if hasattr(anchor, "_from"):
                        img_row = anchor._from.row + 1
                        if r <= img_row <= r + 22 and img_row > 5:
                            matched_img_data = img._data()
                            break

                sub_rows = []
                if qty_val > 1:
                    clean_code = clean_base_code_for_split(raw_code)
                    for q in range(qty_val):
                        suffix = get_code_suffix(q)
                        split_code = f"{clean_code}{suffix}"
                        sub_rows.append(
                            {
                                "code": split_code,
                                "name": name,
                                "location": location,
                                "w_val": w_val,
                                "h_val": h_val,
                                "prof_sys": prof_sys,
                                "glass": glass,
                                "mesh": mesh_type,
                                "lock": lock_type,
                                "remarks": remarks_desc,
                            }
                        )
                else:
                    sub_rows.append(
                        {
                            "code": raw_code,
                            "name": name,
                            "location": location,
                            "w_val": w_val,
                            "h_val": h_val,
                            "prof_sys": prof_sys,
                            "glass": glass,
                            "mesh": mesh_type,
                            "lock": lock_type,
                            "remarks": remarks_desc,
                        }
                    )

                grouped_items.append(
                    {
                        "base_code": raw_code,
                        "qty_val": qty_val,
                        "rows": sub_rows,
                        "image_data": matched_img_data,
                    }
                )

    return grouped_items


def grouped_to_dataframe(grouped_items: List[Dict[str, Any]]) -> pd.DataFrame:
    flat_rows = []
    for idx, group in enumerate(grouped_items):
        has_drawing = "Yes" if group.get("image_data") else "No"
        for sub_item in group["rows"]:
            w_num = (
                float(sub_item["w_val"])
                if isinstance(sub_item["w_val"], (int, float))
                else 0.0
            )
            h_num = (
                float(sub_item["h_val"])
                if isinstance(sub_item["h_val"], (int, float))
                else 0.0
            )
            sqft_val = round((w_num / 304.8) * (h_num / 304.8), 2) if (w_num and h_num) else 0.0
            thick_val = extract_glass_thickness(sub_item["glass"])

            flat_rows.append(
                {
                    "GroupIndex": idx,
                    "BaseCode": group["base_code"],
                    "WINDOW CODE": sub_item["code"],
                    "WINDOW TYPE": sub_item["name"],
                    "LOCATION": sub_item["location"],
                    "PROFILE": sub_item["prof_sys"],
                    "WIDTH": sub_item["w_val"],
                    "HEIGHT": sub_item["h_val"],
                    "SQFT": sqft_val,
                    "MESH": sub_item["mesh"],
                    "LOCK TYPE": sub_item["lock"],
                    "THICKNESS": thick_val,
                    "GLASS / FLYMESH": sub_item["glass"],
                    "REMARKS": sub_item["remarks"],
                    "DRAWING": has_drawing,
                }
            )
    return pd.DataFrame(flat_rows)


def build_measurement_excel(
    grouped_items: List[Dict[str, Any]],
) -> Tuple[io.BytesIO, int]:
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "MEASUREMENT"
    ws_out.views.sheetView[0].showGridLines = True

    header_fill = PatternFill(
        start_color="A6A085", end_color="A6A085", fill_type="solid"
    )
    font_header = Font(name="Arial", size=10, bold=True, color="000000")
    font_data = Font(name="Arial", size=10, bold=False, color="000000")

    thin_border = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000"),
    )

    align_center = Alignment(
        horizontal="center", vertical="center", wrap_text=True
    )
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws_out.row_dimensions[1].height = 28
    ws_out.row_dimensions[2].height = 20

    headers_m = [
        ("A1:A2", "S.NO"),
        ("B1:B2", "FLAT NO"),
        ("C1:C2", "WINDOW CODE"),
        ("D1:D2", "WINDOW TYPE"),
        ("E1:E2", "LOCATION"),
        ("F1:F2", "PROFILE"),
        ("G1:H1", "Dimension in mm"),
        ("I1:I2", "Area in Sq. Ft"),
        ("J1:J2", "Mosquito Mesh"),
        ("K1:K2", "Lock Type"),
        ("L1:M1", "Glass / FLYMESH"),
        ("N1:N2", "Remarks"),
    ]

    for cell_range, text in headers_m:
        if ":" in cell_range:
            ws_out.merge_cells(cell_range)
            ws_out[cell_range.split(":")[0]].value = text
        else:
            ws_out[cell_range].value = text

    ws_out["G2"] = "Width"
    ws_out["H2"] = "Height"
    ws_out["L2"] = "Thickness"
    ws_out["M2"] = "Spece."

    for r in range(1, 3):
        for c in range(1, 15):
            cell = ws_out.cell(row=r, column=c)
            cell.fill = header_fill
            cell.font = font_header
            cell.alignment = align_center
            cell.border = thin_border

    curr_row = 3
    s_no = 1
    total_split_rows = 0

    for group in grouped_items:
        for sub_item in group["rows"]:
            ws_out.row_dimensions[curr_row].height = 20

            ws_out.cell(row=curr_row, column=1, value=s_no)
            ws_out.cell(row=curr_row, column=2, value="")
            ws_out.cell(row=curr_row, column=3, value=sub_item["code"])
            ws_out.cell(row=curr_row, column=4, value=sub_item["name"])
            ws_out.cell(row=curr_row, column=5, value=sub_item["location"])
            ws_out.cell(row=curr_row, column=6, value=sub_item["prof_sys"])
            ws_out.cell(row=curr_row, column=7, value=sub_item["w_val"])
            ws_out.cell(row=curr_row, column=8, value=sub_item["h_val"])

            c_sq = ws_out.cell(
                row=curr_row,
                column=9,
                value=f"=ROUND((G{curr_row}/304.8)*(H{curr_row}/304.8), 2)",
            )
            c_sq.number_format = "0.00"

            glass_thick = extract_glass_thickness(sub_item["glass"])

            ws_out.cell(row=curr_row, column=10, value=sub_item["mesh"])
            ws_out.cell(row=curr_row, column=11, value=sub_item["lock"])
            ws_out.cell(row=curr_row, column=12, value=glass_thick)
            ws_out.cell(row=curr_row, column=13, value=sub_item["glass"])
            ws_out.cell(row=curr_row, column=14, value=sub_item["remarks"])

            for c in range(1, 15):
                cell = ws_out.cell(row=curr_row, column=c)
                cell.font = font_data
                cell.border = thin_border
                if c in [1, 2, 3, 7, 8, 9, 10, 11, 12]:
                    cell.alignment = align_center
                else:
                    cell.alignment = align_left

            curr_row += 1
            s_no += 1
            total_split_rows += 1

        if group["image_data"]:
            try:
                img_bytes = io.BytesIO(group["image_data"])
                img_copy = openpyxl.drawing.image.Image(img_bytes)

                max_width = 280
                max_height = 240

                orig_w, orig_h = img_copy.width, img_copy.height
                if orig_w > 0 and orig_h > 0:
                    ratio = min(max_width / orig_w, max_height / orig_h)
                    img_copy.width = int(orig_w * ratio)
                    img_copy.height = int(orig_h * ratio)
                else:
                    img_copy.width = max_width
                    img_copy.height = max_height

                ws_out.add_image(img_copy, f"C{curr_row + 1}")
            except Exception:
                pass
            curr_row += 18
        else:
            curr_row += 1

    col_widths = {
        "A": 6,
        "B": 10,
        "C": 16,
        "D": 22,
        "E": 18,
        "F": 18,
        "G": 10,
        "H": 10,
        "I": 14,
        "J": 15,
        "K": 15,
        "L": 12,
        "M": 25,
        "N": 25,
    }
    for col_letter, width in col_widths.items():
        ws_out.column_dimensions[col_letter].width = width

    output = io.BytesIO()
    wb_out.save(output)
    output.seek(0)
    return output, total_split_rows


# ============================================================
# STEP 1: FILE UPLOAD SECTION
# ============================================================
st.markdown(
    "<div class='step-title'>📁 Step 1: Upload Quotation BOQ File</div>",
    unsafe_allow_html=True,
)

uploaded_file = st.file_uploader(
    "Upload File (.xlsx, .xlsm, .pdf)",
    type=["xlsx", "xlsm", "pdf"],
    key=f"oc_prep_uploader_{st.session_state['oc_uploader_key']}",
    label_visibility="collapsed",
)

st.markdown("<br>", unsafe_allow_html=True)

btn_col1, btn_col2, _ = st.columns([1.3, 1, 5.7])

with btn_col1:
    if st.button(
        "Process & Extract Items", type="primary", use_container_width=False
    ):
        if uploaded_file:
            file_bytes = io.BytesIO(uploaded_file.read())
            uploaded_file.seek(0)
            with st.spinner("Parsing quotation & splitting quantities..."):
                if uploaded_file.name.lower().endswith(".pdf"):
                    extracted_groups = parse_pdf_quotation(file_bytes)
                else:
                    extracted_groups = parse_excel_quotation(file_bytes)

                if extracted_groups:
                    df_items = grouped_to_dataframe(extracted_groups)
                    st.session_state["oc_groups"] = extracted_groups
                    st.session_state["oc_df"] = df_items
                    st.session_state["oc_source_name"] = uploaded_file.name
                    st.session_state.pop("oc_excel_bytes", None)
                    st.session_state.pop("oc_excel_name", None)
                    st.toast(
                        f"Extracted {len(df_items)} split window rows across {len(extracted_groups)} groups!",
                        icon="✅",
                    )
                else:
                    st.error("⚠️ No valid Window items found in the uploaded file.")
        else:
            st.warning("Please upload a Quotation / BOQ file first!")

with btn_col2:
    if st.button("Reset Data", type="secondary", use_container_width=False):
        for key in [
            "oc_groups",
            "oc_df",
            "oc_source_name",
            "oc_excel_bytes",
            "oc_excel_name",
            "oc_total_rows",
        ]:
            if key in st.session_state:
                del st.session_state[key]
        st.session_state["oc_uploader_key"] += 1
        st.rerun()

# ============================================================
# EXTRACTED QUOTATION ITEMS TABLE
# ============================================================
if "oc_df" in st.session_state and not st.session_state["oc_df"].empty:
    df_items = st.session_state["oc_df"]
    grouped_items = st.session_state["oc_groups"]

    st.markdown("<br>", unsafe_allow_html=True)
    st.markdown(
        "<div class='step-title'>📋 Extracted Window & Split Records</div>",
        unsafe_allow_html=True,
    )

    f_col1, f_col2 = st.columns([2, 2])
    with f_col1:
        search_q = st.text_input(
            "🔍 Quick Search (Window Code / Type / Location)",
            placeholder="Type code, location, or profile...",
        )
    with f_col2:
        profiles = ["ALL"] + sorted(
            [p for p in df_items["PROFILE"].dropna().unique() if str(p).strip()]
        )
        selected_profile = st.selectbox("Filter by Profile System", profiles)

    filtered_df = df_items.copy()
    if search_q:
        mask = (
            filtered_df["WINDOW CODE"].astype(str).str.contains(search_q, case=False, na=False)
            | filtered_df["WINDOW TYPE"].astype(str).str.contains(search_q, case=False, na=False)
            | filtered_df["LOCATION"].astype(str).str.contains(search_q, case=False, na=False)
        )
        filtered_df = filtered_df[mask]
    if selected_profile != "ALL":
        filtered_df = filtered_df[filtered_df["PROFILE"] == selected_profile]

    display_df = filtered_df.drop(columns=["GroupIndex", "BaseCode"]).copy()
    display_df.insert(0, "Sr. No.", range(1, len(display_df) + 1))

    st.dataframe(display_df, use_container_width=True, height=280, hide_index=True)
    st.caption(
        f"Showing {len(filtered_df)} of {len(df_items)} split rows ({len(grouped_items)} base window groups)"
    )

    # ============================================================
    # STEP 2: MEASUREMENT SHEET GENERATION & KPI CARDS
    # ============================================================
    st.markdown("<br>", unsafe_allow_html=True)
    st.markdown(
        "<div class='step-title'>⚡ Step 2: Generate Official MEASUREMENT Sheet</div>",
        unsafe_allow_html=True,
    )

    if st.button(
        "⚡ GENERATE MEASUREMENT SHEET",
        type="primary",
        use_container_width=False,
    ):
        with st.spinner("Generating MEASUREMENT Excel workbook & aligning drawings..."):
            excel_io, total_rows = build_measurement_excel(grouped_items)
            base_name = st.session_state.get("oc_source_name", "Quotation").rsplit(".", 1)[0]
            st.session_state["oc_excel_bytes"] = excel_io.getvalue()
            st.session_state["oc_excel_name"] = f"MEASUREMENT_{base_name}.xlsx"
            st.session_state["oc_total_rows"] = total_rows

    if "oc_excel_bytes" in st.session_state:
        st.markdown("<br>", unsafe_allow_html=True)

        tot_groups = len(grouped_items)
        tot_split_rows = len(df_items)
        tot_drawings = sum(1 for g in grouped_items if g.get("image_data"))
        tot_area = round(float(df_items["SQFT"].sum()), 2)

        k1, k2, k3, k4 = st.columns(4)
        with k1:
            st.markdown(
                f"<div class='kpi-card-box'><div class='kpi-title-lbl'>BASE GROUPS</div><div class='kpi-val-lbl'>{tot_groups}</div></div>",
                unsafe_allow_html=True,
            )
        with k2:
            st.markdown(
                f"<div class='kpi-card-box'><div class='kpi-title-lbl'>TOTAL SPLIT ROWS</div><div class='kpi-val-lbl'>{tot_split_rows} Pcs</div></div>",
                unsafe_allow_html=True,
            )
        with k3:
            st.markdown(
                f"<div class='kpi-card-box'><div class='kpi-title-lbl'>ALIGNED DRAWINGS</div><div class='kpi-val-lbl'>{tot_drawings}</div></div>",
                unsafe_allow_html=True,
            )
        with k4:
            st.markdown(
                f"<div class='kpi-card-box'><div class='kpi-title-lbl'>ESTIMATED AREA</div><div class='kpi-val-lbl'>{tot_area:,.2f} Sq.Ft</div></div>",
                unsafe_allow_html=True,
            )

        st.markdown("<br>", unsafe_allow_html=True)

        tab1, tab2, tab3 = st.tabs([
            "📄 MEASUREMENT Live Preview",
            "🧩 Profile System Summary",
            "🖼️ Drawing Alignment Check",
        ])

        with tab1:
            m_preview = df_items[
                [
                    "WINDOW CODE",
                    "WINDOW TYPE",
                    "LOCATION",
                    "PROFILE",
                    "WIDTH",
                    "HEIGHT",
                    "SQFT",
                    "MESH",
                    "LOCK TYPE",
                    "THICKNESS",
                    "GLASS / FLYMESH",
                    "REMARKS",
                ]
            ].copy()
            m_preview.insert(0, "S.NO", range(1, len(m_preview) + 1))
            st.dataframe(
                m_preview.style.format({"SQFT": "{:.2f}"}),
                use_container_width=True,
                height=340,
                hide_index=True,
            )

        with tab2:
            prof_df = df_items.copy()
            prof_df["PROFILE_CLEAN"] = prof_df["PROFILE"].replace("", "NOT SPECIFIED")
            prof_summary = (
                prof_df.groupby("PROFILE_CLEAN", as_index=False)
                .agg(
                    Split_Qty=("WINDOW CODE", "count"),
                    Total_SQFT=("SQFT", "sum"),
                )
                .sort_values(by="Split_Qty", ascending=False)
            )
            prof_summary["Total_SQFT"] = prof_summary["Total_SQFT"].round(2)
            prof_summary.columns = ["Profile System", "Split Qty (Pcs)", "Total Sq.Ft"]
            prof_summary.insert(0, "Sr. No.", range(1, len(prof_summary) + 1))
            st.dataframe(prof_summary, use_container_width=True, hide_index=True)

        with tab3:
            draw_rows = []
            for idx, g in enumerate(grouped_items, 1):
                draw_rows.append(
                    {
                        "Group #": idx,
                        "Base Code": g["base_code"],
                        "Split Count": len(g["rows"]),
                        "Drawing Attached": "✅ Yes" if g.get("image_data") else "❌ No",
                    }
                )
            st.dataframe(
                pd.DataFrame(draw_rows), use_container_width=True, height=300, hide_index=True
            )

        st.markdown("<br>", unsafe_allow_html=True)
        st.success("✅ MEASUREMENT Excel Sheet Ready!")

        st.download_button(
            label=f"📥 DOWNLOAD MEASUREMENT SHEET ({st.session_state['oc_excel_name']})",
            data=st.session_state["oc_excel_bytes"],
            file_name=st.session_state["oc_excel_name"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=False,
        )
