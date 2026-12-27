import datetime
import io
from pathlib import Path
from html import escape

import pandas as pd
import streamlit as st

from core.database import initialize_database, get_connection
from core.parcel_manager import (
    calculate_shipping_charge, create_parcel, create_sample_branches, get_branches,
    get_parcel_by_tracking_id, get_tracking_history, get_all_parcels, update_parcel_status,
    VALID_STATUSES, authenticate_user, create_default_admin, add_branch, update_branch,
    delete_branch, get_agents, add_agent, update_agent, delete_agent, assign_parcel_to_agent,
    get_analytics_summary, get_report_rows, get_users, add_user, update_user,
    reset_user_password, delete_user, log_audit, get_audit_logs,
    get_notification_items, global_parcel_search,
)

# =========================================================
# PAGE CONFIG + DB INIT
# =========================================================

st.set_page_config(
    page_title="CourierX | Parcel Management",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)

initialize_database()
create_sample_branches()
create_default_admin()


# =========================================================
# DATA HELPERS
# =========================================================

def scalar(query, params=()):
    connection = get_connection()
    try:
        return connection.execute(query, params).fetchone()["count"]
    finally:
        connection.close()


def get_status_counts():
    connection = get_connection()
    try:
        rows = connection.execute(
            "SELECT status, COUNT(*) AS count FROM parcels GROUP BY status"
        ).fetchall()
    finally:
        connection.close()
    return {row["status"]: row["count"] for row in rows}


def get_recent_parcels(limit=6):
    connection = get_connection()
    try:
        rows = connection.execute(
            "SELECT * FROM parcels ORDER BY id DESC LIMIT ?", (limit,)
        ).fetchall()
        return [dict(row) for row in rows]
    except Exception:
        return []
    finally:
        connection.close()


# =========================================================
# EXPORT HELPERS
# =========================================================

def dataframe_from_rows(rows):
    return pd.DataFrame([dict(row) for row in rows])


def build_excel_report(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Parcel Report")
        ws = writer.book["Parcel Report"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for column_cells in ws.columns:
            length = max(len(str(cell.value or "")) for cell in column_cells)
            ws.column_dimensions[column_cells[0].column_letter].width = min(max(length + 2, 12), 34)
    output.seek(0)
    return output.getvalue()


def build_pdf_report(df, title="CourierX Parcel Report"):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer

    output = io.BytesIO()
    doc = SimpleDocTemplate(output, pagesize=landscape(A4), rightMargin=10*mm, leftMargin=10*mm, topMargin=10*mm, bottomMargin=10*mm)
    styles = getSampleStyleSheet()
    story = [Paragraph(title, styles["Title"]), Spacer(1, 5*mm), Paragraph(f"Generated: {datetime.datetime.now():%d %b %Y, %I:%M %p} • Records: {len(df)}", styles["Normal"]), Spacer(1, 4*mm)]
    if df.empty:
        story.append(Paragraph("No parcel records match the selected filters.", styles["Normal"]))
    else:
        export_df = df.copy()
        preferred = [c for c in ["tracking_id","sender_name","receiver_name","status","booking_branch","destination_branch","current_branch","delivery_agent","shipping_charge","expected_delivery_date","created_at"] if c in export_df.columns]
        export_df = export_df[preferred]
        headers = [str(c).replace("_", " ").title() for c in export_df.columns]
        data = [headers] + [[str(v)[:45] if v is not None else "" for v in row] for row in export_df.itertuples(index=False, name=None)]
        table = Table(data, repeatRows=1, colWidths=None)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#16233B")),
            ("TEXTCOLOR", (0,0), (-1,0), colors.white),
            ("GRID", (0,0), (-1,-1), 0.3, colors.HexColor("#B8C1D1")),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
            ("FONTSIZE", (0,0), (-1,-1), 7),
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#F4F6FA")]),
        ]))
        story.append(table)
    doc.build(story)
    output.seek(0)
    return output.getvalue()



# =========================================================
# V4 SMART DELIVERY HELPERS
# =========================================================

def build_qr_code(data):
    import qrcode
    output = io.BytesIO()
    qr = qrcode.QRCode(version=1, box_size=8, border=3)
    qr.add_data(data)
    qr.make(fit=True)
    qr.make_image(fill_color="#0B1424", back_color="white").save(output, format="PNG")
    return output.getvalue()


def build_invoice_pdf(parcel):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    output = io.BytesIO()
    doc = SimpleDocTemplate(output, pagesize=A4, rightMargin=16*mm, leftMargin=16*mm, topMargin=16*mm, bottomMargin=16*mm)
    styles = getSampleStyleSheet()
    title = ParagraphStyle("CourierXTitle", parent=styles["Title"], alignment=TA_CENTER, fontSize=24, textColor=colors.HexColor("#0B1424"))
    small = ParagraphStyle("Small", parent=styles["Normal"], fontSize=9, leading=12, textColor=colors.HexColor("#5D6B7F"))
    story = [Paragraph("CourierX", title), Paragraph("Courier & Parcel Delivery Receipt", ParagraphStyle("sub", parent=small, alignment=TA_CENTER)), Spacer(1, 8*mm)]
    data = [
        ["Tracking ID", str(parcel["tracking_id"]), "Status", str(parcel["status"])],
        ["Sender", str(parcel["sender_name"]), "Receiver", str(parcel["receiver_name"])],
        ["Sender phone", str(parcel["sender_phone"]), "Receiver phone", str(parcel["receiver_phone"])],
        ["Booking branch", str(parcel["booking_branch"] or "-"), "Destination", str(parcel["destination_branch"] or "-")],
        ["Parcel type", str(parcel["parcel_type"]), "Weight", f'{float(parcel["weight"]):.2f} kg'],
        ["Expected delivery", str(parcel["expected_delivery_date"] or "-"), "Charge", f'₹{float(parcel["shipping_charge"]):,.2f}'],
        ["Booked on", str(parcel["created_at"]), "Agent", str(parcel["agent_name"] or "Not assigned")],
    ]
    table = Table(data, colWidths=[34*mm, 58*mm, 34*mm, 58*mm])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (0,-1), colors.HexColor("#EEF2F7")), ("BACKGROUND", (2,0), (2,-1), colors.HexColor("#EEF2F7")),
        ("GRID", (0,0), (-1,-1), .5, colors.HexColor("#C8D0DC")), ("FONTNAME", (0,0), (0,-1), "Helvetica-Bold"),
        ("FONTNAME", (2,0), (2,-1), "Helvetica-Bold"), ("FONTSIZE", (0,0), (-1,-1), 9),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"), ("TOPPADDING", (0,0), (-1,-1), 7), ("BOTTOMPADDING", (0,0), (-1,-1), 7),
    ]))
    story += [table, Spacer(1, 8*mm), Paragraph("This is a system-generated CourierX receipt for college project/demo use.", small)]
    doc.build(story)
    output.seek(0)
    return output.getvalue()


def audit_current_user(action, entity_type="", entity_id=None, details=""):
    try:
        log_audit(user.get("id"), user.get("username", ""), action, entity_type, entity_id, details)
    except Exception:
        pass

# =========================================================
# THEME
# =========================================================
# Palette: Harbor ink #0B1424 / Deep panel #111C30 / Kraft amber #F5A524
#          Signal teal #2DD4BF / Slate text #8FA0B8 / Paper white #F4F6FA

STATUS_STYLES = {
    "Delivered": ("#2DD4BF", "rgba(45,212,191,.14)"),
    "In Transit": ("#60A5FA", "rgba(96,165,250,.14)"),
    "Delayed": ("#F87171", "rgba(248,113,113,.14)"),
    "Booked": ("#F5A524", "rgba(245,165,36,.14)"),
}

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Bricolage+Grotesque:opsz,wght@12..96,500;12..96,700;12..96,800&family=DM+Sans:wght@400;500;600;700&display=swap');

    :root {
        --ink: #0B1424;
        --panel: #111C30;
        --panel-2: #16233B;
        --line: rgba(143,160,184,.16);
        --text: #F4F6FA;
        --muted: #8FA0B8;
        --amber: #F5A524;
        --teal: #2DD4BF;
        --blue: #60A5FA;
        --red: #F87171;
    }

    html, body, [class*="css"], .stApp {
        font-family: 'DM Sans', system-ui, sans-serif;
        color: var(--text);
    }
    .stApp {
        background:
            radial-gradient(900px 500px at 8% -10%, rgba(245,165,36,.09), transparent 60%),
            radial-gradient(800px 500px at 100% 0%, rgba(96,165,250,.10), transparent 55%),
            var(--ink);
    }
    header[data-testid="stHeader"] { background: transparent; }
    .block-container { padding-top: 2.2rem; padding-bottom: 2rem; max-width: 1280px; }

    /* ---------- Sidebar ---------- */
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0A1220 0%, #0D182B 100%);
        border-right: 1px solid var(--line);
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] { gap: 4px; }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label {
        padding: 10px 14px;
        border-radius: 12px;
        border: 1px solid transparent;
        transition: background .15s ease, border-color .15s ease;
        width: 100%;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label:hover {
        background: rgba(143,160,184,.08);
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label:has(input:checked) {
        background: linear-gradient(90deg, rgba(245,165,36,.18), rgba(245,165,36,.04));
        border-color: rgba(245,165,36,.40);
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label > div:first-child { display: none; }
    section[data-testid="stSidebar"] div[role="radiogroup"] p { font-weight: 600; font-size: 14.5px; }

    /* ---------- Typography ---------- */
    .page-title {
        font-family: 'Bricolage Grotesque', sans-serif;
        font-size: 38px; font-weight: 800; letter-spacing: -1.2px;
        line-height: 1.1; color: var(--text); margin: 0 0 6px 0;
    }
    .page-sub { font-size: 15px; color: var(--muted); margin-bottom: 26px; max-width: 640px; line-height: 1.55; }
    .section-title {
        font-family: 'Bricolage Grotesque', sans-serif;
        font-size: 20px; font-weight: 700; color: var(--text);
        margin: 34px 0 14px 0; letter-spacing: -.3px;
    }
    .section-note { font-size: 13px; color: var(--muted); margin: -8px 0 14px 0; }

    /* ---------- Hero ---------- */
    .hero {
        position: relative; overflow: hidden;
        border: 1px solid var(--line); border-radius: 24px;
        padding: 34px 36px; margin-bottom: 22px;
        background:
            linear-gradient(120deg, rgba(245,165,36,.16), rgba(17,28,48,.0) 45%),
            linear-gradient(180deg, var(--panel), #0F1A2E);
        display: flex; justify-content: space-between; align-items: center; gap: 28px; flex-wrap: wrap;
    }
    .hero::after {
        content: ""; position: absolute; right: -60px; top: -60px; width: 240px; height: 240px;
        border-radius: 50%; border: 1px dashed rgba(245,165,36,.30);
    }
    .hero-rate { text-align: right; z-index: 1; }
    .hero-rate .num {
        font-family: 'Bricolage Grotesque', sans-serif;
        font-size: 56px; font-weight: 800; letter-spacing: -2px; color: var(--amber); line-height: 1;
    }
    .hero-rate .lbl { font-size: 13px; color: var(--muted); margin-top: 6px; }

    /* ---------- Stat cards ---------- */
    .stat {
        background: linear-gradient(180deg, var(--panel), #0F1A2E);
        border: 1px solid var(--line); border-radius: 20px;
        padding: 20px 22px; min-height: 138px; position: relative; overflow: hidden;
    }
    .stat::before {
        content: ""; position: absolute; left: 0; top: 18px; bottom: 18px; width: 4px;
        border-radius: 0 4px 4px 0; background: var(--accent, var(--amber));
    }
    .stat .ico {
        width: 40px; height: 40px; border-radius: 12px; display: grid; place-items: center;
        font-size: 20px; background: var(--tint, rgba(245,165,36,.14));
    }
    .stat .lbl { color: var(--muted); font-size: 13.5px; font-weight: 500; margin-top: 14px; }
    .stat .val {
        font-family: 'Bricolage Grotesque', sans-serif;
        font-size: 34px; font-weight: 800; letter-spacing: -1px; margin-top: 2px;
    }

    /* ---------- Panels ---------- */
    .panel {
        background: linear-gradient(180deg, var(--panel), #0F1A2E);
        border: 1px solid var(--line); border-radius: 20px; padding: 22px 24px;
    }
    .mix-bar { display: flex; height: 12px; border-radius: 99px; overflow: hidden; background: rgba(143,160,184,.12); margin: 14px 0 16px 0; }
    .mix-bar span { display: block; height: 100%; }
    .legend { display: flex; gap: 20px; flex-wrap: wrap; font-size: 13px; color: var(--muted); }
    .legend i { display: inline-block; width: 9px; height: 9px; border-radius: 50%; margin-right: 7px; }

    .sys-row { display: flex; justify-content: space-between; align-items: center; padding: 12px 0; border-bottom: 1px solid var(--line); font-size: 14px; }
    .sys-row:last-child { border-bottom: none; }
    .sys-row .k { color: var(--muted); }
    .sys-row .v { font-weight: 700; }

    /* ---------- Table ---------- */
    .cx-table { width: 100%; border-collapse: collapse; font-size: 14px; }
    .cx-table th { text-align: left; color: var(--muted); font-weight: 500; font-size: 13px; padding: 12px 16px; border-bottom: 1px solid var(--line); }
    .cx-table td { padding: 14px 16px; border-bottom: 1px solid var(--line); }
    .cx-table tr:last-child td { border-bottom: none; }
    .cx-table tr:hover td { background: rgba(143,160,184,.05); }
    .pill { display: inline-block; padding: 4px 12px; border-radius: 99px; font-size: 12.5px; font-weight: 600; }
    .track-id { font-weight: 700; color: var(--amber); letter-spacing: .3px; }

    /* ---------- Route + charge summary ---------- */
    .route {
        display: flex; align-items: center; gap: 14px; flex-wrap: wrap;
        font-size: 14px; color: var(--muted);
    }
    .route b { color: var(--text); font-weight: 600; }
    .route .line { flex: 1; min-width: 40px; border-top: 2px dashed rgba(245,165,36,.45); }
    .charge {
        font-family: 'Bricolage Grotesque', sans-serif;
        font-size: 44px; font-weight: 800; letter-spacing: -1.5px; color: var(--amber); margin-top: 4px;
    }

    /* ---------- Ticket ---------- */
    .ticket {
        border-radius: 22px; padding: 28px 30px; margin-top: 18px;
        border: 1px solid rgba(245,165,36,.40);
        background: linear-gradient(135deg, rgba(245,165,36,.16), rgba(96,165,250,.06));
    }
    .ticket .id { font-family: 'Bricolage Grotesque', sans-serif; font-size: 36px; font-weight: 800; color: var(--amber); letter-spacing: 1px; margin-top: 4px; }

    /* ---------- Streamlit widgets ---------- */
    div[data-testid="stVerticalBlockBorderWrapper"] {
        border-radius: 20px !important;
        border-color: var(--line) !important;
        background: linear-gradient(180deg, rgba(17,28,48,.9), rgba(15,26,46,.9));
    }
    .stButton > button {
        width: 100%; min-height: 46px; border-radius: 12px; font-weight: 700;
        background: var(--panel-2); color: var(--text);
        border: 1px solid var(--line); transition: all .15s ease;
    }
    .stButton > button:hover { border-color: rgba(245,165,36,.6); color: var(--amber); background: #1A2A46; }
    .stButton > button:focus-visible { outline: 2px solid var(--amber); outline-offset: 2px; }
    .stButton > button[kind="primary"] {
        background: linear-gradient(135deg, #F5A524, #F08A1C); color: #1A1204; border: none;
        box-shadow: 0 8px 24px rgba(245,165,36,.28);
    }
    .stButton > button[kind="primary"]:hover { color: #1A1204; filter: brightness(1.07); }

    .stTextInput input, .stTextArea textarea, .stNumberInput input,
    div[data-testid="stDateInput"] input {
        background-color: #0D172A !important; color: var(--text) !important;
        border: 1px solid var(--line) !important; border-radius: 12px !important;
    }
    .stTextInput input:focus, .stTextArea textarea:focus, .stNumberInput input:focus {
        border-color: var(--amber) !important; box-shadow: 0 0 0 3px rgba(245,165,36,.15) !important;
    }
    div[data-baseweb="select"] > div {
        background-color: #0D172A !important; border-radius: 12px !important;
        border: 1px solid var(--line) !important;
    }
    label p { font-weight: 600 !important; font-size: 13.5px !important; color: #C6D0DF !important; }
    hr { border-color: var(--line) !important; }

    .footer { text-align: center; color: #5F718B; font-size: 12.5px; padding: 40px 0 10px 0; line-height: 1.7; }

    @media (max-width: 768px) {
        .page-title { font-size: 28px; }
        .hero { padding: 24px; }
        .hero-rate { text-align: left; }
    }
    @media (prefers-reduced-motion: reduce) { * { transition: none !important; } }
    </style>
    """,
    unsafe_allow_html=True,
)


# =========================================================
# UI HELPERS
# =========================================================

def page_header(title, subtitle):
    st.html(
        f'<div class="page-title">{title}</div>'
        f'<div class="page-sub">{subtitle}</div>'
    )


def section(title, note=None):
    st.html(f'<div class="section-title">{title}</div>')
    if note:
        st.html(f'<div class="section-note">{note}</div>')


def stat_card(icon, label, value, accent, tint):
    return f"""
    <div class="stat" style="--accent:{accent}; --tint:{tint};">
        <div class="ico">{icon}</div>
        <div class="lbl">{label}</div>
        <div class="val">{value}</div>
    </div>
    """


def status_pill(status):
    color, tint = STATUS_STYLES.get(status, ("#8FA0B8", "rgba(143,160,184,.14)"))
    return f'<span class="pill" style="color:{color}; background:{tint};">{escape(str(status))}</span>'


# =========================================================
# LOGIN / LOGOUT
# =========================================================
if "authenticated" not in st.session_state:
    st.session_state.authenticated = False
if "user" not in st.session_state:
    st.session_state.user = None


def render_login():
    st.markdown("""
    <div style="max-width:520px;margin:8vh auto 0 auto;text-align:center;">
        <div class="hero"><div style="font-size:48px">📦</div>
        <div class="page-title" style="font-size:42px">CourierX</div>
        <div class="page-sub" style="margin-bottom:0">Secure parcel management portal</div></div>
    </div>""", unsafe_allow_html=True)
    _, center, _ = st.columns([1,2,1])
    with center:
        with st.container(border=True):
            st.subheader("Sign in")
            with st.form("login_form"):
                username=st.text_input("Username",placeholder="Enter username")
                password=st.text_input("Password",type="password",placeholder="Enter password")
                submit=st.form_submit_button("🔐  Sign in",type="primary",use_container_width=True)
            if submit:
                user=authenticate_user(username,password)
                if user:
                    st.session_state.authenticated=True
                    st.session_state.user=user
                    st.session_state.page="Dashboard"
                    st.rerun()
                else:
                    st.error("Invalid username or password.")
            st.caption("Demo administrator: admin / admin123")
    st.markdown('<div class="footer">CourierX • Secure logistics management platform</div>',unsafe_allow_html=True)

if not st.session_state.authenticated:
    render_login()
    st.stop()

user=st.session_state.user or {}

# =========================================================
# SESSION STATE + SIDEBAR
# =========================================================

NAV_ITEMS = [
    "Dashboard",
    "Book Parcel",
    "Track Parcel",
    "Parcels",
    "Branches",
    "Delivery Agents",
    "Analytics",
    "Reports",
    "Notifications",
    "Global Search",
]
if user.get("role") == "Admin":
    NAV_ITEMS.append("User Management")
    NAV_ITEMS.append("Audit Log")

if "page" not in st.session_state:
    st.session_state.page = "Dashboard"

with st.sidebar:
    st.html(
        """
        <div style="display:flex; align-items:center; gap:12px; padding:6px 4px 14px 4px;">
            <div style="width:46px; height:46px; border-radius:14px; display:grid; place-items:center;
                        font-size:24px; background:linear-gradient(135deg,#F5A524,#F08A1C);
                        box-shadow:0 8px 22px rgba(245,165,36,.30);">📦</div>
            <div>
                <div style="font-family:'Bricolage Grotesque',sans-serif; font-size:24px; font-weight:800;
                            color:#F4F6FA; letter-spacing:-.6px; line-height:1.1;">CourierX</div>
                <div style="font-size:12px; color:#8FA0B8;">Parcel management</div>
            </div>
        </div>
        """
    )
    st.divider()

    selected_page = st.radio(
        "Navigation",
        NAV_ITEMS,
        index=NAV_ITEMS.index(st.session_state.page),
        label_visibility="collapsed",
        format_func=lambda name: {
            "Dashboard": "🏠  Dashboard",
            "Book Parcel": "📦  Book parcel",
            "Track Parcel": "🔍  Track parcel",
            "Parcels": "📋  Parcels",
            "Branches": "🏢  Branches",
            "Delivery Agents": "🚴  Delivery agents",
            "Analytics": "📊  Analytics",
            "Reports": "📑  Reports",
            "Notifications": "🔔  Notifications",
            "Global Search": "🔎  Global search",
            "User Management": "👥  User management",
            "Audit Log": "🛡️  Audit log",
        }[name],
    )
    st.session_state.page = selected_page

    st.divider()
    st.html(f"""<div style="display:flex;align-items:center;gap:12px;padding:12px 14px;border-radius:16px;background:rgba(22,35,59,.7);border:1px solid rgba(143,160,184,.14);"><div style="width:38px;height:38px;border-radius:50%;display:grid;place-items:center;background:rgba(96,165,250,.18);font-size:18px;">👤</div><div><div style="font-size:14px;font-weight:700;color:#F4F6FA;">{escape(str(user.get('full_name','User')))}</div><div style="font-size:12px;color:#60A5FA;">{escape(str(user.get('role','Staff')))} access</div></div></div>""")
    if st.button("↪  Logout",use_container_width=True):
        st.session_state.authenticated=False
        st.session_state.user=None
        st.session_state.page="Dashboard"
        st.rerun()


# =========================================================
# DASHBOARD
# =========================================================

if selected_page == "Dashboard":

    counts = get_status_counts()
    total_parcels = sum(counts.values())
    delivered = counts.get("Delivered", 0)
    in_transit = counts.get("In Transit", 0)
    delayed = counts.get("Delayed", 0)
    other = max(total_parcels - delivered - in_transit - delayed, 0)
    rate = (delivered / total_parcels * 100) if total_parcels else 0

    st.html(
        f"""
        <div class="hero">
            <div style="z-index:1;">
                <div class="page-title" style="font-size:40px;">Every parcel, on one screen</div>
                <div class="page-sub" style="margin-bottom:0;">
                    Watch bookings, deliveries and delays across all branches as they happen.
                </div>
            </div>
            <div class="hero-rate">
                <div class="num">{rate:.0f}%</div>
                <div class="lbl">of parcels delivered</div>
            </div>
        </div>
        """
    )

    c1, c2, c3, c4 = st.columns(4)
    cards = [
        (c1, "📦", "Total parcels", total_parcels, "#F5A524", "rgba(245,165,36,.14)"),
        (c2, "✅", "Delivered", delivered, "#2DD4BF", "rgba(45,212,191,.14)"),
        (c3, "🚚", "In transit", in_transit, "#60A5FA", "rgba(96,165,250,.14)"),
        (c4, "⚠️", "Delayed", delayed, "#F87171", "rgba(248,113,113,.14)"),
    ]
    for col, icon, label, value, accent, tint in cards:
        with col:
            st.html(stat_card(icon, label, value, accent, tint))

    section("Quick actions")
    a1, a2, a3 = st.columns(3)
    with a1:
        if st.button("📦  Book a new parcel", type="primary", use_container_width=True):
            st.session_state.page = "Book Parcel"
            st.rerun()
    with a2:
        if st.button("🔍  Track a parcel", use_container_width=True):
            st.session_state.page = "Track Parcel"
            st.rerun()
    with a3:
        if st.button("📊  Open analytics", use_container_width=True):
            st.session_state.page = "Analytics"
            st.rerun()

    left, right = st.columns([1.7, 1])

    with left:
        section("Delivery mix")
        if total_parcels:
            segments = [
                (delivered, "#2DD4BF", "Delivered"),
                (in_transit, "#60A5FA", "In transit"),
                (delayed, "#F87171", "Delayed"),
                (other, "#F5A524", "Other"),
            ]
            bar = "".join(
                f'<span style="width:{n / total_parcels * 100:.2f}%; background:{c};"></span>'
                for n, c, _ in segments if n
            )
            legend = "".join(
                f'<span><i style="background:{c};"></i>{label} · {n}</span>'
                for n, c, label in segments
            )
            st.html(
                f'<div class="panel"><div style="font-weight:600;">{total_parcels} parcels in the system</div>'
                f'<div class="mix-bar">{bar}</div><div class="legend">{legend}</div></div>'
            )
        else:
            st.html(
                '<div class="panel" style="color:#8FA0B8;">No parcels yet. '
                'Book your first parcel to see the delivery mix here.</div>'
            )

    with right:
        section("System status")
        st.html(
            f"""
            <div class="panel" style="padding-top:10px; padding-bottom:10px;">
                <div class="sys-row"><span class="k">Database</span><span class="v" style="color:#2DD4BF;">● Online</span></div>
                <div class="sys-row"><span class="k">Active branches</span><span class="v">{scalar("SELECT COUNT(*) AS count FROM branches")}</span></div>
                <div class="sys-row"><span class="k">Delivery agents</span><span class="v">{scalar("SELECT COUNT(*) AS count FROM agents")}</span></div>
                <div class="sys-row"><span class="k">Active staff</span><span class="v">{scalar("SELECT COUNT(*) AS count FROM users WHERE status='Active'")}</span></div>
            </div>
            """
        )

    section("Recent bookings", "The latest parcels registered in CourierX.")
    recent = get_recent_parcels()
    if recent:
        rows = ""
        for parcel in recent:
            rows += (
                "<tr>"
                f'<td class="track-id">{escape(str(parcel.get("tracking_id", parcel.get("id", "-"))))}</td>'
                f'<td>{escape(str(parcel.get("sender_name", "-")))}</td>'
                f'<td>{escape(str(parcel.get("receiver_name", "-")))}</td>'
                f'<td>{escape(str(parcel.get("parcel_type", "-")))}</td>'
                f'<td>{status_pill(parcel.get("status", "Booked"))}</td>'
                "</tr>"
            )
        st.html(
            '<div class="panel" style="padding:8px 8px;"><table class="cx-table">'
            "<thead><tr><th>Tracking ID</th><th>Sender</th><th>Receiver</th><th>Type</th><th>Status</th></tr></thead>"
            f"<tbody>{rows}</tbody></table></div>"
        )
    else:
        st.html(
            '<div class="panel" style="color:#8FA0B8;">Nothing booked yet. '
            'Use “Book a new parcel” to create the first shipment.</div>'
        )


# =========================================================
# BOOK PARCEL
# =========================================================

elif selected_page == "Book Parcel":

    page_header(
        "Book a new parcel",
        "Fill in sender, receiver and parcel details. Your tracking ID is generated as soon as you book.",
    )

    branches = get_branches()

    if not branches:
        st.warning("No branches are available. Add a branch before booking a parcel.")
    else:
        branch_options = {
            f"{row['branch_code']} • {row['branch_name']} • {row['city']}": row["id"]
            for row in branches
        }

        form_col, summary_col = st.columns([1.8, 1], gap="large")

        with form_col:

            with st.container(border=True):
                section("👤 Sender")
                s1, s2 = st.columns(2)
                with s1:
                    sender_name = st.text_input("Sender name *", placeholder="Full name")
                with s2:
                    sender_phone = st.text_input("Sender phone *", placeholder="10-digit mobile number")
                sender_address = st.text_area("Sender address *", placeholder="Complete pickup address", height=90)

            with st.container(border=True):
                section("📍 Receiver")
                r1, r2 = st.columns(2)
                with r1:
                    receiver_name = st.text_input("Receiver name *", placeholder="Full name")
                with r2:
                    receiver_phone = st.text_input("Receiver phone *", placeholder="10-digit mobile number")
                receiver_address = st.text_area("Receiver address *", placeholder="Complete delivery address", height=90)

            with st.container(border=True):
                section("📦 Parcel and route")
                p1, p2, p3 = st.columns(3)
                with p1:
                    parcel_type = st.selectbox(
                        "Parcel type",
                        ["Document", "Small Parcel", "Medium Parcel", "Large Parcel", "Fragile"],
                    )
                with p2:
                    weight = st.number_input("Weight (kg)", min_value=0.1, max_value=100.0, value=0.5, step=0.1)
                with p3:
                    expected_date = st.date_input(
                        "Expected delivery date",
                        min_value=datetime.date.today(),
                    )

                b1, b2 = st.columns(2)
                with b1:
                    booking_branch = st.selectbox("Booking branch", list(branch_options.keys()))
                with b2:
                    destination_branch = st.selectbox("Destination branch", list(branch_options.keys()))

                notes = st.text_area("Additional notes", placeholder="Optional handling instructions", height=80)

        shipping_charge = calculate_shipping_charge(weight, parcel_type)

        with summary_col:
            section("Shipment summary")
            st.html(
                f"""
                <div class="panel">
                    <div style="color:#8FA0B8; font-size:13.5px;">Estimated shipping charge</div>
                    <div class="charge">₹{shipping_charge:,.2f}</div>
                    <div style="height:1px; background:rgba(143,160,184,.16); margin:18px 0;"></div>
                    <div class="route">
                        <b>{escape(booking_branch.split(" • ")[-1])}</b>
                        <span class="line"></span>
                        <span>🚚</span>
                        <span class="line"></span>
                        <b>{escape(destination_branch.split(" • ")[-1])}</b>
                    </div>
                    <div style="height:1px; background:rgba(143,160,184,.16); margin:18px 0;"></div>
                    <div class="sys-row" style="padding:6px 0;"><span class="k">Type</span><span class="v">{escape(parcel_type)}</span></div>
                    <div class="sys-row" style="padding:6px 0;"><span class="k">Weight</span><span class="v">{weight} kg</span></div>
                    <div class="sys-row" style="padding:6px 0;"><span class="k">Delivery by</span><span class="v">{expected_date:%d %b %Y}</span></div>
                </div>
                """
            )
            st.write("")
            submit = st.button(
                "🚚  Book parcel and get tracking ID",
                type="primary",
                use_container_width=True,
            )

        # ---------------- Submission ----------------
        if submit:
            errors = []
            sender_phone_clean = sender_phone.strip()
            receiver_phone_clean = receiver_phone.strip()

            if not sender_name.strip():
                errors.append("Enter the sender's name.")
            elif len(sender_name.strip()) < 2:
                errors.append("Sender name must contain at least 2 characters.")
            if not sender_phone_clean:
                errors.append("Enter the sender's phone number.")
            elif not sender_phone_clean.isdigit() or len(sender_phone_clean) != 10:
                errors.append("Sender phone must contain exactly 10 digits.")
            if not sender_address.strip():
                errors.append("Enter the sender's pickup address.")

            if not receiver_name.strip():
                errors.append("Enter the receiver's name.")
            elif len(receiver_name.strip()) < 2:
                errors.append("Receiver name must contain at least 2 characters.")
            if not receiver_phone_clean:
                errors.append("Enter the receiver's phone number.")
            elif not receiver_phone_clean.isdigit() or len(receiver_phone_clean) != 10:
                errors.append("Receiver phone must contain exactly 10 digits.")
            if not receiver_address.strip():
                errors.append("Enter the receiver's delivery address.")

            if booking_branch == destination_branch:
                errors.append("Choose different booking and destination branches.")
            if weight <= 0:
                errors.append("Weight must be greater than 0 kg.")
            if expected_date < datetime.date.today():
                errors.append("Expected delivery date cannot be in the past.")

            if errors:
                for error in errors:
                    st.error(error)
            else:
                try:
                    tracking_id = create_parcel(
                        sender_name=sender_name.strip(),
                        sender_phone=sender_phone_clean,
                        sender_address=sender_address.strip(),
                        receiver_name=receiver_name.strip(),
                        receiver_phone=receiver_phone_clean,
                        receiver_address=receiver_address.strip(),
                        parcel_type=parcel_type,
                        weight=weight,
                        booking_branch_id=branch_options[booking_branch],
                        destination_branch_id=branch_options[destination_branch],
                        expected_delivery_date=str(expected_date),
                        shipping_charge=shipping_charge,
                        notes=notes.strip(),
                    )

                    st.success("Parcel booked successfully.")
                    audit_current_user("Parcel booked", "Parcel", None, f"Created tracking ID {tracking_id}")
                    st.html(
                        f"""
                        <div class="ticket">
                            <div style="color:#8FA0B8; font-size:13.5px;">Your tracking ID</div>
                            <div class="id">{escape(str(tracking_id))}</div>
                            <div style="color:#8FA0B8; font-size:13.5px; margin-top:10px;">
                                Save this ID. You need it to track the parcel.
                            </div>
                        </div>
                        """
                    )
                    st.balloons()

                except Exception as error:
                    st.error(f"Could not book the parcel: {error}")


# =========================================================
# TRACK PARCEL
# =========================================================

elif selected_page == "Track Parcel":

    page_header(
        "Track a parcel",
        "Enter a CourierX tracking ID to see where your parcel is right now.",
    )

    tracking_query = st.text_input(
        "Tracking ID",
        placeholder="Example: CRX-2026-000001",
        key="tracking_search",
    ).strip().upper()

    track_col, clear_col = st.columns([4, 1])
    with track_col:
        track_clicked = st.button(
            "🔍  Track parcel",
            type="primary",
            use_container_width=True,
        )
    with clear_col:
        clear_clicked = st.button(
            "Clear",
            use_container_width=True,
        )

    if clear_clicked:
        st.session_state.tracking_search = ""
        st.rerun()

    if track_clicked:
        if not tracking_query:
            st.warning("Enter a tracking ID first.")
        else:
            parcel = get_parcel_by_tracking_id(tracking_query)

            if parcel is None:
                st.error("No parcel found for that tracking ID.")
            else:
                st.success(f"Parcel found: {parcel['tracking_id']}")

                status = parcel["status"]
                color, tint = STATUS_STYLES.get(
                    status,
                    ("#8FA0B8", "rgba(143,160,184,.14)")
                )

                st.html(
                    f"""
                    <div class="hero">
                        <div style="z-index:1;">
                            <div style="color:#8FA0B8; font-size:13px; margin-bottom:6px;">
                                Tracking ID
                            </div>
                            <div class="page-title" style="font-size:34px;">
                                {escape(str(parcel["tracking_id"]))}
                            </div>
                            <div style="color:#8FA0B8; margin-top:8px;">
                                {escape(str(parcel["sender_name"]))}
                                <span style="color:#F5A524;"> → </span>
                                {escape(str(parcel["receiver_name"]))}
                            </div>
                        </div>
                        <div style="z-index:1; text-align:right;">
                            <div class="pill"
                                 style="color:{color}; background:{tint}; padding:8px 16px; font-size:14px;">
                                {escape(str(status))}
                            </div>
                        </div>
                    </div>
                    """
                )

                d1, d2, d3 = st.columns(3)
                with d1:
                    st.html(
                        f"""
                        <div class="panel">
                            <div style="color:#8FA0B8; font-size:13px;">Current location</div>
                            <div style="font-size:20px; font-weight:700; margin-top:8px;">
                                📍 {escape(str(parcel["current_branch"] or "CourierX Network"))}
                            </div>
                            <div style="color:#8FA0B8; margin-top:5px;">
                                {escape(str(parcel["current_city"] or ""))}
                            </div>
                        </div>
                        """
                    )
                with d2:
                    st.html(
                        f"""
                        <div class="panel">
                            <div style="color:#8FA0B8; font-size:13px;">Destination</div>
                            <div style="font-size:20px; font-weight:700; margin-top:8px;">
                                🏁 {escape(str(parcel["destination_branch"] or "-"))}
                            </div>
                            <div style="color:#8FA0B8; margin-top:5px;">
                                {escape(str(parcel["destination_city"] or ""))}
                            </div>
                        </div>
                        """
                    )
                with d3:
                    st.html(
                        f"""
                        <div class="panel">
                            <div style="color:#8FA0B8; font-size:13px;">Expected delivery</div>
                            <div style="font-size:20px; font-weight:700; margin-top:8px;">
                                📅 {escape(str(parcel["expected_delivery_date"] or "-"))}
                            </div>
                            <div style="color:#8FA0B8; margin-top:5px;">
                                Parcel type: {escape(str(parcel["parcel_type"]))}
                            </div>
                        </div>
                        """
                    )

                section("Shipment details")
                st.html(
                    f"""
                    <div class="panel">
                        <div class="sys-row">
                            <span class="k">Sender</span>
                            <span class="v">{escape(str(parcel["sender_name"]))}</span>
                        </div>
                        <div class="sys-row">
                            <span class="k">Receiver</span>
                            <span class="v">{escape(str(parcel["receiver_name"]))}</span>
                        </div>
                        <div class="sys-row">
                            <span class="k">Weight</span>
                            <span class="v">{parcel["weight"]} kg</span>
                        </div>
                        <div class="sys-row">
                            <span class="k">Shipping charge</span>
                            <span class="v">₹{float(parcel["shipping_charge"]):,.2f}</span>
                        </div>
                        <div class="sys-row">
                            <span class="k">Booked on</span>
                            <span class="v">{escape(str(parcel["created_at"]))}</span>
                        </div>
                    </div>
                    """
                )

                section("Quick shipment tools", "Share a QR code or download a professional CourierX receipt.")
                q1, q2 = st.columns([1, 2])
                with q1:
                    st.image(build_qr_code(parcel["tracking_id"]), caption="Scan to identify this tracking ID", width=170)
                with q2:
                    st.download_button(
                        "🧾  Download shipping receipt",
                        build_invoice_pdf(parcel),
                        f"CourierX_{parcel['tracking_id']}_receipt.pdf",
                        "application/pdf",
                        type="primary",
                        use_container_width=True,
                    )
                    st.caption("The QR contains the parcel tracking ID and can be used for quick lookup.")

                section(
                    "Tracking history",
                    "Every status update is automatically recorded here."
                )

                history = get_tracking_history(parcel["id"])

                if history:
                    timeline_html = ""
                    for item in reversed(history):
                        item_color, item_tint = STATUS_STYLES.get(
                            item["status"],
                            ("#8FA0B8", "rgba(143,160,184,.14)")
                        )
                        timeline_html += f"""
                        <div style="
                            display:grid;
                            grid-template-columns:28px 1fr;
                            gap:14px;
                            padding:0 0 22px 0;
                        ">
                            <div style="
                                width:12px;
                                height:12px;
                                margin-top:5px;
                                border-radius:50%;
                                background:{item_color};
                                box-shadow:0 0 0 5px {item_tint};
                            "></div>
                            <div style="
                                border-bottom:1px solid rgba(143,160,184,.16);
                                padding-bottom:18px;
                            ">
                                <div style="display:flex; justify-content:space-between; gap:15px; flex-wrap:wrap;">
                                    <div>
                                        <span class="pill"
                                              style="color:{item_color}; background:{item_tint};">
                                            {escape(str(item["status"]))}
                                        </span>
                                        <span style="margin-left:9px; color:#8FA0B8;">
                                            {escape(str(item["location"] or ""))}
                                        </span>
                                    </div>
                                    <div style="color:#8FA0B8; font-size:12.5px;">
                                        {escape(str(item["updated_at"]))}
                                    </div>
                                </div>
                                <div style="margin-top:9px; color:#C6D0DF;">
                                    {escape(str(item["description"] or ""))}
                                </div>
                            </div>
                        </div>
                        """

                    st.html(f'<div class="panel">{timeline_html}</div>')
                else:
                    st.info("No tracking history is available for this parcel.")


# =========================================================
# PARCEL MANAGEMENT
# =========================================================

elif selected_page == "Parcels":

    page_header(
        "Parcel management",
        "Browse every shipment, filter by status and update parcel movement in real time.",
    )

    # Search/filter controls
    branches_filter = get_branches()
    agents_filter = get_agents()
    f1, f2, f3 = st.columns([2.2, 1, 1])
    with f1:
        parcel_search = st.text_input("Search parcels", placeholder="Tracking ID, sender, receiver or phone", key="parcel_search")
    with f2:
        parcel_status_filter = st.selectbox("Status", ["All", *VALID_STATUSES], key="parcel_status_filter")
    with f3:
        if st.button("↻  Refresh", use_container_width=True):
            st.rerun()

    ff1, ff2, ff3, ff4 = st.columns(4)
    branch_map = {"All branches": None, **{f'{b["branch_code"]} • {b["branch_name"]}': b["id"] for b in branches_filter}}
    agent_map = {"All agents": None, **{f'{a["name"]} • {a["phone"] or "No phone"}': a["id"] for a in agents_filter}}
    with ff1:
        parcel_branch_filter = st.selectbox("Branch", list(branch_map), key="parcel_branch_filter")
    with ff2:
        parcel_agent_filter = st.selectbox("Delivery agent", list(agent_map), key="parcel_agent_filter")
    with ff3:
        parcel_start = st.date_input("Booked from", value=None, key="parcel_start")
    with ff4:
        parcel_end = st.date_input("Booked to", value=None, key="parcel_end")

    if parcel_start and parcel_end and parcel_start > parcel_end:
        st.warning("Booked-from date must be before or equal to booked-to date.")

    parcels = get_all_parcels(
        search_text=parcel_search, status_filter=parcel_status_filter,
        branch_id=branch_map[parcel_branch_filter], agent_id=agent_map[parcel_agent_filter],
        start_date=parcel_start, end_date=parcel_end if parcel_start and parcel_end and parcel_start <= parcel_end else None,
    )

    # Summary row
    total_found = len(parcels)
    delivered_found = sum(1 for p in parcels if p["status"] == "Delivered")
    transit_found = sum(1 for p in parcels if p["status"] == "In Transit")
    delayed_found = sum(1 for p in parcels if p["status"] == "Delayed")

    s1, s2, s3, s4 = st.columns(4)
    with s1:
        st.html(stat_card("📦", "Showing", total_found, "#F5A524", "rgba(245,165,36,.14)"))
    with s2:
        st.html(stat_card("✅", "Delivered", delivered_found, "#2DD4BF", "rgba(45,212,191,.14)"))
    with s3:
        st.html(stat_card("🚚", "In transit", transit_found, "#60A5FA", "rgba(96,165,250,.14)"))
    with s4:
        st.html(stat_card("⚠️", "Delayed", delayed_found, "#F87171", "rgba(248,113,113,.14)"))

    section(
        "All parcels",
        f"{total_found} parcel(s) match the current search and filter."
    )

    if not parcels:
        st.html(
            '<div class="panel" style="color:#8FA0B8;">'
            'No parcels found. Try a different search or status filter.'
            '</div>'
        )
    else:
        rows = ""
        for parcel in parcels:
            rows += (
                "<tr>"
                f'<td class="track-id">{escape(str(parcel["tracking_id"]))}</td>'
                f'<td>{escape(str(parcel["sender_name"]))}</td>'
                f'<td>{escape(str(parcel["receiver_name"]))}</td>'
                f'<td>{escape(str(parcel["parcel_type"]))}</td>'
                f'<td>{escape(str(parcel["current_branch"] or "-"))}</td>'
                f'<td>{status_pill(parcel["status"])}</td>'
                f'<td>{escape(str(parcel["expected_delivery_date"] or "-"))}</td>'
                "</tr>"
            )

        st.html(
            '<div class="panel" style="padding:8px 8px; overflow-x:auto;">'
            '<table class="cx-table">'
            "<thead><tr>"
            "<th>Tracking ID</th>"
            "<th>Sender</th>"
            "<th>Receiver</th>"
            "<th>Type</th>"
            "<th>Current branch</th>"
            "<th>Status</th>"
            "<th>Expected delivery</th>"
            "</tr></thead>"
            f"<tbody>{rows}</tbody>"
            "</table></div>"
        )

        section(
            "Update parcel",
            "Select a parcel below to change its status. Each update creates a tracking-history entry."
        )

        parcel_labels = {
            f'{p["tracking_id"]} • {p["sender_name"]} → {p["receiver_name"]} • {p["status"]}': p
            for p in parcels
        }

        selected_label = st.selectbox(
            "Select parcel",
            list(parcel_labels.keys()),
            key="parcel_to_update",
        )
        selected_parcel = parcel_labels[selected_label]

        detail_left, detail_right = st.columns([1.15, 1])

        with detail_left:
            st.html(
                f"""
                <div class="panel">
                    <div style="color:#8FA0B8; font-size:13px;">Selected tracking ID</div>
                    <div class="ticket" style="margin-top:10px;">
                        <div class="id">{escape(str(selected_parcel["tracking_id"]))}</div>
                    </div>
                    <div class="sys-row">
                        <span class="k">Sender</span>
                        <span class="v">{escape(str(selected_parcel["sender_name"]))}</span>
                    </div>
                    <div class="sys-row">
                        <span class="k">Receiver</span>
                        <span class="v">{escape(str(selected_parcel["receiver_name"]))}</span>
                    </div>
                    <div class="sys-row">
                        <span class="k">Current status</span>
                        <span class="v">{status_pill(selected_parcel["status"])}</span>
                    </div>
                    <div class="sys-row">
                        <span class="k">Current branch</span>
                        <span class="v">{escape(str(selected_parcel["current_branch"] or "-"))}</span>
                    </div>
                    <div class="sys-row">
                        <span class="k">Destination</span>
                        <span class="v">{escape(str(selected_parcel["destination_branch"] or "-"))}</span>
                    </div>
                </div>
                """
            )

        with detail_right:
            with st.container(border=True):
                new_status = st.selectbox(
                    "New status",
                    list(VALID_STATUSES),
                    index=list(VALID_STATUSES).index(selected_parcel["status"]),
                    key=f"new_status_{selected_parcel['id']}",
                )

                branches_for_update = get_branches()
                branch_labels = {
                    f'{b["branch_code"]} • {b["branch_name"]} • {b["city"]}': b["id"]
                    for b in branches_for_update
                }

                current_branch_id = selected_parcel["current_branch_id"]
                current_branch_label = next(
                    (
                        label
                        for label, branch_id in branch_labels.items()
                        if branch_id == current_branch_id
                    ),
                    list(branch_labels.keys())[0] if branch_labels else None,
                )

                selected_branch_label = None

                if new_status == "Delivered":
                    st.info("Delivered parcels are automatically moved to the destination branch.")
                elif branch_labels:
                    selected_branch_label = st.selectbox(
                        "Current branch",
                        list(branch_labels.keys()),
                        index=(
                            list(branch_labels.keys()).index(current_branch_label)
                            if current_branch_label in branch_labels
                            else 0
                        ),
                        key=f"branch_{selected_parcel['id']}",
                    )

                update_note = st.text_area(
                    "Update note",
                    placeholder="Optional note for tracking history",
                    height=95,
                    key=f"update_note_{selected_parcel['id']}",
                )

                update_clicked = st.button(
                    "🔄  Update parcel status",
                    type="primary",
                    use_container_width=True,
                    key=f"update_button_{selected_parcel['id']}",
                )

                if update_clicked:
                    if new_status == selected_parcel["status"] and new_status != "Delivered":
                        st.warning("Choose a different status before updating.")
                    else:
                        try:
                            branch_id = (
                                None
                                if new_status == "Delivered"
                                else branch_labels.get(selected_branch_label)
                            )

                            result = update_parcel_status(
                                parcel_id=selected_parcel["id"],
                                new_status=new_status,
                                current_branch_id=branch_id,
                                description=update_note,
                            )

                            st.success(
                                f'{result["tracking_id"]} updated to {result["status"]}. '
                                "Tracking history has been recorded."
                            )
                            audit_current_user("Parcel status updated", "Parcel", selected_parcel["id"], f"{result['tracking_id']} → {result['status']}")
                            st.rerun()

                        except Exception as error:
                            st.error(f"Could not update parcel: {error}")


# =========================================================
# BRANCHES
# =========================================================

elif selected_page == "Branches":
    page_header("Branch management","Manage CourierX hubs, service locations and contact details.")
    branches=get_branches()
    c1,c2,c3=st.columns(3)
    c1.html(stat_card("🏢","Total branches",len(branches),"#F5A524","rgba(245,165,36,.14)"))
    c2.html(stat_card("📍","Cities covered",len({b["city"] for b in branches}),"#60A5FA","rgba(96,165,250,.14)"))
    c3.html(stat_card("🚴","Active agents",sum(a["status"]=="Active" for a in get_agents()),"#2DD4BF","rgba(45,212,191,.14)"))
    tab1,tab2,tab3=st.tabs(["📋 Directory","➕ Add branch","✏️ Edit branch"])
    with tab1:
        if branches:
            rows="".join(f"<tr><td class='track-id'>{escape(str(b['branch_code']))}</td><td>{escape(str(b['branch_name']))}</td><td>{escape(str(b['city']))}</td><td>{escape(str(b['state']))}</td><td>{escape(str(b['address'] or '-'))}</td><td>{escape(str(b['phone'] or '-'))}</td></tr>" for b in branches)
            st.html(f'<div class="panel" style="overflow-x:auto"><table class="cx-table"><thead><tr><th>Code</th><th>Branch</th><th>City</th><th>State</th><th>Address</th><th>Phone</th></tr></thead><tbody>{rows}</tbody></table></div>')
        else: st.info("No branches available.")
    with tab2:
        with st.form("add_branch"):
            a,b=st.columns(2)
            code=a.text_input("Branch code",placeholder="BR-KAN-001"); name=a.text_input("Branch name"); city=a.text_input("City")
            state=b.text_input("State"); phone=b.text_input("Phone"); address=b.text_input("Address")
            if st.form_submit_button("➕ Add branch",type="primary",use_container_width=True):
                if not code.strip() or not name.strip() or not city.strip() or not state.strip(): st.error("Code, name, city and state are required.")
                else:
                    try: add_branch(code,name,city,state,address,phone); st.success("Branch added."); audit_current_user("Branch added", "Branch", None, f"{code} • {name}"); st.rerun()
                    except Exception as e: st.error(f"Could not add branch: {e}")
    with tab3:
        if branches:
            mp={f"{b['branch_code']} • {b['branch_name']} • {b['city']}":b for b in branches}; b=mp[st.selectbox("Select branch",list(mp))]
            with st.form("edit_branch"):
                a,c=st.columns(2); code=a.text_input("Branch code",value=b["branch_code"]); name=a.text_input("Branch name",value=b["branch_name"]); city=a.text_input("City",value=b["city"]); state=c.text_input("State",value=b["state"]); phone=c.text_input("Phone",value=b["phone"] or ""); address=c.text_input("Address",value=b["address"] or "")
                if st.form_submit_button("💾 Save changes",type="primary",use_container_width=True):
                    try: update_branch(b["id"],code,name,city,state,address,phone); st.success("Branch updated."); audit_current_user("Branch updated", "Branch", b["id"], f"{code} • {name}"); st.rerun()
                    except Exception as e: st.error(f"Could not update branch: {e}")
            if st.button("🗑️ Delete selected branch",use_container_width=True):
                try: delete_branch(b["id"]); st.success("Branch deleted."); audit_current_user("Branch deleted", "Branch", b["id"], b["branch_name"]); st.rerun()
                except Exception as e: st.error(str(e))
        else: st.info("Add a branch first.")

# =========================================================
# DELIVERY AGENTS
# =========================================================

elif selected_page == "Delivery Agents":
    page_header("Delivery agents","Manage agents, branch assignments and parcel workload.")
    agents=get_agents(); branches=get_branches(); parcels=get_all_parcels()
    c1,c2,c3,c4=st.columns(4)
    c1.html(stat_card("🚴","Total agents",len(agents),"#F5A524","rgba(245,165,36,.14)")); c2.html(stat_card("🟢","Active",sum(a["status"]=="Active" for a in agents),"#2DD4BF","rgba(45,212,191,.14)")); c3.html(stat_card("📦","Assigned",sum(a["assigned_parcels"] or 0 for a in agents),"#60A5FA","rgba(96,165,250,.14)")); c4.html(stat_card("✅","Delivered",sum(a["delivered_parcels"] or 0 for a in agents),"#A78BFA","rgba(167,139,250,.14)"))
    t1,t2,t3=st.tabs(["🚴 Agents","➕ Add agent","📦 Assign parcel"])
    with t1:
        if agents:
            rows="".join(f"<tr><td>{escape(str(a['name']))}</td><td>{escape(str(a['phone'] or '-'))}</td><td>{escape(str(a['branch_name'] or '-'))}</td><td>{a['assigned_parcels'] or 0}</td><td>{a['delivered_parcels'] or 0}</td><td>{escape(str(a['status']))}</td></tr>" for a in agents)
            st.html(f'<div class="panel" style="overflow-x:auto"><table class="cx-table"><thead><tr><th>Name</th><th>Phone</th><th>Branch</th><th>Assigned</th><th>Delivered</th><th>Status</th></tr></thead><tbody>{rows}</tbody></table></div>')
            mp={f"{a['name']} • {a['phone'] or 'No phone'}":a for a in agents}; a=mp[st.selectbox("Select agent to edit",list(mp))]
            with st.form("edit_agent"):
                x,y=st.columns(2); name=x.text_input("Name",value=a["name"]); phone=x.text_input("Phone",value=a["phone"] or "")
                bm={f"{b['branch_code']} • {b['branch_name']} • {b['city']}":b["id"] for b in branches}; keys=["Unassigned",*bm]; cur=next((k for k,v in bm.items() if v==a["branch_id"]),"Unassigned"); branch=y.selectbox("Branch",keys,index=keys.index(cur)); status=y.selectbox("Status",["Active","Inactive"],index=0 if a["status"]=="Active" else 1)
                if st.form_submit_button("💾 Save agent",type="primary",use_container_width=True):
                    try: update_agent(a["id"],name,phone,bm.get(branch),status); st.success("Agent updated."); audit_current_user("Agent updated", "Agent", a["id"], name); st.rerun()
                    except Exception as e: st.error(str(e))
            if st.button("🗑️ Delete selected agent",use_container_width=True): delete_agent(a["id"]); st.rerun()
        else: st.info("No delivery agents yet.")
    with t2:
        with st.form("add_agent"):
            x,y=st.columns(2); name=x.text_input("Agent name"); phone=x.text_input("Phone"); bm={f"{b['branch_code']} • {b['branch_name']} • {b['city']}":b["id"] for b in branches}; branch=y.selectbox("Branch",["Unassigned",*bm])
            if st.form_submit_button("➕ Add agent",type="primary",use_container_width=True):
                if not name.strip(): st.error("Agent name is required.")
                else: add_agent(name,phone,bm.get(branch)); st.success("Agent added."); audit_current_user("Agent added", "Agent", None, name); st.rerun()
    with t3:
        active=[a for a in agents if a["status"]=="Active"]
        if not parcels: st.info("Book a parcel first.")
        elif not active: st.warning("Add an active delivery agent first.")
        else:
            pm={f"{p['tracking_id']} • {p['sender_name']} → {p['receiver_name']}":p for p in parcels}; am={f"{a['name']} • {a['branch_name'] or 'Unassigned'}":a["id"] for a in active}; psel=pm[st.selectbox("Parcel",list(pm))]; choice=st.selectbox("Delivery agent",["Unassigned",*am])
            st.caption(f"Current agent: {psel['agent_name'] or 'Unassigned'}")
            if st.button("📦 Assign agent",type="primary",use_container_width=True): assign_parcel_to_agent(psel["id"],am.get(choice)); st.success("Assignment updated."); audit_current_user("Agent assigned", "Parcel", psel["id"], f"{psel['tracking_id']} → {choice}"); st.rerun()

# =========================================================
# ANALYTICS
# =========================================================

elif selected_page == "Analytics":
    page_header("Analytics", "Monitor parcel volume, delivery performance and revenue.")
    analytics_branches = get_branches()
    af1, af2, af3 = st.columns(3)
    with af1:
        analytics_start = st.date_input("From date", value=None, key="analytics_start")
    with af2:
        analytics_end = st.date_input("To date", value=None, key="analytics_end")
    with af3:
        analytics_branch_map = {"All branches": None, **{f'{b["branch_code"]} • {b["branch_name"]}': b["id"] for b in analytics_branches}}
        analytics_branch = st.selectbox("Branch scope", list(analytics_branch_map), key="analytics_branch")

    valid_dates = not (analytics_start and analytics_end and analytics_start > analytics_end)
    if not valid_dates:
        st.warning("From date must be before or equal to To date.")
    x = get_analytics_summary(
        start_date=analytics_start, end_date=analytics_end if valid_dates else None,
        branch_id=analytics_branch_map[analytics_branch]
    )
    rate = (x["delivered"] / x["total"] * 100) if x["total"] else 0
    avg_charge = x["revenue"] / x["total"] if x["total"] else 0
    a,b,c,d,e = st.columns(5)
    a.html(stat_card("📦", "Total parcels", x["total"], "#F5A524", "rgba(245,165,36,.14)"))
    b.html(stat_card("🎯", "Delivery rate", f"{rate:.1f}%", "#2DD4BF", "rgba(45,212,191,.14)"))
    c.html(stat_card("💰", "Revenue", f"₹{x['revenue']:,.0f}", "#60A5FA", "rgba(96,165,250,.14)"))
    d.html(stat_card("⚠️", "Delayed", x["delayed"], "#F87171", "rgba(248,113,113,.14)"))
    e.html(stat_card("₹", "Avg. charge", f"₹{avg_charge:,.0f}", "#A78BFA", "rgba(167,139,250,.14)"))

    l,r = st.columns(2)
    with l:
        section("Parcel status distribution")
        df_status = dataframe_from_rows(x["by_status"])
        if not df_status.empty:
            st.bar_chart(df_status.set_index("status")["count"], use_container_width=True)
        else: st.info("No parcel data for this scope.")
    with r:
        section("Top destinations")
        df_dest = dataframe_from_rows(x["by_branch"]).head(8)
        if not df_dest.empty:
            st.bar_chart(df_dest.set_index("branch_name")["count"], use_container_width=True)
        else: st.info("No destination data for this scope.")

    l,r = st.columns(2)
    with l:
        section("Parcel booking trend")
        df_daily = dataframe_from_rows(x["daily"])
        if not df_daily.empty:
            df_daily["report_date"] = pd.to_datetime(df_daily["report_date"])
            st.line_chart(df_daily.set_index("report_date")["count"], use_container_width=True)
        else: st.info("No daily booking data for this scope.")
    with r:
        section("Agent workload")
        df_agents = dataframe_from_rows(x["by_agent"]).head(10)
        if not df_agents.empty:
            st.bar_chart(df_agents.set_index("agent_name")[["assigned", "delivered"]], use_container_width=True)
        else: st.info("No agent workload data for this scope.")

    section("Operational snapshot")
    a,b,c,d = st.columns(4)
    a.html(f'<div class="panel"><div style="color:#8FA0B8">Booked</div><div style="font-size:30px;font-weight:800;margin-top:8px">{x["booked"]}</div></div>')
    b.html(f'<div class="panel"><div style="color:#8FA0B8">In transit</div><div style="font-size:30px;font-weight:800;margin-top:8px">{x["transit"]}</div></div>')
    c.html(f'<div class="panel"><div style="color:#8FA0B8">Branches in network</div><div style="font-size:30px;font-weight:800;margin-top:8px">{len(analytics_branches)}</div></div>')
    d.html(f'<div class="panel"><div style="color:#8FA0B8">Active agents</div><div style="font-size:30px;font-weight:800;margin-top:8px">{sum(a["status"]=="Active" for a in get_agents())}</div></div>')


# =========================================================
# NOTIFICATIONS
# =========================================================

elif selected_page == "Notifications":
    page_header("Notification center", "Operational alerts for delayed, unassigned and completed shipments.")
    items = get_notification_items(40)
    danger = sum(x["level"] == "danger" for x in items)
    warning = sum(x["level"] == "warning" for x in items)
    success = sum(x["level"] == "success" for x in items)
    n1,n2,n3,n4 = st.columns(4)
    n1.html(stat_card("🔔", "Total alerts", len(items), "#60A5FA", "rgba(96,165,250,.14)"))
    n2.html(stat_card("🚨", "Attention needed", danger, "#F87171", "rgba(248,113,113,.14)"))
    n3.html(stat_card("⚠️", "Warnings", warning, "#F5A524", "rgba(245,165,36,.14)"))
    n4.html(stat_card("✅", "Completed", success, "#2DD4BF", "rgba(45,212,191,.14)"))
    if not items:
        st.success("No operational notifications right now. CourierX is clear.")
    else:
        for item in items:
            tint = {"danger":"rgba(248,113,113,.10)","warning":"rgba(245,165,36,.10)","success":"rgba(45,212,191,.10)"}.get(item["level"], "rgba(96,165,250,.10)")
            border = {"danger":"rgba(248,113,113,.28)","warning":"rgba(245,165,36,.28)","success":"rgba(45,212,191,.28)"}.get(item["level"], "rgba(96,165,250,.28)")
            st.html(f"""<div class="panel" style="margin-bottom:10px;background:{tint};border-color:{border};display:flex;gap:14px;align-items:flex-start;"><div style="font-size:24px">{item['icon']}</div><div><div style="font-weight:800;font-size:16px">{escape(item['title'])}</div><div style="color:#AAB7C9;margin-top:4px">{escape(item['message'])}</div><div style="color:#60A5FA;margin-top:7px;font-size:12px">Tracking: {escape(item['tracking_id'])}</div></div></div>""")

# =========================================================
# GLOBAL SEARCH
# =========================================================

elif selected_page == "Global Search":
    page_header("Global parcel search", "Search across tracking IDs, customers, phones, branches and delivery agents.")
    query = st.text_input("Search CourierX", placeholder="Try CRX-2026-000001, sender name, phone, branch or agent", key="global_search_query")
    if query.strip():
        results = global_parcel_search(query)
        st.caption(f"{len(results)} result(s) found")
        if not results:
            st.info("No matching parcel was found.")
        else:
            for row in results:
                color, tint = STATUS_STYLES.get(row["status"], ("#8FA0B8", "rgba(143,160,184,.14)"))
                c1, c2 = st.columns([5,1])
                with c1:
                    st.html(f"""<div class="panel" style="margin-bottom:10px"><div style="display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap"><div><div class="track-id" style="font-size:18px">{escape(row['tracking_id'])}</div><div style="margin-top:7px;color:#AAB7C9">{escape(row['sender_name'])} → {escape(row['receiver_name'])}</div></div><div class="pill" style="color:{color};background:{tint}">{escape(row['status'])}</div></div><div style="margin-top:12px;color:#8FA0B8;font-size:13px">{escape(row['booking_branch'] or '-')} → {escape(row['destination_branch'] or '-')} • Agent: {escape(row['agent_name'] or 'Unassigned')}</div></div>""")
                with c2:
                    if st.button("Track", key=f"global_track_{row['id']}", use_container_width=True):
                        st.session_state.tracking_search = row["tracking_id"]
                        st.session_state.page = "Track Parcel"
                        st.rerun()

# =========================================================
# AUDIT LOG
# =========================================================

elif selected_page == "Audit Log":
    if user.get("role") != "Admin":
        st.error("Admin access is required for Audit Log.")
        st.stop()
    page_header("Audit log", "Review important user and operational actions performed inside CourierX.")
    logs = get_audit_logs(300)
    if not logs:
        st.info("No audit events recorded yet. Actions will appear here as users operate the system.")
    else:
        audit_df = dataframe_from_rows(logs)
        display_cols = [c for c in ["created_at","username","action","entity_type","entity_id","details"] if c in audit_df.columns]
        st.dataframe(audit_df[display_cols], use_container_width=True, hide_index=True)
        st.download_button("⬇️ Download audit log CSV", audit_df.to_csv(index=False).encode("utf-8"), "courierx_audit_log.csv", "text/csv", use_container_width=True)

# =========================================================
# USER MANAGEMENT
# =========================================================

elif selected_page == "User Management":
    if user.get("role") != "Admin":
        st.error("Admin access is required for User Management.")
        st.stop()

    page_header("User management", "Create staff accounts, control access and manage account passwords.")
    users = get_users()

    active_count = sum(row["status"] == "Active" for row in users)
    admin_count = sum(row["role"] == "Admin" for row in users)
    u1, u2, u3 = st.columns(3)
    u1.html(stat_card("👥", "Total users", len(users), "#60A5FA", "rgba(96,165,250,.14)"))
    u2.html(stat_card("🟢", "Active users", active_count, "#2DD4BF", "rgba(45,212,191,.14)"))
    u3.html(stat_card("🛡️", "Administrators", admin_count, "#A78BFA", "rgba(167,139,250,.14)"))

    tab_add, tab_manage = st.tabs(["➕ Add user", "⚙️ Manage users"])

    with tab_add:
        with st.container(border=True):
            section("Create a new account", "Passwords require at least 8 characters and one number.")
            with st.form("add_user_form"):
                c1, c2 = st.columns(2)
                username_new = c1.text_input("Username *", placeholder="e.g. staff01")
                full_name_new = c2.text_input("Full name *", placeholder="Staff member name")
                c3, c4 = st.columns(2)
                password_new = c3.text_input("Temporary password *", type="password", placeholder="Minimum 8 chars + number")
                confirm_new = c4.text_input("Confirm password *", type="password")
                c5, c6 = st.columns(2)
                role_new = c5.selectbox("Role", ["Staff", "Admin"])
                status_new = c6.selectbox("Status", ["Active", "Inactive"])
                create_clicked = st.form_submit_button("👤 Create user", type="primary", use_container_width=True)
                if create_clicked:
                    if password_new != confirm_new:
                        st.error("Passwords do not match.")
                    else:
                        try:
                            add_user(username_new, password_new, full_name_new, role_new, status_new)
                            st.success(f"User '{username_new.strip()}' created successfully.")
                            audit_current_user("User created", "User", None, username_new.strip())
                            st.rerun()
                        except Exception as exc:
                            st.error(str(exc))

    with tab_manage:
        if not users:
            st.info("No users found.")
        else:
            table_rows = "".join(
                f"<tr><td>{escape(str(row['username']))}</td><td>{escape(str(row['full_name']))}</td>"
                f"<td>{escape(str(row['role']))}</td><td>{escape(str(row['status']))}</td>"
                f"<td>{escape(str(row['last_login'] or 'Never'))}</td></tr>"
                for row in users
            )
            st.html('<div class="panel" style="overflow-x:auto"><table class="cx-table"><thead>'
                    '<tr><th>Username</th><th>Full name</th><th>Role</th><th>Status</th><th>Last login</th></tr>'
                    f'</thead><tbody>{table_rows}</tbody></table></div>')

            user_map = {f"{row['username']} • {row['full_name']}": row for row in users}
            selected_user = user_map[st.selectbox("Select user", list(user_map), key="manage_user_select")]

            with st.form("edit_user_form"):
                e1, e2 = st.columns(2)
                edit_name = e1.text_input("Full name", value=selected_user["full_name"])
                edit_role = e2.selectbox("Role", ["Staff", "Admin"], index=0 if selected_user["role"] == "Staff" else 1)
                edit_status = st.selectbox("Status", ["Active", "Inactive"], index=0 if selected_user["status"] == "Active" else 1)
                save_user = st.form_submit_button("💾 Save account", type="primary", use_container_width=True)
                if save_user:
                    try:
                        if selected_user["id"] == user.get("id") and edit_status == "Inactive":
                            raise ValueError("You cannot deactivate the account you are currently using.")
                        update_user(selected_user["id"], edit_name, edit_role, edit_status)
                        st.success("User account updated.")
                        audit_current_user("User account updated", "User", selected_user["id"], selected_user["username"])
                        if selected_user["id"] == user.get("id"):
                            st.session_state.user["full_name"] = edit_name.strip()
                            st.session_state.user["role"] = edit_role
                        st.rerun()
                    except Exception as exc:
                        st.error(str(exc))

            section("Reset password", "Use this when a staff member needs a new login password.")
            with st.form("reset_password_form"):
                p1, p2 = st.columns(2)
                new_password = p1.text_input("New password", type="password", placeholder="Minimum 8 chars + number")
                confirm_password = p2.text_input("Confirm new password", type="password")
                reset_clicked = st.form_submit_button("🔑 Reset password", use_container_width=True)
                if reset_clicked:
                    if new_password != confirm_password:
                        st.error("Passwords do not match.")
                    else:
                        try:
                            reset_user_password(selected_user["id"], new_password)
                            st.success("Password reset successfully.")
                            audit_current_user("Password reset", "User", selected_user["id"], selected_user["username"])
                        except Exception as exc:
                            st.error(str(exc))

            if selected_user["username"].lower() != "admin" and selected_user["id"] != user.get("id"):
                if st.button("🗑️ Delete selected user", use_container_width=True):
                    try:
                        delete_user(selected_user["id"], user.get("id"))
                        st.success("User deleted.")
                        audit_current_user("User deleted", "User", selected_user["id"], selected_user["username"])
                        st.rerun()
                    except Exception as exc:
                        st.error(str(exc))

# =========================================================
# REPORTS
# =========================================================

elif selected_page == "Reports":
    page_header("Reports & exports", "Generate operational parcel reports and download them as CSV, Excel or PDF.")
    report_branches = get_branches()
    report_agents = get_agents()
    r1,r2,r3,r4 = st.columns(4)
    with r1:
        report_status = st.selectbox("Status", ["All", *VALID_STATUSES], key="report_status")
    with r2:
        report_branch_map = {"All branches": None, **{f'{b["branch_code"]} • {b["branch_name"]}': b["id"] for b in report_branches}}
        report_branch = st.selectbox("Branch", list(report_branch_map), key="report_branch")
    with r3:
        report_agent_map = {"All agents": None, **{f'{a["name"]} • {a["phone"] or "No phone"}': a["id"] for a in report_agents}}
        report_agent = st.selectbox("Delivery agent", list(report_agent_map), key="report_agent")
    with r4:
        report_start = st.date_input("From date", value=None, key="report_start")
    report_end = st.date_input("To date", value=None, key="report_end")
    report_valid_dates = not (report_start and report_end and report_start > report_end)
    if not report_valid_dates:
        st.warning("From date must be before or equal to To date.")

    rows = get_report_rows(
        report_status, report_branch_map[report_branch], report_agent_map[report_agent],
        report_start, report_end if report_valid_dates else None
    )
    df = dataframe_from_rows(rows)
    st.html(stat_card("📑", "Report rows", len(df), "#F5A524", "rgba(245,165,36,.14)"))
    if df.empty:
        st.info("No parcel records match these filters.")
    else:
        st.dataframe(df, use_container_width=True, hide_index=True)
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        c1,c2,c3 = st.columns(3)
        with c1:
            st.download_button("⬇️  Download CSV", df.to_csv(index=False).encode("utf-8"), f"courierx_report_{stamp}.csv", "text/csv", type="primary", use_container_width=True)
        with c2:
            st.download_button("📊  Download Excel", build_excel_report(df), f"courierx_report_{stamp}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
        with c3:
            st.download_button("📄  Download PDF", build_pdf_report(df), f"courierx_report_{stamp}.pdf", "application/pdf", use_container_width=True)

else:
    page_header("CourierX","Courier & Parcel Delivery Tracking System")
    st.info("Select a module from the sidebar.")


# =========================================================
# FOOTER
# =========================================================

st.html(
    """
    <div class="footer">
        CourierX • Courier & Parcel Delivery Tracking System<br>
        Smart logistics management platform
    </div>
    """
)