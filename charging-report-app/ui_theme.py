"""Website look: Helio green theme, branded header banner, cleaner page chrome.

Every page calls  ui_theme.setup(page_title, heading, subtitle)  as its first Streamlit command.
Colours and fonts live in .streamlit/config.toml; this file adds the banner and a few CSS touches.
"""
import base64
from functools import lru_cache
from pathlib import Path

import streamlit as st

ASSETS = Path(__file__).resolve().parent / "assets"
GREEN = "#004743"          # brand green taken from the logo
GREEN_DARK = "#00302D"
ACCENT = "#1E8C7C"
TINT = "#E6F1EF"

CSS = f"""
<style>
#MainMenu, footer {{visibility: hidden;}}
.block-container {{padding-top: 2.2rem; max-width: 1100px;}}

.helio-banner {{
  display: flex; align-items: center; gap: 28px;
  background: linear-gradient(120deg, {GREEN_DARK} 0%, {GREEN} 55%, {ACCENT} 130%);
  border-radius: 14px; padding: 22px 30px; margin-bottom: 1.4rem;
  box-shadow: 0 2px 10px rgba(0,71,67,.18);
}}
.helio-banner img {{height: 52px; flex: none;}}
.helio-banner .sep {{width: 1px; align-self: stretch; background: rgba(255,255,255,.28);}}
.helio-banner .t {{color: #fff; font-size: 1.55rem; font-weight: 700; line-height: 1.2;}}
.helio-banner .s {{color: rgba(255,255,255,.82); font-size: .95rem; margin-top: 4px;}}
@media (max-width: 700px) {{
  .helio-banner {{flex-direction: column; align-items: flex-start; gap: 12px; padding: 18px;}}
  .helio-banner .sep {{display: none;}}
}}

/* section headings get a green accent bar */
h3 {{border-left: 5px solid {GREEN}; padding-left: 12px !important; margin-top: 1.4rem;}}

/* buttons */
.stButton > button, .stDownloadButton > button {{border-radius: 8px; font-weight: 600;}}
.stDownloadButton > button {{background: {ACCENT}; color: #fff; border: 0;}}
.stDownloadButton > button:hover {{background: {GREEN}; color: #fff;}}

/* upload box, expanders, tables */
[data-testid="stFileUploaderDropzone"] {{border: 2px dashed {ACCENT}; background: {TINT}; border-radius: 12px;}}
[data-testid="stExpander"] {{border-radius: 10px; border-color: #cfe0dd;}}
[data-testid="stSidebar"] [data-testid="stSidebarNav"] a {{border-radius: 8px;}}
</style>
"""


@lru_cache(maxsize=1)
def _logo_data_uri():
    path = ASSETS / "helio_logo_white.png"
    if not path.exists():
        return ""
    return "data:image/png;base64," + base64.b64encode(path.read_bytes()).decode()


def setup(page_title, heading, subtitle="", admin=False):
    icon = ASSETS / "helio_logo_square.png"
    st.set_page_config(page_title=page_title, page_icon=str(icon) if icon.exists() else "🔋", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    logo = _logo_data_uri()
    img = f'<img src="{logo}" alt="helio"><div class="sep"></div>' if logo else ""
    st.markdown(f'<div class="helio-banner">{img}<div><div class="t">{heading}</div>'
                f'<div class="s">{subtitle}</div></div></div>', unsafe_allow_html=True)
    if not admin:
        import admin_store
        admin_store.enforce_pause_and_notice()


DEFAULT_TIMEZONE = "Asia/Dhaka"       # used for the report stamp when the browser does not report its time zone


def browser_timezone():
    """Time zone of the person using the page (e.g. 'Asia/Dhaka'); falls back to DEFAULT_TIMEZONE."""
    try:
        return st.context.timezone or DEFAULT_TIMEZONE
    except Exception:
        return DEFAULT_TIMEZONE
