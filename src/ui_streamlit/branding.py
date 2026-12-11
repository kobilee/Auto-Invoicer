"""
Porta Mini Storage look and feel shared by every page.

Colours and fonts live in .streamlit/config.toml; this module adds the logo, the page
header and the few touches the theme can't express (button lettering, the red top rule,
the step indicator on Home).
"""
import html
import os

import streamlit as st

BRAND_RED = "#C22530"
BRAND_NAVY = "#1C244B"
APP_NAME = "Porta Mini Invoicing"

_ASSETS = os.path.join(os.path.dirname(__file__), "assets")
LOGO_PATH = os.path.join(_ASSETS, "logo.svg")
ICON_PATH = os.path.join(_ASSETS, "icon.svg")

_CSS = f"""
<style>
/* Thin brand-red rule across the top, like the site's header accent. */
[data-testid="stHeader"] {{ border-top: 4px solid {BRAND_RED}; }}

/* Buttons read like the site's "REQUEST A QUOTE" call to action. */
.stButton button, .stFormSubmitButton button, .stDownloadButton button {{
    text-transform: uppercase;
    letter-spacing: 0.04em;
    font-weight: 800;
    font-size: 0.85rem;
}}

/* Logo: Streamlit caps it at 2rem, too small for the STORAGE line. */
[data-testid="stSidebarLogo"] {{ height: 3.25rem; max-width: 13rem; }}
[data-testid="stSidebarHeader"] {{ height: auto; padding-top: 1.25rem; padding-bottom: 0.5rem; }}

/* Sidebar navigation: bold, with the current page marked in red. */
[data-testid="stSidebarNav"] a span {{ font-weight: 700; }}
[data-testid="stSidebarNav"] a[aria-current="page"] {{
    box-shadow: inset 3px 0 0 {BRAND_RED};
}}
[data-testid="stSidebarNav"] a[aria-current="page"] span {{ color: {BRAND_RED}; }}

/* Page header */
.pm-eyebrow {{
    color: {BRAND_RED};
    font-weight: 800;
    font-size: 0.78rem;
    letter-spacing: 0.14em;
    text-transform: uppercase;
    margin-bottom: -0.6rem;
}}

/* Step indicator on Home */
.pm-steps {{ display: flex; gap: 0.5rem; margin: 0.25rem 0 1.25rem; flex-wrap: wrap; }}
.pm-step {{
    display: flex; align-items: center; gap: 0.5rem;
    padding: 0.4rem 0.85rem 0.4rem 0.45rem;
    border-radius: 999px;
    background: #F3F5F8; color: #777777;
    font-weight: 700; font-size: 0.85rem;
}}
.pm-step .pm-num {{
    display: inline-flex; align-items: center; justify-content: center;
    width: 1.5rem; height: 1.5rem; border-radius: 50%;
    background: #FFFFFF; border: 1px solid #DDE2E9;
    font-size: 0.75rem; font-weight: 800;
}}
.pm-step.pm-done {{ color: {BRAND_NAVY}; }}
.pm-step.pm-done .pm-num {{ background: {BRAND_NAVY}; border-color: {BRAND_NAVY}; color: #FFFFFF; }}
.pm-step.pm-current {{ background: {BRAND_RED}; color: #FFFFFF; }}
.pm-step.pm-current .pm-num {{ background: #FFFFFF; border-color: #FFFFFF; color: {BRAND_RED}; }}
</style>
"""


def page_setup(title, subtitle=None, layout="centered"):
    """Sets the tab title and icon, shows the logo and the branded page header."""
    st.set_page_config(page_title=f"{title} · {APP_NAME}", page_icon=ICON_PATH, layout=layout)
    st.logo(LOGO_PATH, size="large", icon_image=ICON_PATH)
    st.html(_CSS)
    st.html('<div class="pm-eyebrow">Porta Mini Storage · Invoicing</div>')
    st.title(title, anchor=False)
    if subtitle:
        st.caption(subtitle)


def steps(labels, current):
    """Shows a row of numbered steps; `current` is the index of the active one."""
    parts = []
    for i, label in enumerate(labels):
        state = "pm-done" if i < current else "pm-current" if i == current else ""
        mark = "&#10003;" if i < current else str(i + 1)
        parts.append(
            f'<div class="pm-step {state}"><span class="pm-num">{mark}</span>{html.escape(label)}</div>'
        )
    st.html(f'<div class="pm-steps">{"".join(parts)}</div>')
