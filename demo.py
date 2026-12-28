"""Panelin numune versiyasi: uydurma melumatla acilir, API acari ve Gmail istemir.

Isletmek ucun:  python -m streamlit run demo.py
"""
import os
from pathlib import Path

import streamlit as st

from numune import hazirla

PANEL = Path(__file__).parent / "panel.py"


@st.cache_resource
def kod(_deyisme):
    return compile(PANEL.read_text(encoding="utf-8"), str(PANEL), "exec")


os.environ["PANEL_DEMO"] = hazirla()
exec(kod(PANEL.stat().st_mtime), {"__name__": "__main__", "__file__": str(PANEL)})
